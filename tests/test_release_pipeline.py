"""Exercise the real release scripts with local artifacts and a fake GitHub CLI."""
import hashlib
import json
import os
import re
from pathlib import Path
import subprocess
import tempfile
import unittest
import zipfile

ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / '.github/scripts/publish-release.sh'
LATEST_SCRIPT = ROOT / '.github/scripts/update-latest-release.sh'
version_source = (ROOT / 'src/Meetling.OutlookAddIn/Properties/AssemblyInfo.cs').read_text()
VERSION = re.search(r'AssemblyVersion\("(\d+\.\d+\.\d+)\.', version_source).group(1)
AUTO_TAG = f'v{VERSION}-build.123'
SHA = 'a' * 40
OTHER_SHA = 'b' * 40
NAMES = [f'Meetling-OutlookAddIn-{arch}.{ext}'
         for arch in ('x86', 'x64') for ext in ('msi', 'msi.sha256', 'zip')]

MOCK_GH = r'''#!/usr/bin/env python3
import json, os, sys
from pathlib import Path
args = sys.argv[1:]
state_path = Path(os.environ['MOCK_STATE'])
state = json.loads(state_path.read_text()) if state_path.exists() else None
with open(os.environ['MOCK_CALLS'], 'a') as log:
    log.write(json.dumps(args) + '\n')
if args[:2] == ['release', 'view']:
    if state is None:
        sys.exit(1)
    field = args[args.index('--json') + 1]
    if field == 'isDraft,targetCommitish':
        print(str(state['draft']).lower() + '\t' + state['sha'])
    elif field == 'assets':
        assets = state['assets']
        if os.environ.get('MOCK_MISSING_REMOTE_ASSET'):
            assets = assets[1:]
        print('\n'.join(assets))
    else:
        sys.exit('unexpected release view')
elif args[:2] == ['release', 'create']:
    assert '--draft' in args and '--target' in args
    state = {'draft': True, 'sha': args[args.index('--target')+1], 'assets': [],
             'notes': Path(args[args.index('--notes-file')+1]).read_text()}
elif args[:2] == ['release', 'upload']:
    if os.environ.get('MOCK_UPLOAD_FAIL'):
        sys.exit(1)
    state['assets'] = [Path(p).name for p in args[3:] if not p.startswith('--')]
elif args[:2] == ['release', 'edit']:
    if '--draft=false' in args:
        state['draft'] = False
    state['latest'] = '--latest=true' in args
    state['edited_tag'] = args[2]
elif args[0] == 'api':
    if '/releases?per_page=' in args[2 if args[1] == '--paginate' else 1]:
        print(os.environ.get('MOCK_RELEASE_TAGS', ''))
    elif '/git/ref/heads/main' in args[1]:
        print(os.environ.get('MOCK_MAIN_SHA', os.environ['GITHUB_SHA']))
    else:
        print(state['sha'])
else:
    sys.exit('unexpected gh command: ' + repr(args))
if state is not None:
    state_path.write_text(json.dumps(state))
'''


class ReleasePipelineTests(unittest.TestCase):
    def setUp(self):
        scratch = ROOT / 'work'
        scratch.mkdir(exist_ok=True)
        self.temp = tempfile.TemporaryDirectory(prefix='release-test-', dir=scratch)
        self.addCleanup(self.temp.cleanup)
        self.cwd = Path(self.temp.name)
        self.source = self.cwd / 'downloaded'
        self.source.mkdir()
        for arch in ('x86', 'x64'):
            package = f'Meetling-OutlookAddIn-{arch}'
            msi = self.source / f'{package}.msi'
            msi.write_bytes(f'MSI fixture {arch}'.encode())
            digest = hashlib.sha256(msi.read_bytes()).hexdigest().upper()
            (self.source / f'{package}.msi.sha256').write_bytes(
                f'{digest} *{package}.msi\r\n'.encode())
            with zipfile.ZipFile(self.source / f'{package}.zip', 'w') as archive:
                archive.writestr('README.md', 'ZIP fixture')
        binary = self.cwd / 'bin'
        binary.mkdir()
        gh = binary / 'gh'
        gh.write_text(MOCK_GH)
        gh.chmod(0o755)
        self.state_path = self.cwd / 'gh-state.json'
        self.calls_path = self.cwd / 'gh-calls.jsonl'
        self.env = dict(os.environ, PATH=f'{binary}{os.pathsep}{os.environ["PATH"]}',
                        GH_REPO='example/meetling', GITHUB_SHA=SHA,
                        GITHUB_EVENT_NAME='push', GITHUB_REF='refs/heads/main',
                        GITHUB_RUN_NUMBER='123', PUBLISH_RELEASE='false',
                        GITHUB_STEP_SUMMARY=str(self.cwd / 'summary.md'),
                        MOCK_STATE=str(self.state_path), MOCK_CALLS=str(self.calls_path))

    def run_release(self, **overrides):
        return subprocess.run(['bash', str(SCRIPT), str(self.source), 'release-assets'],
                              cwd=self.cwd, env=dict(self.env, **overrides),
                              capture_output=True, text=True)

    def calls(self):
        if not self.calls_path.exists():
            return []
        return [json.loads(line) for line in self.calls_path.read_text().splitlines()]

    def state(self):
        return json.loads(self.state_path.read_text())

    def existing(self, draft=False, sha=SHA):
        self.state_path.write_text(json.dumps({'draft': draft, 'sha': sha,
                                              'assets': [] if draft else NAMES}))

    def test_main_publishes_all_assets_without_racing_latest(self):
        result = self.run_release()
        self.assertEqual(result.returncode, 0, result.stderr)
        state = self.state()
        self.assertFalse(state['draft'])
        self.assertFalse(state['latest'])
        self.assertEqual(set(state['assets']), set(NAMES))
        self.assertIn('<!-- meetling-main-release run=123 sha=', state['notes'])
        calls = self.calls()
        create = next(c for c in calls if c[:2] == ['release', 'create'])
        self.assertIn(AUTO_TAG, create)
        self.assertEqual(create[create.index('--target') + 1], SHA)
        verbs = [c[1] for c in calls if c[0] == 'release']
        self.assertLess(verbs.index('upload'), verbs.index('edit'))
        self.assertNotIn('delete', verbs)
        self.assertIn(f'/releases/tag/{AUTO_TAG}', (self.cwd / 'summary.md').read_text())

    def test_feature_branch_and_pull_request_never_contact_github(self):
        for event, ref in [('push', 'refs/heads/feature'),
                           ('pull_request', 'refs/pull/42/merge'),
                           ('workflow_dispatch', 'refs/heads/feature')]:
            with self.subTest(event=event, ref=ref):
                result = self.run_release(GITHUB_EVENT_NAME=event, GITHUB_REF=ref,
                                          PUBLISH_RELEASE='true')
                self.assertEqual(result.returncode, 0, result.stderr)
                self.assertEqual(self.calls(), [])

    def test_manual_main_requires_opt_in(self):
        result = self.run_release(GITHUB_EVENT_NAME='workflow_dispatch')
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(self.calls(), [])
        result = self.run_release(GITHUB_EVENT_NAME='workflow_dispatch', PUBLISH_RELEASE='true')
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertFalse(self.state()['draft'])

    def test_explicit_tag_is_preserved_and_verified(self):
        result = self.run_release(GITHUB_REF='refs/tags/v1.4.0')
        self.assertEqual(result.returncode, 0, result.stderr)
        create = next(c for c in self.calls() if c[:2] == ['release', 'create'])
        self.assertEqual(create[2], 'v1.4.0')
        self.assertIn('--verify-tag', create)
        self.assertNotIn('<!-- meetling-main-release ', self.state()['notes'])

    def test_stale_main_build_does_not_replace_latest(self):
        result = self.run_release(MOCK_MAIN_SHA=OTHER_SHA)
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertFalse(self.state()['latest'])
        self.assertFalse(self.state()['draft'])

    def test_bad_or_missing_assets_stop_before_github_calls(self):
        cases = ['bad-hash', 'missing-msi', 'bad-zip', 'duplicate-msi']
        for case in cases:
            with self.subTest(case=case):
                target = self.source / 'Meetling-OutlookAddIn-x64.msi'
                saved = target.read_bytes()
                if case == 'bad-hash':
                    target.write_bytes(b'changed payload')
                elif case == 'missing-msi':
                    target.unlink()
                elif case == 'bad-zip':
                    archive = self.source / 'Meetling-OutlookAddIn-x64.zip'
                    zip_saved = archive.read_bytes()
                    archive.write_bytes(b'not a zip')
                else:
                    nested = self.source / 'duplicate'
                    nested.mkdir()
                    (nested / target.name).write_bytes(saved)
                result = self.run_release()
                self.assertNotEqual(result.returncode, 0)
                self.assertEqual(self.calls(), [])
                target.write_bytes(saved)
                if case == 'bad-zip':
                    archive.write_bytes(zip_saved)
                if case == 'duplicate-msi':
                    (nested / target.name).unlink()
                    nested.rmdir()

    def test_upload_failure_leaves_draft_and_rerun_resumes(self):
        result = self.run_release(MOCK_UPLOAD_FAIL='true')
        self.assertNotEqual(result.returncode, 0)
        self.assertTrue(self.state()['draft'])
        self.assertFalse(any(c[:2] == ['release', 'edit'] for c in self.calls()))
        result = self.run_release()
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertFalse(self.state()['draft'])
        self.assertEqual(sum(c[:2] == ['release', 'create'] for c in self.calls()), 1)

    def test_missing_uploaded_asset_prevents_publication(self):
        result = self.run_release(MOCK_MISSING_REMOTE_ASSET='true')
        self.assertNotEqual(result.returncode, 0)
        self.assertTrue(self.state()['draft'])
        self.assertFalse(any(c[:2] == ['release', 'edit'] for c in self.calls()))

    def test_published_release_for_same_commit_is_not_modified(self):
        self.existing()
        before = self.state_path.read_text()
        result = self.run_release()
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(self.state_path.read_text(), before)
        self.assertFalse(any(c[:2] in [['release', 'create'], ['release', 'upload'],
                                     ['release', 'edit']] for c in self.calls()))

    def test_existing_release_for_different_commit_is_rejected(self):
        self.existing(sha=OTHER_SHA)
        result = self.run_release()
        self.assertNotEqual(result.returncode, 0)
        self.assertIn('different commit', result.stderr)
        self.assertFalse(any(c[:2] in [['release', 'create'], ['release', 'upload'],
                                     ['release', 'edit']] for c in self.calls()))

    def run_latest(self, tags):
        self.existing()
        return subprocess.run(['bash', str(LATEST_SCRIPT)], cwd=self.cwd,
                              env=dict(self.env, MOCK_RELEASE_TAGS='\n'.join(tags),
                                       MOCK_MAIN_SHA=OTHER_SHA),
                              capture_output=True, text=True)

    def test_latest_uses_successful_release_even_if_main_tip_has_no_release(self):
        result = self.run_latest([f'v{VERSION}-build.122', AUTO_TAG])
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(self.state()['edited_tag'], AUTO_TAG)
        self.assertTrue(self.state()['latest'])

    def test_late_old_build_cannot_replace_newer_successful_release(self):
        newer = f'v{VERSION}-build.124'
        result = self.run_latest([newer, AUTO_TAG, 'continuous', 'v0.9.0'])
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(self.state()['edited_tag'], newer)

    def test_latest_without_automatic_releases_changes_nothing(self):
        result = self.run_latest(['continuous', 'v1.0.0'])
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertFalse(any(c[:2] == ['release', 'edit'] for c in self.calls()))


if __name__ == '__main__':
    unittest.main()

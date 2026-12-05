#!/usr/bin/env bash
set -euo pipefail

# Defense in depth: a feature-branch build must never publish a release.
case "${GITHUB_EVENT_NAME:-}:${GITHUB_REF:-}" in
  push:refs/heads/main) tagged=false ;;
  push:refs/tags/v*) tagged=true ;;
  workflow_dispatch:refs/heads/main)
    if [[ "${PUBLISH_RELEASE:-false}" != true ]]; then
      echo 'Manual build without release requested.'
      exit 0
    fi
    tagged=false
    ;;
  *) echo 'No release for this event/ref.'; exit 0 ;;
esac

: "${GH_REPO:?Repository required}"
: "${GITHUB_SHA:?Commit required}"
: "${GITHUB_RUN_NUMBER:?Workflow run number required}"
[[ "$GITHUB_RUN_NUMBER" =~ ^[0-9]+$ ]]

script_dir="$(cd -- "$(dirname -- "${BASH_SOURCE[0]}")" && pwd)"
repository_dir="$(cd -- "$script_dir/../.." && pwd)"
product_version="$(python3 - "$repository_dir/src/Meetling.OutlookAddIn/Properties/AssemblyInfo.cs" <<'PY'
import re, sys
from pathlib import Path
text = Path(sys.argv[1]).read_text(encoding='utf-8-sig')
match = re.search(r'\bAssemblyVersion\s*\("(\d+)\.(\d+)\.(\d+)\.\d+"\)', text)
if not match:
    raise SystemExit('AssemblyVersion not found')
print('.'.join(match.groups()))
PY
)"
if [[ "$tagged" == true ]]; then
  release_tag="${GITHUB_REF#refs/tags/}"
else
  release_tag="v$product_version-build.$GITHUB_RUN_NUMBER"
fi

assets_dir="${2:-release-assets}"
bash "$script_dir/prepare-release-assets.sh" "${1:?Artifact directory required}" "$assets_dir"
assets=()
for architecture in x86 x64; do
  for extension in msi msi.sha256 zip; do
    assets+=("$assets_dir/Meetling-OutlookAddIn-$architecture.$extension")
  done
done

# A rerun resumes a draft. A published release for the same commit is preserved;
# its MSI ProductCodes and checksums must not change under an existing download URL.
if existing="$(gh release view "$release_tag" --json isDraft,targetCommitish --jq '[.isDraft, .targetCommitish] | @tsv' 2>/dev/null)"; then
  IFS=$'\t' read -r is_draft target <<< "$existing"
  if [[ "$is_draft" == true ]]; then
    existing_sha="$(gh api "repos/$GH_REPO/commits/$target" --jq '.sha')"
  else
    existing_sha="$(gh api "repos/$GH_REPO/commits/$release_tag" --jq '.sha')"
  fi
  if [[ "$existing_sha" != "$GITHUB_SHA" ]]; then
    echo "Release $release_tag belongs to a different commit; refusing to replace it." >&2
    exit 1
  fi
else
  mkdir -p work
  notes_file="$(mktemp work/release-notes.XXXXXX.md)"
  trap 'rm -f -- "$notes_file"' EXIT
  cat > "$notes_file" <<NOTES
Automatischer Build $GITHUB_RUN_NUMBER aus Commit $GITHUB_SHA.

- Outlook 32 Bit: Meetling-OutlookAddIn-x86.msi
- Outlook 64 Bit: Meetling-OutlookAddIn-x64.msi
- Outlook schließen, passende MSI öffnen und installieren; danach Outlook neu starten.
- .NET Framework 4.8 und für die Anmeldung WebView2 Evergreen Runtime erforderlich.
- Installation und Aktivierung erfolgen pro Benutzer. ZIP-Pakete und MSI-SHA256-Prüfsummen sind ebenfalls enthalten.

Die Windows-CI prüft Installation, Reparatur, Aktivierung und Deinstallation. Sie ersetzt keine Abnahme in einer echten Outlook-Installation.

[GPO-Verteilung und Serverkonfiguration](https://github.com/$GH_REPO/wiki/Gruppenrichtlinien-Rollout)
NOTES
  if [[ "$tagged" == false ]]; then
    printf '\n<!-- meetling-main-release run=%s sha=%s -->\n' "$GITHUB_RUN_NUMBER" "$GITHUB_SHA" >> "$notes_file"
  fi
  create_args=(--target "$GITHUB_SHA" --draft --generate-notes --notes-file "$notes_file"
    --title "Meetling Outlook Add-in $release_tag")
  if [[ "$tagged" == true ]]; then create_args+=(--verify-tag); fi
  gh release create "$release_tag" "${create_args[@]}"
  is_draft=true
fi

if [[ "$is_draft" == true ]]; then
  gh release upload "$release_tag" "${assets[@]}" --clobber
fi
remote_assets="$(gh release view "$release_tag" --json assets --jq '.assets[].name')"
for asset in "${assets[@]}"; do
  if ! grep -Fxq -- "$(basename -- "$asset")" <<< "$remote_assets"; then
    echo "Release asset missing: $(basename -- "$asset")." >&2
    exit 1
  fi
done

if [[ "$is_draft" == true ]]; then
  # A separate serialized workflow selects Latest from all successful published
  # releases. Publication itself must not race with another main build.
  gh release edit "$release_tag" --draft=false --latest=false
fi

release_url="${GITHUB_SERVER_URL:-https://github.com}/$GH_REPO/releases/tag/$release_tag"
printf 'Release available: %s\n' "$release_url"
if [[ -n "${GITHUB_STEP_SUMMARY:-}" ]]; then
  printf '### Release verfügbar\n\n[Meetling Outlook Add-in herunterladen](%s)\n' "$release_url" >> "$GITHUB_STEP_SUMMARY"
fi

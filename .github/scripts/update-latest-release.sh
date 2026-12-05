#!/usr/bin/env bash
set -euo pipefail
: "${GH_REPO:?Repository required}"

# This script is serialized by its dedicated workflow. Selection is based on
# published successful builds, never on a newer main commit that may still fail.
tags="$(gh api --paginate "repos/$GH_REPO/releases?per_page=100" \
  --jq '.[] | select(.draft == false and .prerelease == false) | select((.body // "") | contains("<!-- meetling-main-release ")) | .tag_name')"
latest_tag="$(printf '%s\n' "$tags" | python3 -c '
import re, sys
candidates = []
for tag in sys.stdin.read().splitlines():
    match = re.fullmatch(r"v\d+\.\d+\.\d+-build\.(\d+)", tag)
    if match:
        candidates.append((int(match.group(1)), tag))
print(max(candidates)[1] if candidates else "")
')"
if [[ -z "$latest_tag" ]]; then
  echo 'No published automatic release available.'
  exit 0
fi
gh release edit "$latest_tag" --latest=true
printf 'Latest successful release: %s\n' "$latest_tag"
if [[ -n "${GITHUB_STEP_SUMMARY:-}" ]]; then
  printf '### Aktuelles Release\n\n[%s](%s/%s/releases/tag/%s)\n' \
    "$latest_tag" "${GITHUB_SERVER_URL:-https://github.com}" "$GH_REPO" "$latest_tag" >> "$GITHUB_STEP_SUMMARY"
fi

#!/usr/bin/env bash
set -euo pipefail

source_dir="${1:?Artifact directory required}"
target_dir="${2:?Release directory required}"
mkdir -p "$target_dir"

for architecture in x86 x64; do
  package="Meetling-OutlookAddIn-$architecture"
  for extension in msi msi.sha256 zip; do
    name="$package.$extension"
    mapfile -t matches < <(find "$source_dir" -type f -name "$name")
    if [[ ${#matches[@]} -ne 1 ]]; then
      echo "Exactly one $name is required; found ${#matches[@]}." >&2
      exit 1
    fi
    test -s "${matches[0]}"
    cp -- "${matches[0]}" "$target_dir/$name"
  done

  checksum_line="$(tr -d '\r' < "$target_dir/$package.msi.sha256")"
  read -r expected_hash expected_file <<< "$checksum_line"
  if [[ "$checksum_line" == *$'\n'* || ! "$expected_hash" =~ ^[[:xdigit:]]{64}$ ||
        ( "$expected_file" != "$package.msi" && "$expected_file" != "*$package.msi" ) ]]; then
    echo "Invalid checksum manifest for $package.msi." >&2
    exit 1
  fi
  actual_hash="$(sha256sum "$target_dir/$package.msi" | cut -d ' ' -f 1)"
  if [[ "${expected_hash,,}" != "$actual_hash" ]]; then
    echo "Checksum mismatch for $package.msi." >&2
    exit 1
  fi
  # Publish a Linux/Windows-readable manifest with one canonical file name.
  printf '%s *%s\n' "$actual_hash" "$package.msi" > "$target_dir/$package.msi.sha256"
  unzip -t "$target_dir/$package.zip"
done

#!/usr/bin/env bash
# Waits until the published add-in matches the addin folder, file by file.
set -euo pipefail

SITE='https://5hatoshi.github.io/chem-formulas-word'
ATTEMPTS=30
PAUSE_SECONDS=10

cd "$(dirname "$0")/../addin"

find_differences() {
  local file
  git ls-files | while read -r file; do
    curl -fsS --max-time 20 "$SITE/$file?check=$RANDOM$RANDOM" 2>/dev/null | cmp -s - "$file" || echo "$file"
  done
}

for ((attempt = 1; attempt <= ATTEMPTS; attempt++)); do
  differences=$(find_differences)
  if [[ -z "$differences" ]]; then
    echo 'Živá verze odpovídá složce addin.'
    exit 0
  fi
  sleep "$PAUSE_SECONDS"
done

echo "Živá verze se liší v souborech:" >&2
echo "$differences" >&2
exit 1

#!/usr/bin/env bash

set -euo pipefail

readonly preferred_limit=400
readonly hard_limit=600
script_directory="$(cd -- "$(dirname -- "${BASH_SOURCE[0]}")" && pwd)"
readonly script_directory

cd "$script_directory/.."

failed=0

while IFS= read -r -d '' source_file; do
  line_count=$(wc -l < "$source_file")

  if ((line_count > hard_limit)); then
    printf 'error: %s has %d lines; the hard limit is %d\n' \
      "$source_file" "$line_count" "$hard_limit" >&2
    failed=1
  elif ((line_count > preferred_limit)); then
    printf 'warning: %s has %d lines; prefer decomposition before %d\n' \
      "$source_file" "$line_count" "$hard_limit" >&2
  fi
done < <(find crates -type f -path '*/src/*.rs' -print0)

exit "$failed"

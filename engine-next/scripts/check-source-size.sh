#!/usr/bin/env bash

set -euo pipefail

readonly review_threshold=400
script_directory="$(cd -- "$(dirname -- "${BASH_SOURCE[0]}")" && pwd)"
readonly script_directory

cd "$script_directory/.."

while IFS= read -r -d '' source_file; do
  line_count=$(wc -l < "$source_file")

  if ((line_count > review_threshold)); then
    printf 'review: %s has %d lines; confirm it remains cohesive and deeper than its decomposition alternatives\n' \
      "$source_file" "$line_count" >&2
  fi
done < <(find crates -type f -path '*/src/*.rs' -print0)

exit 0

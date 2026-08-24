#!/usr/bin/env bash

set -euo pipefail

script_directory="$(cd -- "$(dirname -- "${BASH_SOURCE[0]}")" && pwd)"
readonly script_directory

cd "$script_directory/.."

if [[ ! -f Cargo.lock ]]; then
  printf 'error: Cargo.lock is required for dependency auditing\n' >&2
  exit 1
fi

if ! grep -q '^source = ' Cargo.lock; then
  printf 'dependency audit: no external dependencies\n'
  exit 0
fi

if ! command -v cargo-audit >/dev/null 2>&1; then
  printf '%s\n' \
    'error: external dependencies require cargo-audit 0.22.2' \
    'install it with: cargo install cargo-audit --version 0.22.2 --locked' >&2
  exit 1
fi

cargo audit

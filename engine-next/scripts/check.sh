#!/usr/bin/env bash

set -euo pipefail

script_directory="$(cd -- "$(dirname -- "${BASH_SOURCE[0]}")" && pwd)"
readonly script_directory

cd "$script_directory/.."

./scripts/check-source-size.sh
./scripts/audit-dependencies.sh
cargo fmt --all -- --check
cargo check-native
cargo clippy --workspace --all-targets --all-features --locked -- -D warnings
cargo test --workspace --all-targets --all-features --locked
cargo test --doc --workspace --all-features --locked
RUSTDOCFLAGS="-D warnings" cargo doc --workspace --all-features --no-deps --locked
cargo check-wasm
cargo build-wasm
cargo clippy-wasm

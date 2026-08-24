#!/usr/bin/env bash

set -euo pipefail

script_directory="$(cd -- "$(dirname -- "${BASH_SOURCE[0]}")" && pwd)"
readonly script_directory

cd "$script_directory/.."

if [[ ! -f Cargo.lock ]]; then
  printf 'error: Cargo.lock is required for dependency auditing\n' >&2
  exit 1
fi

if ! rg -q '^source = ' Cargo.lock; then
  printf 'dependency audit: no external dependencies\n'
else
  if ! command -v cargo-audit >/dev/null 2>&1; then
    printf '%s\n' \
      'error: external dependencies require cargo-audit 0.22.2' \
      'install it with: cargo install cargo-audit --version 0.22.2 --locked' >&2
    exit 1
  fi

  cargo audit
fi

assert_direct_dependencies() {
  local package="$1"
  local expected="$2"
  local actual

  actual=$(cargo tree --locked --edges normal --depth 1 --prefix none -p "$package" \
    | tail -n +2 \
    | sed -E 's/ v[0-9].*$//' \
    | sort \
    | tr '\n' ' ')

  if [[ "$actual" != "$expected" ]]; then
    printf 'error: %s direct dependencies are [%s], expected [%s]\n' \
      "$package" "$actual" "$expected" >&2
    return 1
  fi
}

assert_direct_dependencies msheet-next-semantics ''
assert_direct_dependencies msheet-next-formula 'msheet-next-semantics '
assert_direct_dependencies msheet-next-workbook 'msheet-next-formula msheet-next-semantics '
assert_direct_dependencies \
  msheet-next-testkit \
  'msheet-next-formula msheet-next-semantics msheet-next-workbook '

production_sources=(
  crates/semantics/src
  crates/formula/src
  crates/workbook/src
)

canonical_formula_sources=(
  crates/formula/src/binding.rs
  crates/formula/src/formula.rs
  crates/formula/src/presentation.rs
  crates/formula/src/printer.rs
  crates/formula/src/reference.rs
  crates/formula/src/types.rs
  crates/formula/src/validation.rs
)

if forbidden_mutability=$(rg -n \
  '\b(Cell|RefCell|UnsafeCell)\s*<|\b(Mutex|RwLock)\s*<|\bAtomic(Bool|Ptr|U(8|16|32|64|128|size)|I(8|16|32|64|128|size))\b' \
  "${production_sources[@]}"); then
  printf 'error: published semantic crates contain forbidden interior mutability:\n%s\n' \
    "$forbidden_mutability" >&2
  exit 1
fi

if ambient_inputs=$(rg -n \
  'SystemTime::now|Instant::now|thread_rng|Math\.random|Date\.now|std::env|std::fs|std::net' \
  "${production_sources[@]}"); then
  printf 'error: semantic crates read forbidden ambient host inputs:\n%s\n' \
    "$ambient_inputs" >&2
  exit 1
fi

if formula_runtime_identity=$(rg -n \
  '\b(PreparedFormula|PreparedBinding|PreparedReferenceTarget|ReadIdentity|RuntimeId|WorkbookVersionId|UnresolvedSheetSymbolId|NameBindingSymbolId)\b' \
  "${canonical_formula_sources[@]}"); then
  printf 'error: canonical formula code contains prepared-runtime identity types:\n%s\n' \
    "$formula_runtime_identity" >&2
  exit 1
fi

if formula_dag_model=$(rg -n \
  '\b(FormulaGraph|FormulaGraphError|UnboundFormulaNode|CanonicalFormulaNode)\b|\b(Arc|Rc)\s*<\s*FormulaNode' \
  crates/formula/src); then
  printf 'error: canonical formula code reintroduces a stage-duplicated or shared-node DAG model:\n%s\n' \
    "$formula_dag_model" >&2
  exit 1
fi

if forbidden_boundaries=$(rg -n \
  'wasm_bindgen|web_sys|js_sys|@msheet/|apps/msheet|react|zustand' \
  crates/semantics crates/formula crates/workbook); then
  printf 'error: semantic crates cross an isolated host or production boundary:\n%s\n' \
    "$forbidden_boundaries" >&2
  exit 1
fi

printf 'architecture audit: crate boundaries and semantic isolation verified\n'

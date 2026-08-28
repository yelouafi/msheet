# Decision 0021: Semantic-Only Formula Cells and On-Demand Printing

Date: 2026-08-28

Status: accepted

## Context

The initial formula vertical stored a cell-owned `FormulaPresentation` beside
durable formula meaning. Formula entry could retain supplied lexical trivia,
while sheet and defined-name lifecycle commands and structural edits eagerly
regenerated presentation when semantic identities or references changed.

That policy was safe, but it established only partial lexical preservation and
made unrelated semantic commands scan or rewrite formula cells solely to keep
derived text current. The current project phase does not require exact authored
formula spelling, and no native persistence or host authoring boundary depends
on it yet.

## Decision

- A canonical formula cell stores only its immutable, versioned `Formula` IR.
- `SetCellFormula` carries only a locale-neutral `ParsedFormula`; authored text,
  tokens, trivia, and correspondence do not enter the workbook command.
- `CanonicalWorkbook::formula_text` prints complete deterministic text lazily
  from the stored formula and the current display names in that exact snapshot.
- Generated text is not cached or written into canonical state. A future cache
  is ephemeral and must be keyed by the exact workbook version.
- Sheet rename, sheet deletion, defined-name rename/deletion, and structural
  edits transform only their semantic participants. They do not scan formulas
  to refresh display text.
- Formula-local occurrence IDs remain semantic occurrence identities used by
  behavior such as deterministic volatility; they are not retained merely for
  lexical correspondence.
- Lossless authored-source preservation is postponed to a dedicated future
  milestone. If introduced, it requires an explicit ownership, persistence,
  rewrite, and compatibility contract and cannot become formula meaning.

## Consequences

- Semantically equivalent source spellings normalize immediately when formula
  text is requested; whitespace, casing, quoting choices, and other trivia are
  not preserved by the canonical workbook.
- Formula text always agrees with stored meaning because callers cannot pair
  formula IR with independently constructed presentation.
- A retained old workbook version prints with its retained old names, while a
  renamed version prints with its new names, without mutating either formula.
- Formula interning and canonical equality no longer coordinate with cell-owned
  presentation.
- Structural commands no longer contain a formula-presentation policy; their
  observable responsibility is semantic reference transformation.
- The deferred correspondence-validation issue is removed because untrusted
  retained presentation no longer enters canonical state.

## Rejected Alternatives

### Keep preservation on entry and full printing after rewrites

Rejected for the current phase because it retains the storage and lifecycle
cost of presentation while providing no general rewrite-preservation contract.

### Store eagerly generated deterministic text

Rejected because generated text is derivable, depends on snapshot display
names, and would require refresh logic after identity lifecycle commands.

### Store formula source as canonical meaning

Rejected because calculation and structural semantics must operate on validated
formula IR, never by reparsing display text.

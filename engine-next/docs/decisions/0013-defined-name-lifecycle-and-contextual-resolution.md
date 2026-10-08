# Decision 0013: Defined-Name Lifecycle and Contextual Resolution

Date: 2026-08-26

Status: accepted; formula-presentation provisions superseded by Decision 0021

## Context

The direct-cell-reference vertical established stable sheet targets, full
dependency rebuilding, deterministic evaluation, and cycle handling. Phase 1
also requires worksheet-scoped names to shadow workbook-scoped names according
to formula placement. The formula IR already distinguishes explicit stable
defined-name targets, contextual unqualified lookups, and unresolved explicit
lookups, but the canonical workbook did not yet own definitions or their
lifecycle.

The rebinding contract must distinguish stable explicit intent from deliberately
contextual spreadsheet lookup. Treating every name occurrence as either a fixed
identity or a live spelling would discard one of those meanings.

## Decision

The first defined-name vertical stores canonical definitions with a stable
`DefinedNameId`, display text plus an explicitly normalized lookup key, workbook
or worksheet scope, and one direct `CellAddress` target. Range-valued,
formula-valued, and relative name definitions remain later work.

`DefineName`, `RenameDefinedName`, and `DeleteDefinedName` are typed atomic
commands. Lookup keys are unique within one scope. Workbook and worksheet scopes
may contain the same key, and different worksheets may each contain the same
key. A worksheet scope and the definition's direct-cell target must refer to
worksheets present in the evolving candidate when the definition is created.

Explicit workbook-qualified and worksheet-qualified formula references resolve
once when `SetCellFormula` executes. A successful lookup stores the exact
`DefinedNameId`. A missing lookup stores durable unresolved intent. Deleting a
definition leaves existing explicit formula references dangling, and adding a
new definition with the same spelling allocates a new identity and never repairs
either dangling or previously unresolved explicit references. Repair requires
an explicit formula edit or re-entry.

Unqualified name references remain contextual lookup intent in stored formula
meaning. During each full rebuild, they resolve from the formula cell's
worksheet scope first and then fall back to workbook scope. Adding a worksheet
definition may therefore shadow a workbook definition for existing formulas;
deleting it may reveal the workbook definition again. A missing contextual
lookup calculates as `#NAME?` and may resolve after a later definition command.

Ordered batches preserve this distinction. An explicit qualified formula binds
only to definitions present when its formula command executes. A contextual
formula observes the final candidate during the batch's one full rebuild.

Name references expand to their direct-cell targets in the exact dependency
index. They participate in the same deterministic SCC scheduling as direct cell
references. A missing definition produces `#NAME?`; an existing definition
whose target sheet is missing produces `#REF!`.

Renaming a definition retains its identity and regenerates presentations of
explicit references. Deleting a definition regenerates those presentations to
`#NAME?`. Contextual presentation retains its lookup spelling.

Deleting a worksheet also deletes definitions scoped to that worksheet.
Workbook-scoped definitions targeting the deleted worksheet remain definitions
with invalid targets and calculate as `#REF!` when referenced.

The eager testkit oracle owns an independent definition list, command
implementation, contextual resolver, dependency expansion, and calculation
path. Differential coverage includes scoping, shadowing, add/delete rebinding,
explicit non-rebinding, stable rename identity, dependencies, cycles, and
retained versions.

## Consequences

- Stable identity prevents accidental retargeting of explicit references.
- Contextual names retain worksheet-scoping behavior instead of being frozen at
  formula entry.
- Adding or deleting a definition can intentionally change dependencies and
  results of existing contextual formulas.
- Name definitions remain a small direct-cell alias vertical; range iteration,
  name-formula anchors, functions, and coercion are not implied.
- Structural edits must later transform direct-cell name targets alongside
  formula references.

## Rejected alternatives

### Automatically repair all missing names by spelling

Rejected because deleting and recreating a definition would silently retarget
explicit identity-bearing formulas.

### Freeze every unqualified name at formula entry

Rejected because worksheet-scoped shadowing depends on formula placement and is
an explicitly contextual part of the semantic model.

### Introduce full formula-valued and range-valued names immediately

Rejected because that would combine name lifecycle with range values,
definition anchors, function coercion, and broader formula evaluation before
the stable/contextual lookup contract is independently proven.

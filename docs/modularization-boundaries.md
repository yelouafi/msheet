# Modularization Boundaries

Last updated: 2026-05-05.

Runtime dependencies flow upward from small headless packages into larger
composition layers. Test-only dependencies may compose packages to validate
integration, but production source and runtime manifest sections must stay
within the package's allowed set.

`npm run check:boundaries` enforces these runtime contracts for production
source and `dependencies`, `peerDependencies`, and `optionalDependencies`.

| Package family | Allowed runtime workspace dependencies |
| --- | --- |
| `@msheet/formula` | `@msheet/core` |
| `@msheet/formula-language` | `@msheet/core`, `@msheet/formula` |
| `@msheet/grid-layout` | `@msheet/core` |
| `@msheet/formula-pack-*` | `@msheet/core`, `@msheet/formula` |
| `@msheet/conditional-formatting` | `@msheet/core`, `@msheet/formula` |
| `@msheet/workbook` | `@msheet/conditional-formatting`, `@msheet/core`, `@msheet/formula`, `@msheet/formula-language` |
| `@msheet/session` | `@msheet/conditional-formatting`, `@msheet/core`, `@msheet/formula`, `@msheet/formula-language`, `@msheet/workbook` |
| `@msheet/interaction` | `@msheet/core`, `@msheet/session` |

`@msheet/core` owns pure spreadsheet primitives that are useful below
workbook composition: persisted document types, cell addressing, errors,
numeric/temporal helpers, grid bounds/range geometry, and pure selection range
helpers, document-level color and cell-format normalization, pure border-edge
geometry and style normalization, and pure
named-range validation and lookup helpers, plus document grid defaults such as
row/column counts and default row/column sizes, and pure worksheet filter
criteria/evaluation helpers, and pure merged-cell geometry helpers. Consumers
and workbook-owned source import these primitives from core directly; the
workbook root facade does not re-export core primitives.

`@msheet/grid-layout` owns pure grid presentation geometry: axis boundary
metrics, cell/range/border-edge rectangles, selection frame masks, and visible
window calculations. It is DOM-free and depends only on core primitives. UI
layout consumers import it through app-local layout facades; workbook does not
depend on presentation geometry.

`@msheet/formula-language` owns DOM-free formula editor and language services:
formula input parsing/localization, sheet-name reference rewriting, function
catalog/signature lookup, autocomplete, signature help, reference highlighting,
reference text editing, and reference text transforms used by copy/fill/sort
operations. It also owns cell-source input reconstruction/localization used by
workbook persistence/recalc and session/app editing. Workbook and session may
import these pure services directly; the app-level active editor flows consume
formula autocomplete, signature help, signature options, and reference
highlighting through `SpreadsheetSession`.

`@msheet/conditional-formatting` owns conditional-format formula input
normalization, rule cloning and persisted-rule normalization, and
evaluation/effective-format helpers.
Workbook consumes it to normalize persisted document rules, while session/app
consume it for clipboard payload cloning, rule-authoring workflows, and
effective cell display.

The checker also keeps these headless packages free of browser/UI runtime
imports such as React, Zustand, DOM globals, and app package imports.
Formula-language, workbook, session, and interaction also expose and consume
only package-root facades: `@msheet/formula-language`, `@msheet/workbook`,
`@msheet/session`, and `@msheet/interaction`.

Inside `@msheet/workbook`, formula runtime integration and formula language
services are kept separate. `src/formula` contains workbook formula runtime
glue such as evaluation adapters and dependency analysis. Formula language
services live in `@msheet/formula-language`.
Formula kernel primitives are imported from `@msheet/formula` directly rather
than through workbook-local re-export shims. The workbook root facade exposes
workbook-owned document runtime APIs: engine construction/settings, typed
document commands, recalc, bulk cell writes, and engine snapshot/restore
methods with the document snapshot type. Raw document mutation and detached
cell parsing are internal workbook implementation details.
Worksheet filter semantics are imported from
`@msheet/core/worksheet-filters`; workbook owns the engine commands that apply,
clear, reapply, update worksheet filter criteria, and sort filter ranges.
Merged-cell geometry helpers are
imported from `@msheet/core/merges`; workbook owns the engine commands that
merge and split ranges. Cell-source input reconstruction is imported from
`@msheet/formula-language`. Conditional-format rule semantics are imported
from `@msheet/conditional-formatting` instead of being redeclared in workbook.
App-only toolbar option lists, including border menu options, live in the app
UI layer instead of the workbook facade.

`@msheet/session` production source consumes workbook through the
`@msheet/workbook` package-root facade. Pure core/formula/formula-language
helpers are imported directly. Session owns active sheet, selection, editing,
clipboard mode and payload serialization, toolbar defaults, undo/redo history
stacks, timeline helpers, and selection-aware workflows such as named-range
creation/selection, filter creation/application, and formula edit assistance
such as autocomplete, signature help, signature options, and reference
highlight extraction/segmentation. Session also owns active editor read models
used by app chrome, such as formula-bar display text, name-box labels, formula
argument separators, worksheet filter header/menu models, and worksheet filter
menu draft-to-criterion translation;
workbook exposes document runtime APIs such as cell/sheet writes, merges, and
snapshot cloning/restoration
for those workflows. The session root facade exposes `SpreadsheetSession` plus
contract types needed by its methods and state. User-input helpers such as
autofill planning, TSV parsing, clipboard cloning, and plain-text value
serialization stay behind `SpreadsheetSession` instead of being package-level
value exports.

`@msheet/engine` has been retired. Development-stage consumers should import
the needed slices directly instead of going through a compatibility facade.

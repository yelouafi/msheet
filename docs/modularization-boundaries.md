# Modularization Boundaries

Last updated: 2026-05-01.

Runtime dependencies flow upward from small headless packages into larger
composition layers. Test-only dependencies may compose packages to validate
integration, but production source and runtime manifest sections must stay
within the package's allowed set.

`npm run check:boundaries` enforces these runtime contracts for production
source and `dependencies`, `peerDependencies`, and `optionalDependencies`.

| Package family | Allowed runtime workspace dependencies |
| --- | --- |
| `@msheet/formula` | `@msheet/core` |
| `@msheet/grid-layout` | `@msheet/core` |
| `@msheet/formula-pack-*` | `@msheet/core`, `@msheet/formula` |
| `@msheet/conditional-formatting` | `@msheet/core`, `@msheet/formula` |
| `@msheet/workbook` | `@msheet/core`, `@msheet/formula`, `@msheet/grid-layout` |
| `@msheet/session` | `@msheet/core`, `@msheet/workbook` |
| `@msheet/interaction` | `@msheet/core`, `@msheet/session` |

`@msheet/core` owns pure spreadsheet primitives that are useful below
workbook composition: persisted document types, cell addressing, errors,
numeric/temporal helpers, grid bounds/range geometry, and pure selection range
helpers, document-level color and cell-format normalization, pure border-edge
geometry and style normalization, and pure
named-range validation and lookup helpers. Workbook may
re-export selected core primitives through its root facade for consumer
compatibility, but workbook-owned source should import those primitives from
core directly.

`@msheet/grid-layout` owns pure grid presentation geometry: axis boundary
metrics, cell/range/border-edge rectangles, selection frame masks, and visible
window calculations. It is DOM-free and depends only on core primitives.
Workbook re-exports grid-layout through its root facade for compatibility, but
layout-only consumers should import `@msheet/grid-layout` directly.

The checker also keeps these headless packages free of browser/UI runtime
imports such as React, Zustand, DOM globals, and app package imports.
Workbook, session, and interaction also expose and consume only package-root
facades: `@msheet/workbook`, `@msheet/session`, and `@msheet/interaction`.

Inside `@msheet/workbook`, formula runtime integration and formula language
services are kept separate. `src/formula` contains workbook formula runtime
glue such as parsing/evaluation adapters, dependency analysis, input
localization, sheet-name rewrites, and default function registry wiring.
`src/formula-language` contains DOM-free editor/language helpers such as
autocomplete, signature help, reference extraction, and reference text editing.
Formula kernel primitives are imported from `@msheet/formula` directly rather
than through workbook-local re-export shims.

`@msheet/session` production source consumes workbook through
`packages/session/src/workbook-boundary.ts`. That gateway makes the session to
workbook contract visible and keeps new direct workbook imports from spreading
through session workflow code. Session owns active sheet, selection, editing,
clipboard mode, toolbar defaults, undo/redo history stacks, and timeline
helpers; workbook only exposes document snapshot cloning/restoration primitives
for those workflows.

`@msheet/engine` has been retired. Development-stage consumers should import
the needed slices directly instead of going through a compatibility facade.

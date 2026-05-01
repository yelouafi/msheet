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
| `@msheet/formula-pack-*` | `@msheet/core`, `@msheet/formula` |
| `@msheet/conditional-formatting` | `@msheet/core`, `@msheet/formula` |
| `@msheet/workbook` | `@msheet/core`, `@msheet/formula` |
| `@msheet/session` | `@msheet/core`, `@msheet/workbook` |
| `@msheet/interaction` | `@msheet/core`, `@msheet/session` |

The checker also keeps these headless packages free of browser/UI runtime
imports such as React, Zustand, DOM globals, and app package imports.

`@msheet/engine` is intentionally omitted from this table for now. It currently
acts as a compatibility facade over the newer slices, so it should not be used
as the source of truth for the modular runtime graph.

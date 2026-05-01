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
Workbook, session, and interaction also expose and consume only package-root
facades: `@msheet/workbook`, `@msheet/session`, and `@msheet/interaction`.

`@msheet/engine` has been retired. Development-stage consumers should import
the needed slices directly instead of going through a compatibility facade.

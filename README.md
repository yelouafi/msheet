# msheet

A browser spreadsheet written in TypeScript. The goal is to feel complete for
ordinary spreadsheet work — create or open a workbook, enter and organize data,
calculate, validate, save, exchange with Excel, print, and reopen without losing
meaning — rather than to clone every Excel feature.

Pre-release: there is no stable file format or public API yet.

## What it does

- A formula engine with Excel-compatible functions, dynamic arrays, named
  ranges, and separate settings for locale and function language.
- Editing with undo/redo, clipboard, fill, sort, filter, merged cells, frozen
  panes, and row/column operations that preserve workbook meaning.
- Number, date, time and duration formats, conditional formatting, data
  validation, themes, charts and PivotTables.
- A lossless native `.msheet` format, and XLSX import/export that reports what
  it could not carry over instead of silently flattening it.
- Printing that paginates workbook content from print settings.

## Getting started

Requires Node.js 24 and npm.

```bash
npm install
```

```bash
npm run dev
```

`npm run build` builds every package and the production app; `npm run preview`
serves that build.

## Repository layout

An npm workspace: libraries in `packages/`, applications in `apps/`. Runtime
dependencies flow upward from small headless packages into the app.

| Layer | Packages | Owns |
| --- | --- | --- |
| Primitives | `core`, `color`, `grid-layout` | Addresses, ranges, values, colors, grid geometry |
| Formulas | `formula`, `formula-language`, `formula-pack-*`, `formula-packs-full-preset` | Parsing, evaluation, display formats, the function library |
| Features | `conditional-formatting`, `data-validation`, `pivot`, `charts` | Headless feature domains |
| Engine | `workbook-runtime` | Immutable workbook versions, semantic commands, recalculation |
| Files | `workbook-io`, `msheet-format`, `ooxml`, `xlsx`, `workbook-xlsx` | Native format; standalone XLSX reader/writer and its workbook adapter |
| Editing | `session`, `interaction`, `renderer` | Semantic state and commands; input interpretation; grid rendering |
| App | `apps/msheet` | React shell, browser effects, persistence |

[apps/onboarding](apps/onboarding/README.md) is a static visual explainer of
how the runtime evaluates formulas.

Spreadsheet meaning stays out of React: session owns semantics, interaction
owns input, renderer owns geometry, and the app owns browser effects. The
allowed dependency directions are listed in
[docs/modularization-boundaries.md](docs/modularization-boundaries.md) and
enforced by `npm run check:boundaries`.

## Testing

Spreadsheet behavior is tested headlessly in the package that owns it, not only
through the browser.

| Command | Runs |
| --- | --- |
| `npm run verify:change` | The gate for a change in progress |
| `npm run typecheck` | Type checking across the workspace |
| `npm run check` | Repository checks (package boundaries, UI drift, scripts) |
| `npm test` | Build, repository checks, and every package's tests |
| `npm run test:e2e` | Build, then the browser suites |
| `npm run test:release` | Everything above plus bundle budgets |

The browser suites need macOS, Bun, Google Chrome, Swift and Poppler; see
[docs/e2e-testing.md](docs/e2e-testing.md).

## Documentation

[docs/README.md](docs/README.md) indexes the design documents. Good starting
points:

- [docs/roadmap.md](docs/roadmap.md) — product intent and what remains.
- [docs/WORKFLOW.md](docs/WORKFLOW.md) — how changes are classified, reviewed
  and verified.
- [docs/HISTORY.md](docs/HISTORY.md) — past milestones and lessons; read before
  a large refactor.
- [docs/xlsx-compatibility.md](docs/xlsx-compatibility.md) — XLSX mapping
  policy and intentional losses.
- [docs/known-gaps.md](docs/known-gaps.md) — missing or divergent behavior.

Package-specific decisions live in each package's own README.

## License

Proprietary, all rights reserved. The source is available for viewing only and
is not under an open-source license; see [LICENSE](LICENSE).

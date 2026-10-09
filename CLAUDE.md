# msheet

@AGENTS.md

## Orientation

- TypeScript workspace: `packages/*` and `apps/msheet`. The old `packages/workbook`
  kernel and the Rust `engine-next` experiment are gone (git history only); read
  `docs/HISTORY.md` before proposing a rewrite or a long autonomous loop.
- `docs/README.md` indexes the few remaining documents; `docs/HISTORY.md` records lessons and guardrails. Do not create
  progress logs, per-increment audit JSON, or "report" files; record durable
  decisions in the owning package README or in `docs/`, and keep status in git
  history.

## Testing

Spreadsheet behavior (formulas, recalc, selection, editing, undo/redo, commands,
clipboard, formatting) must be validated by headless tests at its owning
package (`workbook-runtime`, `session`, `interaction`, `formula-pack-*`) — not
only through the browser. Add or update a test with every behavior change.
`npm run check` runs repository checks; `npm test` runs everything; E2E is in
`docs/e2e-testing.md`.

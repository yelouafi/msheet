# msheet

Keep this file limited to decisions that code cannot explain. Discover package
names, public APIs, scripts and test locations from the repository; do not add
inventories, progress reports or test counts here.

## Orientation

- TypeScript workspace: `packages/*` and `apps/msheet`. The old `packages/workbook`
  kernel and the Rust `engine-next` experiment are gone (git history only); read
  `docs/HISTORY.md` before proposing a rewrite or a long autonomous loop.
- `docs/README.md` indexes the few remaining documents; `docs/HISTORY.md` records lessons and guardrails. Do not create
  progress logs, per-increment audit JSON, or "report" files; record durable
  decisions in the owning package README or in `docs/`, and keep status in git
  history.

## Workflow

Follow [docs/WORKFLOW.md](docs/WORKFLOW.md): classify risk (T0-T3), get
`staff-reviewer` sign-off before coding T2/T3, run `npm run verify:change`, and
escalate product, budget and architecture decisions to the owner.

## Testing

Spreadsheet behavior (formulas, recalc, selection, editing, undo/redo, commands,
clipboard, formatting) must be validated by headless tests at its owning
package (`workbook-runtime`, `session`, `interaction`, `formula-pack-*`) — not
only through the browser. Add or update a test with every behavior change.
`npm run check` runs repository checks; `npm test` runs everything; E2E is in
`docs/e2e-testing.md`.

## Design intent

- Keep spreadsheet meaning out of React and subscription stores. Put semantic
  state and command availability in session, input interpretation in interaction,
  and grid geometry in renderer. Browser effects and transient form drafts belong
  in the app. Do not duplicate these decisions in UI glue.
- A **read model** answers what is true in spreadsheet terms; a **view model**
  answers where it appears in the grid. If scrolling, frozen panes or hidden
  rows/columns change the answer, it belongs in renderer.
- Prefer plain command descriptors for spreadsheet operations; callbacks should
  handle DOM/runtime mechanics. Use `command`, `intent` and `handler` for those
  respective responsibilities, rather than introducing ambiguous `action` APIs.
- Keep standalone file-format implementations independent of msheet semantics.
  Compatibility approximations and loss diagnostics belong in the workbook
  adapter, not in the runtime or the standalone format implementation.
- Keep `displayLanguage` an app preference, separate from spreadsheet `locale`
  and formula `functionLanguage`; do not persist it in workbook documents.
- UI chrome follows [docs/ui-shell.md](docs/ui-shell.md): build from the kit,
  controls and design tokens; add a missing building block there instead of
  styling or reimplementing it inside a feature.
- A successful edit remains committed if autosave fails. Report save failure and
  allow retry; do not roll back the edit to make persistence appear atomic.

## Compatibility and scope

- Pre-release: there is no real user data. Do not add migration, readers for older
  native formats or other backward-compatibility code for persisted documents and
  autosaves; change the format freely and regenerate fixtures. This also
  applies to clipboard formats. Revisit at first release.
- Native saves are the lossless contract. XLSX has intentional losses: preserve
  diagnostics rather than silently flattening unsupported semantics or claiming
  lossless external-application resaves. Consult the adapter's documented policies
  when changing a mapping.
- Performance work was deferred from the correctness refactor. Outstanding gaps
  and reproduction notes live in [the performance status](docs/performance.md).
  Remeasure before choosing optimizations; do not relax budgets to obtain a pass.
- Never raise a bundle ceiling in `scripts/check-build-budgets.mjs` on your own; stop and ask the owner (policy in that file).

## Assessment scope

- Assume app code and in-process collaborators are trusted, not malicious.
  Assess realistic user workflows and accidental implementation errors. Tie
  findings to a reproducible app scenario or a concrete path used by the app;
  a focused headless reproduction is sufficient when that path is established.
- Do not expand routine assessments into adversarial in-process hardening:
  prototype poisoning, hostile getters/proxies, deliberate mutation of internal
  objects, or universal deep-freezing/immutability enforcement are out of scope
  unless explicitly requested or implicated in an actual app bug. Ordinary
  aliasing, stale-state and undo bugs remain in scope.
- External inputs (files, clipboard contents and persisted data) still require
  appropriate boundary validation. Once requested workflows and concrete risks
  are covered, stop; do not turn speculative edge cases into completion blockers.

## Validation preferences

- Test behavior at its owning layer. For changes spanning boundaries, also run
  repository checks and affected builds. Do not blindly regenerate parity-evidence
  hashes: review the assertions and their replacement coverage first.
- For local browser validation and screenshots, prefer the repo-local
  [msheet-bun-webview skill](.codex/skills/msheet-bun-webview/SKILL.md).

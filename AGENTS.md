# msheet

Keep this file limited to decisions that code cannot explain. Discover package
names, public APIs, scripts and test locations from the repository; do not add
inventories, progress reports or test counts here.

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
- A successful edit remains committed if autosave fails. Report save failure and
  allow retry; do not roll back the edit to make persistence appear atomic.

## Compatibility and scope

- Migration from historical native v0/v1 files and legacy autosaves is explicitly
  out of scope. The legacy clipboard wire format is still supported; do not
  remove it merely because it is named "legacy".
- Native saves are the lossless contract. XLSX has intentional losses: preserve
  diagnostics rather than silently flattening unsupported semantics or claiming
  lossless external-application resaves. Consult the adapter's documented policies
  when changing a mapping.
- Performance work was deferred from the correctness refactor. Outstanding gaps
  and reproduction notes live in [the performance backlog](docs/workbook-deferred-performance.md).
  Remeasure before choosing optimizations; do not relax budgets to obtain a pass.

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

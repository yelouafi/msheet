# Project history and lessons

Read this before proposing a large refactor, a new engine, or a long autonomous
"goal loop". It records the milestones that shaped the codebase and what we
learned, so we do not re-learn them. Dates are from git history. Detailed
evidence (acceptance JSON, per-increment logs, the 14k-line rewrite log) was
removed from the tree in the October 2026 docs cleanup; the last commit that
contains it all (including `engine-next/`) is `06018fb6` — restore with
`git show 06018fb6:<path>`.

Add an entry only for a milestone that changes how we should work. Keep entries
short: what happened, why, the lesson, how to apply it.

## Timeline

| When | Milestone |
| --- | --- |
| 2026-04 | Started as a monolithic `packages/engine` (formulas, workbook, session in one package). |
| 2026-04/05 | Modularization: engine facade retired; formula packs (`formula-pack-*`), `core`, `session`, `interaction`, `renderer` split out; package-boundary check added. |
| 2026-05 | Transactional canvas renderer + session/renderer ownership rules (frame = one transaction; React is a host, not an owner of spreadsheet meaning). |
| 2026-05→08 | Feature breadth: validation, tables, pivots, charts, XLSX via standalone `ooxml`/`xlsx` packages. |
| 2026-08 | Structural-edit hardening rounds on the mutable `@msheet/workbook` kernel, then the decision to replace it. |
| 2026-08-24→09-04 | `engine-next`: parallel Rust/Wasm successor-engine experiment. Abandoned and deleted (2026-10). |
| 2026-08-23→09-30 | Runtime rewrite: immutable `workbook-runtime` replaces `workbook`; ~1,090 goal-loop increments. |
| 2026-10-07/08 | Performance passes on the new runtime. |
| 2026-10-09 | Browser workbook library, E2E release gate, docs cleanup. |
| 2026-10-19 | Exploratory performance phase closed at the accepted `rust` baseline; the remaining WebKit selection-observation failure stays visible. |

## 1. Why the big rewrite (mutable kernel → immutable runtime)

**Situation.** The original `@msheet/workbook` kernel held mutable document
state; commands mutated several subsystems in stages (cells, formats, rules,
tables, pivots, charts, formula plans) and `getState()` exposed live objects
behind a read-only membrane. Repeated hardening rounds (clipboard moves, insert
cut/copy, delete, construction, history) each found new bugs of the *same
shape*, and every fix added more rollback code, preflight guards and parity
checks.

**The bug class** was orchestration, not individual features:
- preflight and commit independently derived the same answer (and diverged);
- exceptions after live state had already changed, then "rollback" tried to
  repair instead of discarding;
- undo re-ran semantics instead of restoring an exact version;
- document state and derived runtime (recalc plan, caches, pivot results) were
  published at different moments, so drift produced *plausible stale numbers*
  rather than errors (the worst failure mode — silent);
- older views observed later mutation through shared nested objects;
- async work applied results to a version it never inspected;
- caller-supplied "incremental" hints, duplicated resolution logic, features
  reaching into kernel internals, and swallowed failures as the default idiom.

**Decision.** Replace, don't keep patching: published workbook *versions* are
deeply immutable; the only mutation path is a semantic command that *prepares* a
sealed candidate on detached state and *publishes* it through one atomic commit.
Rejection discards work. Undo restores an exact version. Async work carries its
input version and cannot publish stale results. Persistence consumes committed
versions; a failed save never rolls back the edit. Features get narrow scoped
capabilities, never a mutable kernel context.

**Lessons.**
- When successive audits keep finding the same *shape* of bug, stop fixing
  instances and change the architecture that permits the shape.
- Make the dangerous state unrepresentable (immutability + one publisher) instead
  of relying on discipline across many features.
- Prefer a differential check (rebuild-from-authored-state must equal the
  incremental result) over trusting incremental maintenance.
- Silent staleness beats loud failure as a risk ranking: invest where a bug would
  not be noticed.
- Escape hatches (`replaceDocument`, `fromDocument`, public restore, mutation
  callbacks) re-open the whole bug class. Close them.

## 2. How the rewrite was executed (and the cost)

- The old implementation stayed as an oracle. ~871 legacy test declarations were
  ported as `*-legacy-parity.test.ts` files (see
  `packages/workbook-runtime/src/__tests__/`; despite the name they are now plain
  regression tests) and tracked by a checker until every one was reviewed. The
  old package was then physically deleted and the repo guarded against
  reintroducing it. Final acceptance: 36 workspace suites, ~10.7k tests,
  12 compiled-browser groups (~195 tests).
- Scope exclusions were stated explicitly and kept: migration from native v0/v1
  files and legacy autosaves is out of scope; XLSX is lossy interchange with
  diagnostics; the legacy clipboard wire format was initially kept, then removed pre-release (2026-10).
- Performance was deliberately deferred until correctness/cleanup finished
  (2026-09-23 → resumed 2026-10-06). That worked: correctness was not traded for
  speed, and budgets were never relaxed.

**Cost / lessons about long agent loops.**
- A week-long goal loop produced the right code and a *huge* documentation
  by-product: ~430 per-increment audit JSON files, multiple 4-15k-line logs,
  zips of profiles, ~50MB under `docs/`. It made every later agent session
  slower and noisier. Evidence files should be generated artifacts or CI
  outputs, not committed prose; status belongs in git history.
- Give a loop a *bounded, checkable* completion gate list up front (the 13-gate
  list worked) and a rule that progress is recorded in commits, not new docs.
- Keep one living doc per concern with a single owner; never append a
  "latest update" section to an existing doc (the rewrite log grew to 14.6k
  lines of superseded status).
- Checker scripts that only exist to police a migration (parity-evidence,
  legacy-consumer audit, retired-source archive) should be deleted when the
  migration ends; they were retired 2026-10-09.

## 3. `engine-next` (Rust/Wasm successor engine) — abandoned

A parallel experiment to rebuild the headless engine as a deterministic Rust
kernel behind a Wasm boundary, with its own ADR archive (31 decisions), slice
log and phase plan. Phases 0-2 completed (immutable versions, sheet lifecycle,
literal cells, direct-reference dependencies, structural row/column and range
move/copy verticals); phase 3 was in progress when work stopped (last commit
2026-09-04). It was deleted because the TypeScript immutable runtime
(section 1) landed the same architectural ideas without a language/boundary
migration, and a second engine doubled the surface to keep consistent.

**Lessons.** Validate the architecture in the shipping language first; a
rewrite in a new language is a second project. If you revive it, the full tree
is in git history (`git log -- engine-next`). The architectural decisions worth
remembering are the ones now in the runtime: sealed prepare/publish ownership,
stable identities instead of positions, deterministic randomness and occurrence-
keyed volatility, atomic spill claims, exact version restoration.

## 4. Performance findings (2026-10)

See [performance.md](performance.md). Key lessons: measure with fresh-process
medians and keep outliers; a change that wins fanout can regress range tails
after churn, so always include the mixed/churn control; unexplained multi-
hundred-ms pauses traced to ownership-registry maintenance and GC, not steady
costs; do not relax budgets to get a pass. The October 2026 exploration closed
without promoting the later cache and storage candidates. The compact baseline
and reproduction commands live in performance.md; its earlier detailed record
is recoverable at `e46088ce` in git history.

## 5. Modularization and ownership rules (2026-04/05)

The package split and the rules in `/AGENTS.md` (read model vs view model,
semantic state in session, geometry in renderer, commands as plain descriptors,
file formats independent of msheet semantics, `displayLanguage` ≠ `locale` ≠
`functionLanguage`) exist because early versions let React and the renderer
derive spreadsheet meaning, producing duplicated and inconsistent behavior.
`npm run check:boundaries` enforces dependency direction. Lesson: encode
architectural rules as an automated check, not just prose.

## Standing guardrails (distilled)

1. Don't patch a recurring bug *shape*; fix the architecture permitting it.
2. One mutation path; versions immutable; failures discard, never repair.
3. No arbitrary state-replacement APIs; no feature access to kernel internals.
4. Keep an oracle while replacing; delete oracle + scaffolding when done.
5. State scope exclusions explicitly (v0/v1 migration, XLSX losses).
6. Correctness first, performance second, budgets never relaxed to pass.
7. Long agent loops need a bounded gate list and must not write status docs.
8. Enforce rules with scripts (`check:boundaries`), not documentation alone.

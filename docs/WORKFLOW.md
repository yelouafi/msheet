# Agent workflow

How work moves from an idea to a commit in this repo. The owner steers at the
product and meta level; correctness is protected by gates and independent
review, not by the owner reading every diff. Read `/AGENTS.md` and
[HISTORY.md](HISTORY.md) first. This is a living process doc: edit it in place,
never append status.

## Roles

| Role | Who | Responsibility |
| --- | --- | --- |
| Owner | human | Product intent, scope, answers to escalations |
| Orchestrator | main Claude session | Classifies risk, writes the spec, delegates, adjudicates findings, commits |
| `staff-reviewer` | Claude Opus agent | Design and slice review before code; diff review on T2/T3; roadmap sequencing |
| Codex implement | GPT-6.1 sol (high) via `npm run codex:implement -- --task <file>` | Implements one slice with tests; runs the gate |
| `gate-runner` | Claude Haiku agent | Runs gates and summarizes failures; never edits |
| `ux-reviewer` | Claude Sonnet agent | Screenshots + rubric review of UI changes |
| Codex challenge | GPT-6.2 sol (high) via `npm run codex:challenge` (owner, 2026-11-17; needs Codex CLI ≥ 0.169) | Adversarial, narrow, deep: missed mutations, broken invariants |

Claude is reserved for senior roles (orchestration, staff review); implementation
goes to Codex (owner, 2026-10-11). The `implementer` Claude agent remains only as a
fallback when Codex is unavailable; gates stay with `gate-runner` (Haiku). Use the cheapest role
that can do the job. Codex is thorough but tunnel-visioned:
every Codex finding is verified by the orchestrator (reproduce with a test, or
reject with a reason) before anyone acts on it. The same applies to any agent
report: claims are evidence, not facts.

## Risk tiers

Classify every change before starting. When in doubt, go one tier up. A
mixed slice applies each tier to its own part: a session read-model change
inside a copy pass gets T2 review; the label changes around it stay T1-UI.

| Tier | Typical change | Required |
| --- | --- | --- |
| T0 | Docs, comments, agent config, scripts with no product effect | `npm run check` |
| T1 | Local fix or refactor inside one package; no change to persisted state, commands or public API | `npm run verify:change` |
| T1-UI | UI-light: copy, icons, tokens, spacing, menu order or grouping; no change to focus, drafts, commands or session | `verify:change` + affected webview files + `ux-reviewer` screenshots. No staff review, no Codex challenge, no mutants |
| T2 | New or changed behavior in runtime/session/interaction/renderer, or UI behavior (focus, drafts, panels, layout logic) | Short spec → `staff-reviewer` (spec) → slices → `verify:change` → Codex challenge → `ux-reviewer` if UI. A UI-only T2 slice (no session/runtime change) runs the challenge only when it touches focus, drafts or persistence |
| T3 | Persistence/file formats, command coordinator/publication, recalc, structural edits, spills, undo/history, XLSX mapping, new package or boundary, anything HISTORY calls a recurring bug shape | Written spec with exit criteria → `staff-reviewer` before any code → owner approves the slice plan → per-slice T2 loop → `staff-reviewer` diff review at the end |

## Lifecycle

1. **Intake.** Restate the request as user-visible behavior. Name the Excel (or
   Sheets) reference behavior when it exists; if unknown, find out before
   designing (probe real Excel: [excel-probing.md](excel-probing.md)). Classify the tier.
2. **Spec (T2/T3).** A few paragraphs in the task, not a new doc: behavior,
   owning layer per AGENTS.md, persistence/undo/structural-edit semantics
   (roadmap rule 1: no button with undefined semantics), exit criteria as
   checkable tests, explicit non-goals.
3. **Staff review.** `staff-reviewer` returns go / go-with-changes / stop,
   blocking issues, risks ranked by how silently they would fail, and questions
   for the owner. Product decisions go to the owner as options with Excel
   behavior and a recommendation; never guess them.
4. **Slices.** Each slice is a complete vertical (model, session, persistence,
   undo, UI where relevant) that can ship alone. A slice should fit one
   implementer run; split otherwise.
5. **Implement.** `npm run codex:implement` gets the spec, the slice, and the exit criteria.
   Tests first or alongside, at the owning layer. When more than one agent edits
   code at the same time, each runs in its own git worktree (Agent
   `isolation: "worktree"`, which then runs `npm ci --ignore-scripts`; never
   symlink `node_modules`, since workspace packages would resolve to the main
   checkout) and the orchestrator merges; never let parallel
   agents share a working tree. The Stop/SubagentStop hook checks each agent's
   own tree and gives its feedback once per stop.
6. **Gate.** `npm run verify:change` (test-smell lint, affected typecheck and
   tests, untested-source check). Changed source that no test imports fails the
   gate; `--allow-untested <file>` is only for declarative files and is
   justified in the commit. Mutation testing (Stryker) is disabled by the
   owner until further notice: do not run or request it. When a reviewer
   suspects weak tests, make a few manual mutants of the new branches and
   check the focused tests fail; spec exit criteria, differential checks and
   the challenge step catch unwritten behavior.
7. **Challenge (T2/T3).** `npm run codex:challenge` on the diff. The
   orchestrator adjudicates each finding; confirmed findings get a failing test
   first, then a fix.
8. **UX review (UI changes).** `ux-reviewer` captures the affected states and
   checks the rubric in its agent definition. Fix blocking findings before
   commit; record deferred polish as a roadmap item, not a doc.
9. **Commit.** One slice per commit. The message states tier, what was verified,
   and survivor justifications. No progress docs.

## Verification cadence

Run each check at the frequency below; the expensive ones are not skipped, only
scheduled. Heavy runs (`verify:change`, `test:changed`,
`test:milestone`) take a machine-wide gate lock, so a second one waits instead
of competing; each is capped at `MSHEET_AGENT_CPUS` cores (project setting).
At most two implementers run in parallel, each in its own worktree, and only
for independent slices.

| Level | When | What | Who |
| --- | --- | --- | --- |
| L0 | Every agent turn | Lint changed tests, typecheck changed and dependent workspaces, boundaries | Stop/SubagentStop hook (automatic) |
| L1 | While iterating, including review-fix rounds | The owning package's tests or a single test file; the affected webview files only (chosen from what changed, e.g. toolbar → `runtime-release-shell` + toolbar smoke) | Implementer, as often as useful |
| L2 | Once per slice, before commit | `npm run verify:change` + the affected webview files. On a long branch pass `--base <previous slice commit>`: the default merge-base turns "changed" into "everything" | Implementer once; orchestrator reads the logged summary, does not rerun it |
| L2+ | Once per UI milestone (a group of slices the owner signs off) | All webview smoke and `runtime-release*` files, one file at a time | Implementer, before the sign-off commit |
| L3 | Once per milestone, at a time the owner approves | `npm run test:milestone`: full `npm test`, capacity tests, harness at full seed count, browser E2E, bundle budgets | Orchestrator, after asking the owner |
| L4 | On demand | `npm run codex:challenge` on T2/T3 slices; capacity or harness runs while changing persistence | Staff reviewer or orchestrator |

There is no CI: `.github/workflows/e2e.yml` is manual-only.

Known flaky tests: a test that fails under load and passes alone is rerun
alone once. If it passes and is already recorded as flaky (the roadmap item
for the area), note it in the commit and continue; a new flake is recorded
there and fixed as its own task, never by loosening the assertion inside an
unrelated slice. A test that fails alone is a real failure.

## Test policy

- Tests assert observable behavior at the owning layer: results, published
  state, command availability, persisted documents. Spy/call-count assertions
  only when the call itself is the contract.
- A new test must be able to fail: it encodes a specified behavior or edge case
  that a plausible bug would break. Oracle values are literals (from Excel where relevant),
  never recomputed with the code under test.
- Collection assertions also pin presence/size (`every()` on an empty array is
  true). `npm run lint:tests` enforces the cheap cases.
- Command sequences (writes, structure, move, sort, undo/redo) are also checked by the seeded differential harness in `workbook-runtime` (strict export-load after every step); a small seed set runs in the package suite, the full 200 seeds run in L3 (`npm run test:milestone`), and `npm --workspace @msheet/workbook-runtime run test:harness -- --seed N` replays a failure.
- Do not mass-delete or mass-rewrite tests. Remove a test only with a stated
  replacement or proof it is redundant. Prefer differential checks (rebuild from
  authored state equals the incremental result) for derived state.

## Escalate to the owner (stop and ask)

- Any product decision without a clear Excel precedent, or diverging from Excel.
- Raising a performance or bundle budget, adding a scope exclusion, or changing
  persisted-format compatibility.
- Architecture changes: new package, boundary rule change, new mutation path,
  any state-replacement API (HISTORY guardrail 3).
- The same bug *shape* found a second time (HISTORY guardrail 1).
- Plans longer than about five slices or any autonomous loop: present a bounded
  gate list first (HISTORY guardrail 7).

## Pace

Correctness first, then ergonomics, then breadth. Before opening a new feature
area, the staff reviewer checks that the previous one has no known silent-failure
risks open. Prefer finishing one vertical over starting two. Product breadth
(pivot milestone 7, chart types) waits for a sequenced plan in
[roadmap.md](roadmap.md).

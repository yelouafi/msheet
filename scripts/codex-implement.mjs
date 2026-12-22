import {spawnSync} from "node:child_process";
import {mkdirSync, readFileSync, writeFileSync} from "node:fs";
import path from "node:path";
import {root} from "./workspaces.mjs";

// Usage: node scripts/codex-implement.mjs --task <file> [--cd <worktree>]
// Asks Codex (workspace-write sandbox) to implement one reviewed slice under the
// implementer rules of docs/WORKFLOW.md. The task file carries the spec, the
// slice and its exit criteria (or the findings to fix). Codex never commits; the
// orchestrator verifies the report and commits.
const args = process.argv.slice(2);
const option = name => {
  const index = args.indexOf(name);
  if (index < 0) return null;
  if (!args[index + 1]) throw Error(`${name} requires a value`);
  return args[index + 1];
};
const taskPath = option("--task");
if (!taskPath) throw Error("--task <file> is required");
const cwd = path.resolve(root, option("--cd") ?? ".");
const model = process.env.CODEX_MODEL ?? "gpt-6.2-sol";
const effort = process.env.CODEX_EFFORT ?? "high";
const cpus = process.env.MSHEET_AGENT_CPUS ?? "4";

const prompt = `You implement exactly one slice of a reviewed spec in msheet, an
Excel-like spreadsheet. Read AGENTS.md and docs/WORKFLOW.md (test policy) first,
then the code you will change.

Rules:
- Stay inside the task. If the spec is ambiguous or wrong, stop and report the
  question instead of guessing; do not make product decisions.
- Put logic in its owning layer (AGENTS.md). No state-replacement APIs, second
  mutation paths, or reaching into runtime internals from features.
- Write behavior tests at the owning layer for every exit criterion. Assert
  results and published state, not call counts. Pin collection sizes. Use literal
  oracle values. For a bug fix, write the test first and see it fail.
- Do not raise performance or bundle budgets, weaken or delete existing tests,
  or edit unrelated files. Do not write status files. Do not commit.
- CPU: MSHEET_AGENT_CPUS=${cpus}; run heavy jobs one at a time, in the
  foreground. Never kill processes by name; kill only PIDs you started.
- Leave no scratch files (zz-* or similar) in the repository.
- If you stop to ask a question before implementing, report immediately: do not
  run the full gate on an unchanged tree.

While iterating, run only the owning package's tests (\`npm --workspace <pkg> run
test -- --maxWorkers=${cpus}\` or a single test file) and \`npm run typecheck -- <pkg>\`.
Before reporting, run \`MSHEET_GATE_LOCK_DIR=.tmp/gate-lock MSHEET_AGENT_CPUS=${cpus} npm run verify:change\`
(the sandbox cannot write the default lock under .git). If you fix failures it
found, run it again; report the last run (at most three runs). A failure only in
WorkbookWorkspace.resize.dom.test.tsx "clamps row resize drag" is known to fail
inside the Codex sandbox (it passes outside it): report it and move on.
Mutation testing is disabled: when asked for mutants, apply each manual mutant,
confirm a focused test fails, and revert it.

Report (markdown, under 700 words): files changed, tests added (what each
proves), exit criteria with test names, mutant results, gate results with
timings, open questions. Report failures verbatim; never describe a failing or
skipped step as passing.

## Task

${readFileSync(path.resolve(root, taskPath), "utf8")}`;

const outDir = path.join(root, ".tmp", "codex");
mkdirSync(outDir, {recursive: true});
const stamp = new Date().toISOString().replace(/[:.]/g, "-");
const promptFile = path.join(outDir, `implement-${stamp}.prompt.md`);
const reportFile = path.join(outDir, `implement-${stamp}.md`);
writeFileSync(promptFile, prompt);

console.log(`Codex implement: ${model} (${effort}), cwd ${path.relative(root, cwd) || "."}`);
const result = spawnSync("codex", [
  "exec", "-m", model, "-c", `model_reasoning_effort="${effort}"`,
  "-s", "workspace-write", "-o", reportFile, "-",
], {cwd, input: prompt, stdio: ["pipe", "ignore", "inherit"], encoding: "utf8"});
if (result.error) throw result.error;
if (result.status !== 0) {
  console.error(`codex exited with ${result.status}`);
  process.exit(result.status ?? 1);
}
console.log(`Report: ${path.relative(root, reportFile)}\n`);
console.log(readFileSync(reportFile, "utf8"));

import {spawnSync} from "node:child_process";
import {mkdirSync, readFileSync, writeFileSync} from "node:fs";
import path from "node:path";
import {root} from "./workspaces.mjs";
import {changedFiles, parseBaseFlag} from "./changed-files.mjs";

// Usage: node scripts/codex-challenge.mjs [--base <ref>] [--spec <file>] [--focus <text>]
// Asks Codex (read-only sandbox) to adversarially review the current change.
// Findings are claims to verify, not facts: the orchestrator reproduces each one
// with a test or rejects it with a reason (docs/WORKFLOW.md).
const args = process.argv.slice(2);
const option = name => {
  const index = args.indexOf(name);
  if (index < 0) return null;
  if (!args[index + 1]) throw Error(`${name} requires a value`);
  return args[index + 1];
};
const specPath = option("--spec");
const focus = option("--focus");
const model = process.env.CODEX_MODEL ?? "gpt-6.1-sol";
const effort = process.env.CODEX_EFFORT ?? "high";

const {base, files} = changedFiles(parseBaseFlag(args));
if (files.length === 0) {
  console.log("No changes to challenge.");
  process.exit(0);
}

const prompt = `You are an adversarial reviewer for msheet, an Excel-like spreadsheet.
Read AGENTS.md and docs/HISTORY.md (the "bug class" and "standing guardrails"
sections) first. Then review the change: run \`git diff ${base}\` and read these
changed or untracked files in full where relevant:
${files.map(file => `- ${file}`).join("\n")}
${specPath ? `\nThe intended behavior is specified here (treat it as the contract):\n\n${readFileSync(path.resolve(root, specPath), "utf8")}\n` : ""}${focus ? `\nFocus especially on: ${focus}\n` : ""}
Find, and verify by reading code (and running focused tests if useful; do not run
the full suite, do not modify files):
1. Untested behavior: behavior this change adds or alters that no test would
   catch if broken. For each, give the concrete source mutation and the test(s)
   that would still pass.
2. Weak tests in the change: assertions that cannot fail (e.g. every()/some() on
   a possibly empty collection, existence-only checks, spies pinning internals,
   oracle values recomputed with the code under test).
3. Invariant violations: anything matching the HISTORY bug shapes (second
   mutation path, preflight and commit deriving the same answer separately,
   repair instead of discard, undo re-running semantics, stale derived state,
   shared mutable nested objects, swallowed failures) or AGENTS.md ownership
   rules (meaning in React, geometry outside renderer, persisted displayLanguage).
4. Spreadsheet semantics: wrong or missing handling of undo/redo, structural
   edits, copy/paste, spills, multiple sheets, persistence/reload, or divergence
   from Excel behavior.

Report only findings you verified. No style nits. Output markdown:
a table with columns: severity (high/medium/low), location (file:line), finding,
evidence (mutation or failing scenario), suggested failing test. Then one line:
"Verified clean areas:" listing what you checked and found sound. Under 900 words.`;

const outDir = path.join(root, ".tmp", "codex");
mkdirSync(outDir, {recursive: true});
const stamp = new Date().toISOString().replace(/[:.]/g, "-");
const promptFile = path.join(outDir, `challenge-${stamp}.prompt.md`);
const reportFile = path.join(outDir, `challenge-${stamp}.md`);
writeFileSync(promptFile, prompt);

console.log(`Codex challenge: ${model} (${effort}), base ${base.slice(0, 12)}, ${files.length} file(s)`);
const result = spawnSync("codex", [
  "exec", "-m", model, "-c", `model_reasoning_effort="${effort}"`,
  "-s", "read-only", "-o", reportFile, "-",
], {cwd: root, input: prompt, stdio: ["pipe", "ignore", "inherit"], encoding: "utf8"});
if (result.error) throw result.error;
if (result.status !== 0) {
  console.error(`codex exited with ${result.status}`);
  process.exit(result.status ?? 1);
}
console.log(`Report: ${path.relative(root, reportFile)}\n`);
console.log(readFileSync(reportFile, "utf8"));

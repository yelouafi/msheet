import {spawnSync} from "node:child_process";
import {fileURLToPath} from "node:url";
import {root} from "./workspaces.mjs";
import {parseBaseFlag} from "./changed-files.mjs";
import {incomplete, runMutation} from "./mutation.mjs";

// Usage: node scripts/verify-change.mjs [--base <ref>] [--skip-mutation] [--allow-untested <file>]...
// Per-change gate: lint:tests (changed) -> test:changed -> mutation (changed), then one summary.
// Lint and test failures stop the run. Mutation survivors do not change the exit code, but each
// one must be killed with an assertion or justified as an equivalent mutant before the change is done.
const args = process.argv.slice(2);
const base = parseBaseFlag(args);
const baseArgs = base ? ["--base", base] : [];
const allowArgs = args.flatMap((arg, i) => arg === "--allow-untested" ? [arg, args[i + 1]] : []);
const skipMutation = args.includes("--skip-mutation");
const steps = [];

const run = (label, script) => {
  console.log(`\n=== ${label}`);
  const started = Date.now();
  const result = spawnSync("node", [script, ...baseArgs], {cwd: root, stdio: "inherit"});
  const ok = result.status === 0;
  steps.push({label, ok, seconds: (Date.now() - started) / 1000});
  return ok;
};

const summarize = mutation => {
  console.log("\n=== verify:change summary");
  for (const step of steps) console.log(`  ${step.ok ? "PASS" : "FAIL"}  ${step.label} (${step.seconds.toFixed(1)}s)`);
  if (skipMutation) console.log("  SKIP  mutation (--skip-mutation)");
  else if (!mutation) console.log("  SKIP  mutation (earlier step failed)");
  if (mutation) {
    const {survivors, noRelatedTests, noMutants, allowedUntested, failed} = mutation;
    console.log(`  ${failed.length || noRelatedTests.length ? "FAIL" : "DONE"}  mutation: ${survivors.length} survivor(s), ${noRelatedTests.length} file(s) without related tests, ${noMutants.length} file(s) with no mutants${failed.length ? `, Stryker failed for ${failed.join(", ")}` : ""}`);
    if (allowedUntested.length) console.log(`  NOTE  allowed untested (--allow-untested): ${allowedUntested.join(", ")}`);
    if (noRelatedTests.length) console.log(`  INCOMPLETE: untested changed source: ${noRelatedTests.join(", ")}`);
    if (survivors.length) console.log("  ACTION: kill each survivor with an assertion or justify it as an equivalent mutant (listed above).");
    if (noRelatedTests.length) console.log("  ACTION: add tests for them, or pass --allow-untested <file> for type-only/declarative files.");
  }
};

let mutation;
let ok = run("lint:tests (changed)", "scripts/lint-tests.mjs") && run("test:changed", "scripts/test-changed.mjs");
if (ok && !skipMutation) {
  console.log("\n=== mutation (changed)");
  const started = Date.now();
  mutation = await runMutation([...baseArgs, ...allowArgs]);
  steps.push({label: "mutation run", ok: mutation.failed.length === 0 && !incomplete(mutation), seconds: (Date.now() - started) / 1000});
  ok = mutation.failed.length === 0 && !incomplete(mutation);
}
summarize(mutation);
process.exit(ok ? 0 : 1);

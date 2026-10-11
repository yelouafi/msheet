import {spawnSync} from "node:child_process";
import {fileURLToPath} from "node:url";
import {root} from "./workspaces.mjs";
import {parseBaseFlag} from "./changed-files.mjs";
import {MUTATION_DISABLED, incomplete, runMutation} from "./mutation.mjs";
import {withGateLock} from "./gate-lock.mjs";

// Usage: node scripts/verify-change.mjs [--base <ref>] [--allow-untested <file>]...
// Per-change gate: corpus base check -> lint:tests (changed) -> test:changed -> untested-source check (changed source
// that no test imports fails), then one summary. Mutation testing (--mutation) is disabled by the
// owner until further notice.
const args = process.argv.slice(2);
const base = parseBaseFlag(args);
const baseArgs = base ? ["--base", base] : [];
const allowArgs = args.flatMap((arg, i) => arg === "--allow-untested" ? [arg, args[i + 1]] : []);
if (args.includes("--mutation")) { console.error(`verify:change: ${MUTATION_DISABLED}`); process.exit(2); }
const withMutation = false;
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
  if (!mutation) console.log("  SKIP  untested-source check (earlier step failed)");
  else if (!withMutation) console.log("  SKIP  mutation (opt-in: --mutation)");
  if (mutation) {
    const {survivors, noRelatedTests, noMutants, allowedUntested, failed} = mutation;
    if (withMutation) console.log(`  ${failed.length || incomplete(mutation) ? "FAIL" : "DONE"}  mutation: ${survivors.length} survivor(s), ${noRelatedTests.length} file(s) without related tests, ${noMutants.length} file(s) with no mutants${failed.length ? `, Stryker failed for ${failed.join(", ")}` : ""}`);
    else console.log(`  ${noRelatedTests.length ? "FAIL" : "PASS"}  untested-source check: ${noRelatedTests.length} changed file(s) without related tests`);
    if (allowedUntested.length) console.log(`  NOTE  allowed untested (--allow-untested): ${allowedUntested.join(", ")}`);
    if (noRelatedTests.length) console.log(`  INCOMPLETE: untested changed source: ${noRelatedTests.join(", ")}`);
    if (survivors.length) console.log("  ACTION: kill each survivor with an assertion or justify it as an equivalent mutant (listed above).");
    if (noRelatedTests.length) console.log("  ACTION: add tests for them, or pass --allow-untested <file> for type-only/declarative files.");
  }
};

await withGateLock("verify:change", async () => {
  let mutation;
  let ok = run("corpus base check", "scripts/check-corpus-base.mjs") && run("lint:tests (changed)", "scripts/lint-tests.mjs") && run("test:changed", "scripts/test-changed.mjs");
  if (ok) {
    console.log(withMutation ? "\n=== mutation (changed lines)" : "\n=== untested-source check");
    const started = Date.now();
    mutation = await runMutation([...baseArgs, ...allowArgs, ...(withMutation ? [] : ["--selection-only"])]);
    steps.push({label: withMutation ? "mutation run" : "untested-source check", ok: mutation.failed.length === 0 && !incomplete(mutation), seconds: (Date.now() - started) / 1000});
    ok = mutation.failed.length === 0 && !incomplete(mutation);
  }
  summarize(mutation);
  process.exit(ok ? 0 : 1);
});

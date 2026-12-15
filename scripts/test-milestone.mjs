import {spawnSync} from "node:child_process";
import {readWorkspaces, root} from "./workspaces.mjs";
import {withGateLock} from "./gate-lock.mjs";

// L3 (docs/WORKFLOW.md): the full local suite, once per milestone, at a time the
// owner chooses. Build + repository checks + every workspace's tests (npm test),
// capacity tests, the seeded differential harness at full seed count, browser
// E2E and bundle budgets. Holds the gate lock so no other heavy run overlaps.
const steps = [["npm test", "npm", ["test"]]];
for (const workspace of readWorkspaces().workspaces) {
  if (workspace.scripts["test:harness"]) steps.push([`test:harness ${workspace.name}`, "npm", ["--workspace", workspace.name, "run", "test:harness", "--", "--seeds", "200"]]);
}
steps.push(["browser E2E", "node", ["scripts/run-e2e.mjs"]], ["bundle budgets", "npm", ["run", "check:bundle-size"]]);

await withGateLock("test:milestone", () => {
  const results = [];
  for (const [label, command, args] of steps) {
    console.log(`\n=== ${label}`);
    const started = Date.now();
    const status = spawnSync(command, args, {cwd: root, stdio: "inherit"}).status;
    results.push({label, ok: status === 0, seconds: (Date.now() - started) / 1000});
    if (status !== 0) break;
  }
  console.log("\n=== test:milestone summary");
  for (const {label, ok, seconds} of results) console.log(`  ${ok ? "PASS" : "FAIL"}  ${label} (${seconds.toFixed(0)}s)`);
  for (const [label] of steps.slice(results.length)) console.log(`  SKIP  ${label}`);
  process.exit(results.every(result => result.ok) && results.length === steps.length ? 0 : 1);
});

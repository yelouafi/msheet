import {spawnSync} from "node:child_process";
import {readWorkspaces, topologicalOrder, withReverseDependents, root} from "./workspaces.mjs";

// Usage: node scripts/test-changed.mjs [--base <ref>] [--all] [--dry-run]
// Runs typecheck + tests for workspaces changed since the base (default: merge-base
// with the upstream branch, else HEAD; plus uncommitted and untracked files) and
// their transitive dependents.
const args = process.argv.slice(2);
const flag = name => args.includes(name);
const baseIndex = args.indexOf("--base");
if (baseIndex >= 0 && !args[baseIndex + 1]) throw Error("--base requires a ref");
const dryRun = flag("--dry-run"), all = flag("--all");

const git = (...gitArgs) => {
  const result = spawnSync("git", gitArgs, {cwd: root, encoding: "utf8"});
  if (result.status !== 0) throw Error(`git ${gitArgs.join(" ")} failed: ${result.stderr.trim()}`);
  return result.stdout.split("\n").filter(Boolean);
};

const graph = readWorkspaces();
const order = topologicalOrder(graph);
let affected, notes = [], runCheck = false;

if (all) {
  affected = new Set(order.map(workspace => workspace.name));
  runCheck = true;
  notes.push("--all: every workspace plus repository checks");
} else {
  const upstream = spawnSync("git", ["rev-parse", "--verify", "--quiet", "@{upstream}"], {cwd: root, encoding: "utf8"});
  const defaultBase = upstream.status === 0 ? git("merge-base", "HEAD", "@{upstream}")[0] : "HEAD";
  const base = baseIndex >= 0 ? args[baseIndex + 1] : defaultBase;
  const files = [...new Set([
    ...git("diff", "--name-only", base),
    ...git("ls-files", "--others", "--exclude-standard"),
  ])].sort();
  notes.push(`base ${base.slice(0, 12)}, ${files.length} changed file(s)`);
  const changed = new Set(), outside = [];
  for (const file of files) {
    const owner = graph.workspaces.filter(workspace => file.startsWith(`${workspace.dir}/`)).sort((a, b) => b.dir.length - a.dir.length)[0];
    if (owner) changed.add(owner.name);
    else outside.push(file);
  }
  // Docs and agent notes need no run; scripts and other root files (package.json,
  // lockfile, tsconfig) can affect the repository checks.
  const docsOnly = file => file.startsWith("docs/") || file.startsWith(".codex/") || file.startsWith(".claude/") || /\.md$/.test(file);
  const checkFiles = outside.filter(file => !docsOnly(file));
  runCheck = checkFiles.length > 0;
  if (checkFiles.length > 0) notes.push(`non-workspace files (run npm run check): ${checkFiles.join(", ")}`);
  if (outside.length > checkFiles.length) notes.push(`docs-only paths ignored: ${outside.filter(docsOnly).join(", ")}`);
  affected = withReverseDependents(graph, changed);
  if (changed.size > 0) notes.push(`changed: ${[...changed].join(", ")}`);
}

const plan = order.filter(workspace => affected.has(workspace.name));
console.log(notes.join("\n"));
if (plan.length === 0 && !runCheck) {
  console.log("Nothing to run (no workspace or script changes).");
  process.exit(0);
}
console.log("Plan:");
for (const workspace of plan) console.log(`  typecheck + test  ${workspace.name}`);
if (runCheck) console.log("  npm run check");
if (dryRun) process.exit(0);

const run = (label, command, commandArgs) => {
  console.log(`\n> ${label}`);
  const result = spawnSync(command, commandArgs, {cwd: root, stdio: "inherit"});
  if (result.status !== 0) {
    console.error(`\nFAILED: ${label}`);
    process.exit(result.status ?? 1);
  }
};
if (runCheck) run("npm run check", "npm", ["run", "check"]);
for (const workspace of plan) {
  run(`typecheck ${workspace.name}`, "node", ["scripts/typecheck.mjs", workspace.name]);
  if (workspace.scripts.test) run(`test ${workspace.name}`, "npm", ["--workspace", workspace.name, "run", "test"]);
}
console.log("\ntest:changed passed.");

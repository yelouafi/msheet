import {spawnSync} from "node:child_process";
import {createHash} from "node:crypto";
import {existsSync, mkdirSync, readFileSync, writeFileSync} from "node:fs";
import path from "node:path";
import {readWorkspaces, withReverseDependents, root} from "./workspaces.mjs";
import {changedFiles, isLintableTestFile, ownerWorkspace} from "./changed-files.mjs";

// Claude Code Stop and SubagentStop hook (.claude/settings.json). Fast static
// checks on the uncommitted change: test-smell lint on changed tests, typecheck
// of changed workspaces and their dependents, and package boundaries. Exit 2
// sends the failure back to the agent. A passing tree is cached by content hash
// so idle turns cost nothing. Full gate: npm run verify:change.
const rawInput = (() => { try { return readFileSync(0, "utf8"); } catch { return ""; } })();
let hookInput = {};
try { hookInput = JSON.parse(rawInput || "{}"); } catch {}

// A subagent working in its own git worktree is checked against that worktree,
// using the worktree's copy of this script.
if (hookInput.cwd) {
  const top = spawnSync("git", ["rev-parse", "--show-toplevel"], {cwd: hookInput.cwd, encoding: "utf8"});
  const worktree = top.status === 0 ? top.stdout.trim() : "";
  const script = path.join(worktree, "scripts", "quick-check.mjs");
  if (worktree && path.resolve(worktree) !== path.resolve(root) && existsSync(script)) {
    const result = spawnSync("node", [script], {cwd: worktree, input: JSON.stringify({...hookInput, cwd: undefined}), stdio: ["pipe", "inherit", "inherit"]});
    process.exit(result.status ?? 1);
  }
}

const {files} = changedFiles("HEAD");
const relevant = files.filter(file => /\.(m?[jt]sx?|json)$/.test(file) && !file.startsWith(".claude/"));
if (relevant.length === 0) process.exit(0);

const hash = createHash("sha256");
hash.update(spawnSync("git", ["diff", "HEAD"], {cwd: root, encoding: "utf8", maxBuffer: 1 << 28}).stdout);
for (const file of relevant) {
  const absolute = path.join(root, file);
  hash.update(file);
  if (existsSync(absolute)) hash.update(readFileSync(absolute));
}
const digest = hash.digest("hex");
const stateDir = path.join(root, ".tmp", "quick-check");
mkdirSync(stateDir, {recursive: true});
const read = name => { try { return readFileSync(path.join(stateDir, name), "utf8"); } catch { return ""; } };
if (read("passed") === digest) process.exit(0);
// Feedback is given at most once per stop: if the agent already got it and stops
// again, let it (it may need the owner, or background agents are still editing
// the tree, which changes the digest on every attempt).
if (hookInput.stop_hook_active) process.exit(0);

const graph = readWorkspaces();
const changed = new Set(relevant.map(file => ownerWorkspace(graph.workspaces, file)?.name).filter(Boolean));
const affected = [...withReverseDependents(graph, changed)];
const tests = relevant.filter(isLintableTestFile);

const steps = [];
if (tests.length > 0) steps.push(["test-smell lint", "node", ["scripts/lint-tests.mjs", "--base", "HEAD"]]);
if (affected.length > 0) steps.push([`typecheck ${affected.length} workspace(s)`, "node", ["scripts/typecheck.mjs", ...affected]]);
steps.push(["package boundaries", "npm", ["run", "-s", "check:boundaries"]]);

for (const [label, command, args] of steps) {
  const result = spawnSync(command, args, {cwd: root, encoding: "utf8", maxBuffer: 1 << 26});
  if (result.status !== 0) {
    writeFileSync(path.join(stateDir, "failed"), digest);
    const output = `${result.stdout ?? ""}${result.stderr ?? ""}`.trim().split("\n").slice(-40).join("\n");
    process.stderr.write(`quick-check failed: ${label}\n${output}\nFix this before finishing, or explain why it cannot be fixed.\n`);
    process.exit(2);
  }
}
writeFileSync(path.join(stateDir, "passed"), digest);

import {availableParallelism} from "node:os";
import {readFileSync, readdirSync, existsSync} from "node:fs";
import {fileURLToPath} from "node:url";
import {join} from "node:path";

// CPU share for one agent's tools (typecheck, vitest, Stryker). Several agents run
// in parallel; set MSHEET_AGENT_CPUS so they do not each claim every core.
export const agentCpus = () => Math.max(1, Number(process.env.MSHEET_AGENT_CPUS) || availableParallelism());

export const root = fileURLToPath(new URL("../", import.meta.url));

// Workspace globs are fixed by the root package.json ("apps/*", "packages/*").
export function readWorkspaces() {
  const rootManifest = JSON.parse(readFileSync(join(root, "package.json"), "utf8"));
  const dirs = [];
  for (const pattern of rootManifest.workspaces) {
    const parent = pattern.replace(/\/\*$/, "");
    for (const entry of readdirSync(join(root, parent), {withFileTypes: true})) {
      const dir = `${parent}/${entry.name}`;
      if (entry.isDirectory() && existsSync(join(root, dir, "package.json"))) dirs.push(dir);
    }
  }
  const workspaces = dirs.sort().map(dir => {
    const manifest = JSON.parse(readFileSync(join(root, dir, "package.json"), "utf8"));
    return {name: manifest.name, dir, scripts: manifest.scripts ?? {}, manifest, dependencies: []};
  });
  const byName = new Map(workspaces.map(workspace => [workspace.name, workspace]));
  for (const workspace of workspaces) {
    const declared = {...workspace.manifest.dependencies, ...workspace.manifest.devDependencies};
    workspace.dependencies = Object.keys(declared).filter(name => byName.has(name)).sort();
  }
  return {workspaces, byName};
}

// Dependencies first; ties broken by name so the order is deterministic.
// devDependency cycles exist (test-only imports between formula packs and the
// full preset); a back edge is skipped and reported in `cycles` rather than fatal.
export function topologicalOrder({workspaces}, cycles = []) {
  const order = [], state = new Map();
  const visit = (workspace, trail) => {
    if (state.get(workspace.name) === "done") return;
    if (state.get(workspace.name) === "visiting") {
      cycles.push([...trail.slice(trail.indexOf(workspace.name)), workspace.name]);
      return;
    }
    state.set(workspace.name, "visiting");
    for (const name of workspace.dependencies) visit(workspaces.find(candidate => candidate.name === name), [...trail, workspace.name]);
    state.set(workspace.name, "done");
    order.push(workspace);
  };
  for (const workspace of [...workspaces].sort((a, b) => a.name.localeCompare(b.name))) visit(workspace, []);
  return order;
}

// The given workspace names plus everything that transitively depends on them.
export function withReverseDependents({workspaces}, names) {
  const affected = new Set(names);
  for (let grew = true; grew;) {
    grew = false;
    for (const workspace of workspaces) {
      if (!affected.has(workspace.name) && workspace.dependencies.some(name => affected.has(name))) {
        affected.add(workspace.name);
        grew = true;
      }
    }
  }
  return affected;
}

if (process.argv[1] === fileURLToPath(import.meta.url)) {
  const graph = readWorkspaces(), cycles = [];
  for (const workspace of topologicalOrder(graph, cycles)) console.log(`${workspace.name}\t${workspace.dir}\t${workspace.dependencies.join(",")}`);
  for (const cycle of cycles) console.error(`cycle (back edge skipped): ${cycle.join(" -> ")}`);
}

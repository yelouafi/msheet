import {spawn, spawnSync} from "node:child_process";
import ts from "typescript";
import {cpus} from "node:os";
import {mkdirSync, readFileSync, writeFileSync, existsSync, rmSync} from "node:fs";
import {join} from "node:path";
import {fileURLToPath} from "node:url";
import {agentCpus, readWorkspaces, root} from "./workspaces.mjs";
import {withGateLock} from "./gate-lock.mjs";
import {changedFiles, defaultBase, isSourceFile} from "./changed-files.mjs";
import {relatedTests} from "./mutation/related-tests.mjs";
import {countStatuses, formatSurvivor, groupByWorkspace, survivorsFromReport} from "./mutation/report.mjs";

// Usage: node scripts/mutation.mjs [--base <ref>] [--allow-untested <file>]...
//          [--budget-minutes <n>] [--whole-files] [--selection-only] [files...]
// Mutation-tests the changed lines of changed source files (explicit files and
// --whole-files: entire files) against only the test files that transitively
// import them, within a wall-clock budget (default 15 min, MUTATION_BUDGET_MINUTES). Survivors are reported, not fatal: each one
// must be killed by a new assertion or justified as an equivalent mutant.
// A source file with no related tests makes the run INCOMPLETE (non-zero) unless it is
// named with --allow-untested (type-only or declarative files).

// Splits repeatable `--allow-untested <file>` pairs and `--base <ref>` out of argv.
export function parseMutationArgs(argv) {
  const rest = [], allowUntested = [];
  let selectionOnly = false, base, budgetMinutes = process.env.MUTATION_BUDGET_MINUTES ? Number(process.env.MUTATION_BUDGET_MINUTES) : 15, wholeFiles = false;
  for (let i = 0; i < argv.length; i++) {
    if (argv[i] === "--whole-files") wholeFiles = true;
    else if (argv[i] === "--selection-only") selectionOnly = true;
    else if (argv[i] === "--budget-minutes") {
      budgetMinutes = Number(argv[++i]);
      if (!Number.isFinite(budgetMinutes) || budgetMinutes < 0) throw Error("--budget-minutes requires a number >= 0 (0 = unlimited)");
    } else if (argv[i] === "--allow-untested") {
      if (!argv[i + 1]) throw Error("--allow-untested requires a file");
      allowUntested.push(argv[++i]);
    } else if (argv[i] === "--base") {
      if (!argv[i + 1]) throw Error("--base requires a ref");
      base = argv[++i];
    } else rest.push(argv[i]);
  }
  return {base, allowUntested, budgetMinutes, wholeFiles, selectionOnly, files: rest.filter(arg => !arg.startsWith("--"))};
}

// Added/changed line ranges of a file from `git diff -U0` output (new-file side).
// The gate checks that tests cover the change, so only these lines are mutated.
export function parseHunkRanges(diff) {
  const ranges = [];
  for (const match of diff.matchAll(/^@@ -\d+(?:,\d+)? \+(\d+)(?:,(\d+))? @@/gm)) {
    const start = Number(match[1]), count = match[2] === undefined ? 1 : Number(match[2]);
    if (count === 0) continue;
    const end = start + count - 1, last = ranges.at(-1);
    if (last && start <= last[1] + 1) last[1] = Math.max(last[1], end);
    else ranges.push([start, end]);
  }
  return ranges;
}

function changedLineRanges(base, repoFile) {
  const tracked = spawnSync("git", ["ls-files", "--error-unmatch", repoFile], {cwd: root, encoding: "utf8"});
  if (tracked.status !== 0) return null; // untracked: the whole file is new
  const diff = spawnSync("git", ["diff", "-U0", base ?? defaultBase(), "--", repoFile], {cwd: root, encoding: "utf8", maxBuffer: 1 << 26});
  return parseHunkRanges(diff.stdout);
}

// Mutants that actually exercised tests: everything except Ignored (static, excluded) mutants.
export function realMutantCount(reportFile) {
  return (reportFile?.mutants ?? []).filter(mutant => mutant.status !== "Ignored").length;
}

export const incomplete = result => result.noRelatedTests.length > 0 || result.overBudget.length > 0;
export const mutationExitCode = result => result.failed.length > 0 || incomplete(result) ? 1 : 0;

// True when the file emits JavaScript. Type-only modules have nothing to mutate and
// make Stryker abort ("No tests were executed"), so they are reported, not run.
export function hasRuntimeCode(file) {
  let source;
  try { source = readFileSync(file, "utf8"); } catch { return true; }
  const output = ts.transpileModule(source, {compilerOptions: {module: ts.ModuleKind.ESNext, target: ts.ScriptTarget.ES2022, verbatimModuleSyntax: false}}).outputText;
  return output.replace(/\/\/.*$|\/\*[\s\S]*?\*\//gm, "").replace(/export\s*\{\s*\};?/g, "").trim().length > 0;
}

const realEffects = {
  hasRuntimeCode,
  readWorkspaces,
  changedFiles: base => changedFiles(base).files,
  relatedTests,
  exists: existsSync,
  changedLineRanges,
  writeConfig: (file, config) => { mkdirSync(join(file, ".."), {recursive: true}); writeFileSync(file, JSON.stringify(config, null, 2)); },
  removeReport: file => rmSync(file, {force: true}),
  readReport: file => existsSync(file) ? JSON.parse(readFileSync(file, "utf8")) : undefined,
  // The sandbox lives inside the package, where `vitest run src/__tests__` would also
  // match its instrumented copies; never leave it behind, even after an abort.
  // Over budget, the whole Stryker process group (runner + workers) is killed and
  // the run is reported as incomplete rather than left grinding.
  runStryker: (configFile, cwd, tests, budgetMinutes) => new Promise(resolve => {
    const sandbox = join(cwd, ".stryker-tmp");
    rmSync(sandbox, {recursive: true, force: true});
    const child = spawn("npx", ["stryker", "run", configFile], {
      cwd, detached: true, stdio: ["ignore", "inherit", "inherit"], env: {...process.env, MUTATION_TESTS: tests.join(",")},
    });
    let overBudget = false;
    const timer = budgetMinutes > 0 ? setTimeout(() => {
      overBudget = true;
      try { process.kill(-child.pid, "SIGKILL"); } catch {}
    }, budgetMinutes * 60_000) : null;
    child.on("exit", status => {
      if (timer) clearTimeout(timer);
      rmSync(sandbox, {recursive: true, force: true});
      resolve(overBudget ? "over-budget" : status);
    });
  }),
  concurrency: Math.max(1, Number(process.env.MUTATION_CONCURRENCY)
    || (process.env.MSHEET_AGENT_CPUS ? Math.floor(agentCpus() / 2) : Math.floor(cpus().length / 4))),
};

export async function runMutation(argv, {log = console.log, ...overrides} = {}) {
  const fx = {...realEffects, ...overrides};
  const {base, allowUntested, budgetMinutes, wholeFiles, selectionOnly, files: explicit} = parseMutationArgs(argv);
  // Explicit files are mutated whole; changed files only on their changed lines.
  const lineScoped = !wholeFiles && explicit.length === 0;
  const {workspaces} = fx.readWorkspaces();
  const files = explicit.length ? explicit : fx.changedFiles(base).filter(isSourceFile);
  const {groups, unowned} = groupByWorkspace(workspaces, files);
  const result = {survivors: [], noRelatedTests: [], allowedUntested: [], noMutants: [], viaBarrel: [], skipped: [...unowned], failed: [], overBudget: [], ran: 0, statuses: {}, cleanFiles: 0};
  if (files.length === 0) log("mutation: no changed source files.");
  for (const file of unowned) log(`mutation: ${file} is not under a workspace; skipped.`);

  const outDir = join(root, ".tmp/mutation");
  for (const {workspace, files: pkgFiles} of groups.values()) {
    const pkgDir = join(root, workspace.dir);
    const missing = pkgFiles.filter(file => !fx.exists(join(pkgDir, file)));
    for (const file of missing) { result.skipped.push(`${workspace.dir}/${file}`); log(`mutation: ${workspace.dir}/${file} does not exist (deleted); skipped.`); }
    const typeOnly = pkgFiles.filter(file => !missing.includes(file) && !fx.hasRuntimeCode(join(pkgDir, file)));
    for (const file of typeOnly) { result.noMutants.push(`${workspace.dir}/${file}`); log(`mutation: ${workspace.dir}/${file}: type-only, nothing to mutate.`); }
    const present = pkgFiles.filter(file => !missing.includes(file) && !typeOnly.includes(file));
    const {byTarget, viaBarrel = []} = fx.relatedTests(pkgDir, present);
    for (const file of viaBarrel) result.viaBarrel.push(`${workspace.dir}/${file}`);
    const targets = [];
    for (const file of present) {
      const repoPath = `${workspace.dir}/${file}`;
      if (byTarget[file].length > 0) { targets.push(file); continue; }
      if (allowUntested.includes(repoPath)) { result.allowedUntested.push(repoPath); log(`mutation: ${repoPath}: no related tests (allowed by --allow-untested).`); }
      else { result.noRelatedTests.push(repoPath); log(`mutation: ${repoPath}: no related tests (no test imports it, even through barrels).`); }
    }
    // --selection-only: the cheap "every changed source has a related test" check, no Stryker.
    if (selectionOnly) continue;
    const mutate = [];
    for (const file of [...targets]) {
      const ranges = lineScoped ? fx.changedLineRanges(base, `${workspace.dir}/${file}`) : null;
      if (ranges === null) { mutate.push(file); continue; }
      if (ranges.length === 0) { targets.splice(targets.indexOf(file), 1); result.noMutants.push(`${workspace.dir}/${file}`); log(`mutation: ${workspace.dir}/${file}: only deletions, nothing to mutate.`); continue; }
      for (const [start, end] of ranges) mutate.push(`${file}:${start}-${end}`);
    }
    if (targets.length === 0) continue;
    const tests = [...new Set(targets.flatMap(file => byTarget[file]))].sort();
    const slug = workspace.name.replace(/^@msheet\//, "");
    const reportFile = join(outDir, `${slug}.json`);
    const configFile = join(outDir, `${slug}.stryker.json`);
    fx.removeReport(reportFile);
    fx.writeConfig(configFile, {
      testRunner: "vitest",
      coverageAnalysis: "perTest",
      mutate,
      vitest: {configFile: join(root, "scripts/mutation/vitest.config.mjs")},
      reporters: ["json"],
      jsonReporter: {fileName: reportFile},
      concurrency: fx.concurrency,
      ignoreStatic: true,
      tempDirName: ".stryker-tmp",
      cleanTempDir: true,
      disableTypeChecks: true,
    });
    log(`\nmutation ${workspace.name}: ${targets.length} file(s)${lineScoped ? ` (${mutate.length} changed-line range(s))` : ""}, ${tests.length} related test file(s), concurrency ${fx.concurrency}, budget ${budgetMinutes || "unlimited"} min`);
    const status = await fx.runStryker(configFile, pkgDir, tests, budgetMinutes);
    if (status === "over-budget") { result.overBudget.push(workspace.name); log(`mutation: ${workspace.name} exceeded the ${budgetMinutes}-minute budget; run stopped.`); continue; }
    const report = status === 0 ? fx.readReport(reportFile) : undefined;
    if (!report) { result.failed.push(workspace.name); log(`mutation: Stryker failed for ${workspace.name} (exit ${status}).`); continue; }
    result.ran += 1;
    for (const [state, count] of Object.entries(countStatuses(report))) result.statuses[state] = (result.statuses[state] ?? 0) + count;
    const rows = survivorsFromReport(report, `${workspace.dir}/`);
    result.survivors.push(...rows);
    // Stryker keys the report by package-relative path; a target absent from it, or with only
    // Ignored mutants, produced nothing to test (distinct from a clean run).
    for (const file of targets) {
      if (realMutantCount(report.files?.[file]) === 0) { result.noMutants.push(`${workspace.dir}/${file}`); log(`mutation: ${workspace.dir}/${file}: no mutants generated.`); }
      else if (!rows.some(row => row.file === `${workspace.dir}/${file}`)) result.cleanFiles += 1;
    }
  }

  log(`\nmutation: ${Object.entries(result.statuses).map(([state, count]) => `${state} ${count}`).join(", ") || "no mutants run"}`);
  if (result.survivors.length) {
    log(`Survivors (${result.survivors.length}) - kill each with an assertion or justify it as equivalent:`);
    for (const row of result.survivors) log(`  ${formatSurvivor(row)}`);
  } else if (result.cleanFiles > 0) log("No survivors in files that generated mutants.");
  if (result.noMutants.length) log(`Files with no mutants generated (${result.noMutants.length}): ${result.noMutants.join(", ")}`);
  if (result.allowedUntested.length) log(`Allowed untested (${result.allowedUntested.length}): ${result.allowedUntested.join(", ")}`);
  if (result.overBudget.length) log(`INCOMPLETE: mutation budget exceeded for ${result.overBudget.join(", ")}. Split the change, or rerun with --budget-minutes <n> (0 = unlimited) and report the time.`);
  if (result.noRelatedTests.length) log(`INCOMPLETE: untested changed source (${result.noRelatedTests.length}): ${result.noRelatedTests.join(", ")}\n  Add tests, or pass --allow-untested <file> for type-only/declarative files.`);
  return result;
}

// Mutation testing is disabled by the owner until further notice (2026-10-10); only the
// cheap untested-source check (--selection-only) still runs. Re-enable by removing this guard.
export const MUTATION_DISABLED = "mutation testing is disabled by the owner until further notice; only --selection-only runs";

if (process.argv[1] === fileURLToPath(import.meta.url)) {
  if (!process.argv.includes("--selection-only")) { console.error(`mutation: ${MUTATION_DISABLED}`); process.exit(2); }
  const result = await withGateLock("mutation", () => runMutation(process.argv.slice(2)));
  process.exit(mutationExitCode(result));
}

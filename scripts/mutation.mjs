import {spawnSync} from "node:child_process";
import ts from "typescript";
import {cpus} from "node:os";
import {mkdirSync, readFileSync, writeFileSync, existsSync, rmSync} from "node:fs";
import {join} from "node:path";
import {fileURLToPath} from "node:url";
import {readWorkspaces, root} from "./workspaces.mjs";
import {changedFiles, isSourceFile} from "./changed-files.mjs";
import {relatedTests} from "./mutation/related-tests.mjs";
import {countStatuses, formatSurvivor, groupByWorkspace, survivorsFromReport} from "./mutation/report.mjs";

// Usage: node scripts/mutation.mjs [--base <ref>] [--allow-untested <file>]... [files...]
// Mutation-tests source files (default: changed source files) against only the test
// files that transitively import them. Survivors are reported, not fatal: each one
// must be killed by a new assertion or justified as an equivalent mutant.
// A source file with no related tests makes the run INCOMPLETE (non-zero) unless it is
// named with --allow-untested (type-only or declarative files).

// Splits repeatable `--allow-untested <file>` pairs and `--base <ref>` out of argv.
export function parseMutationArgs(argv) {
  const rest = [], allowUntested = [];
  let base;
  for (let i = 0; i < argv.length; i++) {
    if (argv[i] === "--allow-untested") {
      if (!argv[i + 1]) throw Error("--allow-untested requires a file");
      allowUntested.push(argv[++i]);
    } else if (argv[i] === "--base") {
      if (!argv[i + 1]) throw Error("--base requires a ref");
      base = argv[++i];
    } else rest.push(argv[i]);
  }
  return {base, allowUntested, files: rest.filter(arg => !arg.startsWith("--"))};
}

// Mutants that actually exercised tests: everything except Ignored (static, excluded) mutants.
export function realMutantCount(reportFile) {
  return (reportFile?.mutants ?? []).filter(mutant => mutant.status !== "Ignored").length;
}

export const incomplete = result => result.noRelatedTests.length > 0;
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
  writeConfig: (file, config) => { mkdirSync(join(file, ".."), {recursive: true}); writeFileSync(file, JSON.stringify(config, null, 2)); },
  removeReport: file => rmSync(file, {force: true}),
  readReport: file => existsSync(file) ? JSON.parse(readFileSync(file, "utf8")) : undefined,
  // The sandbox lives inside the package, where `vitest run src/__tests__` would also
  // match its instrumented copies; never leave it behind, even after an abort.
  runStryker: (configFile, cwd, tests) => {
    const sandbox = join(cwd, ".stryker-tmp");
    rmSync(sandbox, {recursive: true, force: true});
    try {
      return spawnSync("npx", ["stryker", "run", configFile], {
        cwd, stdio: ["ignore", "inherit", "inherit"], env: {...process.env, MUTATION_TESTS: tests.join(",")},
      }).status;
    } finally {
      rmSync(sandbox, {recursive: true, force: true});
    }
  },
  concurrency: Math.max(1, Math.floor(cpus().length / 2)),
};

export async function runMutation(argv, {log = console.log, ...overrides} = {}) {
  const fx = {...realEffects, ...overrides};
  const {base, allowUntested, files: explicit} = parseMutationArgs(argv);
  const {workspaces} = fx.readWorkspaces();
  const files = explicit.length ? explicit : fx.changedFiles(base).filter(isSourceFile);
  const {groups, unowned} = groupByWorkspace(workspaces, files);
  const result = {survivors: [], noRelatedTests: [], allowedUntested: [], noMutants: [], viaBarrel: [], skipped: [...unowned], failed: [], ran: 0, statuses: {}, cleanFiles: 0};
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
    if (targets.length === 0) continue;
    const tests = [...new Set(targets.flatMap(file => byTarget[file]))].sort();
    const slug = workspace.name.replace(/^@msheet\//, "");
    const reportFile = join(outDir, `${slug}.json`);
    const configFile = join(outDir, `${slug}.stryker.json`);
    fx.removeReport(reportFile);
    fx.writeConfig(configFile, {
      testRunner: "vitest",
      coverageAnalysis: "perTest",
      mutate: targets,
      vitest: {configFile: join(root, "scripts/mutation/vitest.config.mjs")},
      reporters: ["json"],
      jsonReporter: {fileName: reportFile},
      concurrency: fx.concurrency,
      ignoreStatic: true,
      tempDirName: ".stryker-tmp",
      cleanTempDir: true,
      disableTypeChecks: true,
    });
    log(`\nmutation ${workspace.name}: ${targets.length} file(s), ${tests.length} related test file(s), concurrency ${fx.concurrency}`);
    const status = fx.runStryker(configFile, pkgDir, tests);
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
  if (incomplete(result)) log(`INCOMPLETE: untested changed source (${result.noRelatedTests.length}): ${result.noRelatedTests.join(", ")}\n  Add tests, or pass --allow-untested <file> for type-only/declarative files.`);
  return result;
}

if (process.argv[1] === fileURLToPath(import.meta.url)) {
  const result = await runMutation(process.argv.slice(2));
  process.exit(mutationExitCode(result));
}

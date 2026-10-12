import {spawnSync} from "node:child_process";
import {existsSync, readFileSync, readdirSync} from "node:fs";
import {join} from "node:path";
import {fileURLToPath} from "node:url";
import {defaultBase, parseBaseFlag} from "./changed-files.mjs";
import {root} from "./workspaces.mjs";

const corpusDirectory = "packages/msheet-format/src/__tests__/golden-corpus";

function git(cwd, ...args) {
  const result = spawnSync("git", args, {cwd, encoding: "utf8", maxBuffer: 1 << 26});
  if (result.status !== 0) throw new Error(`git ${args.join(" ")} failed: ${result.stderr.trim()}`);
  return result.stdout;
}

export function readCorpusBaseCandidates(base = "HEAD", cwd = root, revision) {
  const baseFiles = new Set(base ? git(cwd, "ls-tree", "-r", "--name-only", base, "--", corpusDirectory).split("\n").filter(Boolean) : []);
  const directory = join(cwd, corpusDirectory);
  const revisionFiles = revision === undefined ? undefined : new Set(git(cwd, "ls-tree", "-r", "--name-only", revision, "--", corpusDirectory).split("\n").filter(Boolean));
  const files = revisionFiles ? [...revisionFiles].map(file => file.slice(corpusDirectory.length + 1)) : existsSync(directory) ? readdirSync(directory) : [];
  const present = path => revisionFiles ? revisionFiles.has(path) : existsSync(join(cwd, path));
  const read = path => revisionFiles ? git(cwd, "show", `${revision}:${path}`) : readFileSync(join(cwd, path), "utf8");
  const names = new Set([...files, ...[...baseFiles].map(file => file.slice(corpusDirectory.length + 1))]
    .filter(file => /\.(results|msheet)\.json$/.test(file)).map(file => file.replace(/\.(results|msheet)\.json$/, "")));
  return [...names].sort().map(name => {
    const nativePath = `${corpusDirectory}/${name}.msheet.json`, resultsPath = `${corpusDirectory}/${name}.results.json`;
    if (!present(nativePath) || !present(resultsPath)) {
      if (baseFiles.has(nativePath) && baseFiles.has(resultsPath))
        throw new Error(`Corpus ${name}: fixture pair present at base is missing from the ${revision === undefined ? "working tree" : "commit"} (native/results).`);
      throw new Error(`Corpus ${name}: incomplete fixture pair (native/results). No files written.`);
    }
    return {name, native: read(nativePath), results: JSON.parse(read(resultsPath)),
      previousNative: baseFiles.has(nativePath) ? git(cwd, "show", `${base}:${nativePath}`) : undefined,
      previousResults: baseFiles.has(resultsPath) ? git(cwd, "show", `${base}:${resultsPath}`) : undefined};
  });
}

export function validateCorpusBase(planCorpusRegeneration, base, cwd = root) {
  const candidates = readCorpusBaseCandidates("HEAD", cwd);
  planCorpusRegeneration(candidates);
  base ??= defaultBase(cwd);
  // Prefilter in one git process, without simplifying away side-branch history.
  const corpusCommits = new Set(git(cwd, "log", "--full-history", "--format=%H", `${base}..HEAD`, "--", corpusDirectory)
    .trim().split("\n").filter(Boolean));
  // Do not simplify history by path: merges must also be checked against their first parent.
  const commits = git(cwd, "rev-list", "--reverse", "--topo-order", "--parents", `${base}..HEAD`).trim().split("\n").filter(Boolean);
  let checked = 0;
  for (const entry of commits) {
    const [commit, parent, ...otherParents] = entry.split(" ");
    if (!corpusCommits.has(commit)) continue;
    // Full-history path logs retain merges even when their first-parent corpus
    // is unchanged. Only those candidates need an individual diff.
    if (otherParents.length > 0 && !git(cwd, "diff-tree", "--no-commit-id", "--name-only", "-r", parent, commit, "--", corpusDirectory).trim()) continue;
    try {
      planCorpusRegeneration(readCorpusBaseCandidates(parent ?? null, cwd, commit));
    } catch (error) {
      throw new Error(`Commit ${commit}: ${error.message}`, {cause: error});
    }
    checked++;
  }
  return {workbooks: candidates.length, commits: checked};
}

if (process.argv[1] === fileURLToPath(import.meta.url)) {
  const base = parseBaseFlag(process.argv.slice(2)) ?? defaultBase();
  // Vitest loads the existing TypeScript planner with the owning package's resolver.
  const result = spawnSync(process.execPath, [join(root, "node_modules/vitest/vitest.mjs"), "run",
    "src/__tests__/corpus-base.test.mjs", "--maxWorkers=4", "-t", "validates the working-tree and committed corpus at every step"],
  {cwd: join(root, "packages/msheet-format"), stdio: "inherit", env: {...process.env, MSHEET_CORPUS_BASE: base}});
  process.exit(result.status ?? 1);
}

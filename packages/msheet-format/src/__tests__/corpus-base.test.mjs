import {spawnSync} from "node:child_process";
import {mkdirSync, mkdtempSync, rmSync, writeFileSync} from "node:fs";
import {tmpdir} from "node:os";
import {join} from "node:path";
import {expect, it} from "vitest";
import {CALCULATION_SEMANTICS_VERSION} from "@msheet/workbook-runtime";
import {readCorpusBaseCandidates, validateCorpusBase} from "../../../../scripts/check-corpus-base.mjs";
import {corpusJson} from "./helpers/corpus-projection";
import {planCorpusRegeneration} from "./helpers/corpus-regeneration";

const directory = "packages/msheet-format/src/__tests__/golden-corpus";
const results = (value, calculationSemantics = CALCULATION_SEMANTICS_VERSION) => ({
  calculationSemantics, limits: {}, sheets: {"sheet-1": {name: "Sheet1", cells: {
    A1: {input: "=1+1", value: {kind: "number", value}, spill: null, intent: "Arithmetic result."},
  }, filteredRows: {}}}, pivots: {},
});
function temporaryCorpus(run, stamp = CALCULATION_SEMANTICS_VERSION) {
  const cwd = mkdtempSync(join(tmpdir(), "corpus-base-"));
  const git = (...args) => {
    const result = spawnSync("git", args, {cwd, encoding: "utf8"});
    expect(result.status, result.stderr).toBe(0);
    return result.stdout.trim();
  };
  const write = (name, value, calculationSemantics = CALCULATION_SEMANTICS_VERSION) => {
    writeFileSync(join(cwd, directory, `${name}.results.json`), corpusJson(results(value, calculationSemantics)));
    writeFileSync(join(cwd, directory, `${name}.msheet.json`), "native fixture\n");
  };
  try {
    git("init", "-q");
    git("config", "user.email", "t@example.com"); git("config", "user.name", "t");
    mkdirSync(join(cwd, directory), {recursive: true});
    writeFileSync(join(cwd, "unrelated.txt"), "before corpus\n");
    git("add", "."); git("commit", "-q", "-m", "before corpus");
    git("branch", "upstream");
    git("config", `branch.${git("branch", "--show-current")}.remote`, ".");
    git("config", `branch.${git("branch", "--show-current")}.merge`, "refs/heads/upstream");
    write("example", 2, stamp);
    git("add", "."); git("commit", "-q", "-m", "base corpus");
    run(cwd, write, git("rev-parse", "HEAD"), git);
  } finally {rmSync(cwd, {recursive: true, force: true});}
}

it("refuses an uncommitted hand edit when the upstream merge-base predates the corpus", () => {
  temporaryCorpus((cwd, write) => {
    write("example", 3);
    expect(() => validateCorpusBase(planCorpusRegeneration, undefined, cwd)).toThrow(
      `Corpus example: results changed under calculation stamp ${CALCULATION_SEMANTICS_VERSION}: sheets.sheet-1.cells.A1.value.value; bump CALCULATION_SEMANTICS_VERSION. No files written.`);
  });
});

it("validates the working-tree and committed corpus at every step", () => {
  const candidates = readCorpusBaseCandidates("HEAD");
  expect(candidates.map(candidate => candidate.name)).toEqual([
    "filters-cf", "literals-errors", "pivots", "refs-names-tables", "rich", "spills-cycles", "structural-history", "volatile-limits",
  ]);
  validateCorpusBase(planCorpusRegeneration, process.env.MSHEET_CORPUS_BASE);
}, 10_000); // Corpus history measured 2.07s; allow headroom as history grows.
it("refuses a committed hand edit followed by an unrelated commit and names the offending commit", () => {
  temporaryCorpus((cwd, write, _base, git) => {
    write("example", 3);
    git("add", "."); git("commit", "-q", "-m", "hand edit");
    const offendingCommit = git("rev-parse", "HEAD");
    writeFileSync(join(cwd, "unrelated.txt"), "after corpus\n");
    git("add", "."); git("commit", "-q", "-m", "unrelated");
    expect(() => validateCorpusBase(planCorpusRegeneration, undefined, cwd)).toThrow(
      `Commit ${offendingCommit}: Corpus example: results changed under calculation stamp ${CALCULATION_SEMANTICS_VERSION}: sheets.sheet-1.cells.A1.value.value; bump CALCULATION_SEMANTICS_VERSION. No files written.`);
  });
});
it("allows a committed stamp bump with a changed value", () => {
  temporaryCorpus((cwd, write, _base, git) => {
    write("example", 3, 2);
    git("add", "."); git("commit", "-q", "-m", "bump and change");
    expect(validateCorpusBase(planCorpusRegeneration, undefined, cwd)).toEqual({workbooks: 1, commits: 2});
  }, 1);
});
it("skips unrelated history while validating every corpus-changing commit", () => {
  temporaryCorpus((cwd, write, _base, git) => {
    write("new", 3);
    git("add", "."); git("commit", "-q", "-m", "new workbook");
    writeFileSync(join(cwd, "unrelated.txt"), "unrelated change\n");
    git("add", "."); git("commit", "-q", "-m", "unrelated");
    expect(validateCorpusBase(planCorpusRegeneration, undefined, cwd)).toEqual({workbooks: 2, commits: 2});
  });
});
it("refuses a committed stamp-only bump", () => {
  temporaryCorpus((cwd, write, _base, git) => {
    write("example", 2, 2);
    git("add", "."); git("commit", "-q", "-m", "stamp only");
    const offendingCommit = git("rev-parse", "HEAD");
    expect(() => validateCorpusBase(planCorpusRegeneration, undefined, cwd)).toThrow(
      `Commit ${offendingCommit}: Calculation stamp bumped with no changed corpus results: add a corpus cell that exhibits this change. No files written.`);
  }, 1);
});
it("allows a new workbook added in a commit", () => {
  temporaryCorpus((cwd, write, _base, git) => {
    write("new", 3);
    git("add", "."); git("commit", "-q", "-m", "new workbook");
    expect(validateCorpusBase(planCorpusRegeneration, undefined, cwd)).toEqual({workbooks: 2, commits: 2});
  });
});
it("refuses a fixture pair deleted in a commit even when restored later", () => {
  temporaryCorpus((cwd, write, _base, git) => {
    rmSync(join(cwd, directory, "example.results.json"));
    rmSync(join(cwd, directory, "example.msheet.json"));
    git("add", "."); git("commit", "-q", "-m", "delete pair");
    const offendingCommit = git("rev-parse", "HEAD");
    write("example", 2);
    git("add", "."); git("commit", "-q", "-m", "restore pair");
    expect(() => validateCorpusBase(planCorpusRegeneration, undefined, cwd)).toThrow(
      `Commit ${offendingCommit}: Corpus example: fixture pair present at base is missing from the commit (native/results).`);
  });
});
it("honors --base for the commit range while still checking the working tree against HEAD", () => {
  temporaryCorpus((cwd, write, _base, git) => {
    write("example", 3);
    git("add", "."); git("commit", "-q", "-m", "hand edit");
    const base = git("rev-parse", "HEAD");
    expect(validateCorpusBase(planCorpusRegeneration, base, cwd)).toEqual({workbooks: 1, commits: 0});
    write("example", 4);
    expect(() => validateCorpusBase(planCorpusRegeneration, base, cwd)).toThrow(
      `Corpus example: results changed under calculation stamp ${CALCULATION_SEMANTICS_VERSION}: sheets.sheet-1.cells.A1.value.value; bump CALCULATION_SEMANTICS_VERSION. No files written.`);
  });
});
it("refuses historical same-stamp drift even after a later valid stamp bump", () => {
  temporaryCorpus((cwd, write, _base, git) => {
    write("example", 3, 1);
    git("add", "."); git("commit", "-q", "-m", "historical hand edit");
    const offendingCommit = git("rev-parse", "HEAD");
    write("example", 4, 2);
    git("add", "."); git("commit", "-q", "-m", "later valid bump");
    expect(() => validateCorpusBase(planCorpusRegeneration, undefined, cwd)).toThrow(
      `Commit ${offendingCommit}: Corpus example: results changed under calculation stamp 1: sheets.sheet-1.cells.A1.value.value; bump CALCULATION_SEMANTICS_VERSION. No files written.`);
  }, 1);
});
it("checks a merge commit against its first parent", () => {
  temporaryCorpus((cwd, write, _base, git) => {
    const branch = git("branch", "--show-current");
    git("checkout", "-q", "-b", "side");
    write("side", 9, 1);
    git("add", "."); git("commit", "-q", "-m", "side workbook");
    git("checkout", "-q", branch);
    write("example", 3, 2);
    git("add", "."); git("commit", "-q", "-m", "valid bump on first parent");
    git("merge", "--no-ff", "--no-commit", "side");
    write("example", 4, 2);
    git("add", "."); git("commit", "-q", "-m", "hand edit in merge");
    const offendingCommit = git("rev-parse", "HEAD");
    expect(() => validateCorpusBase(planCorpusRegeneration, undefined, cwd)).toThrow(
      `Commit ${offendingCommit}: Corpus example: results changed under calculation stamp 2: sheets.sheet-1.cells.A1.value.value; bump CALCULATION_SEMANTICS_VERSION. No files written.`);
  }, 1);
});
it("checks a merge matching its second parent against its original first parent", () => {
  temporaryCorpus((cwd, write, _base, git) => {
    const branch = git("branch", "--show-current");
    git("checkout", "-q", "-b", "side");
    write("example", 3, 2);
    git("add", "."); git("commit", "-q", "-m", "valid side bump");
    git("checkout", "-q", branch);
    write("example", 4, 2);
    git("add", "."); git("commit", "-q", "-m", "valid first-parent bump");
    const merge = spawnSync("git", ["merge", "--no-ff", "--no-commit", "side"], {cwd, encoding: "utf8"});
    expect(merge.status).toBe(1);
    write("example", 3, 2);
    git("add", "."); git("commit", "-q", "-m", "resolve to side corpus");
    const offendingCommit = git("rev-parse", "HEAD");
    expect(() => validateCorpusBase(planCorpusRegeneration, undefined, cwd)).toThrow(
      `Commit ${offendingCommit}: Corpus example: results changed under calculation stamp 2: sheets.sheet-1.cells.A1.value.value; bump CALCULATION_SEMANTICS_VERSION. No files written.`);
  }, 1);
});
it("checks side-branch edits even when a merge has unchanged corpus", () => {
  temporaryCorpus((cwd, write, _base, git) => {
    const branch = git("branch", "--show-current");
    git("checkout", "-q", "-b", "side");
    write("example", 3);
    git("add", "."); git("commit", "-q", "-m", "side hand edit");
    const offendingCommit = git("rev-parse", "HEAD");
    write("example", 2);
    git("add", "."); git("commit", "-q", "-m", "restore side corpus");
    git("checkout", "-q", branch);
    writeFileSync(join(cwd, "unrelated.txt"), "first-parent change\n");
    git("add", "."); git("commit", "-q", "-m", "unrelated");
    git("merge", "--no-ff", "-m", "merge restored corpus", "side");
    expect(() => validateCorpusBase(planCorpusRegeneration, undefined, cwd)).toThrow(
      `Commit ${offendingCommit}: Corpus example: results changed under calculation stamp ${CALCULATION_SEMANTICS_VERSION}: sheets.sheet-1.cells.A1.value.value; bump CALCULATION_SEMANTICS_VERSION. No files written.`);
  });
});
it("R3 refuses a fixture pair deleted from the working tree", () => {
  temporaryCorpus(cwd => {
    rmSync(join(cwd, directory, "example.results.json"));
    rmSync(join(cwd, directory, "example.msheet.json"));
    expect(() => planCorpusRegeneration(readCorpusBaseCandidates(undefined, cwd))).toThrow(
      "Corpus example: fixture pair present at base is missing from the working tree (native/results).");
  });
});
it.each(["msheet", "results"])("R3 refuses a base pair missing its %s fixture", suffix => {
  temporaryCorpus((cwd, _write, base) => {
    rmSync(join(cwd, directory, `example.${suffix}.json`));
    expect(() => planCorpusRegeneration(readCorpusBaseCandidates(base, cwd))).toThrow(
      "Corpus example: fixture pair present at base is missing from the working tree (native/results).");
  });
});
it("R3 refuses a hand-edited value with no calculation bump even after regeneration", () => {
  temporaryCorpus((cwd, write, base) => {
    write("example", 3);
    // The working-tree planner sees the hand edit as already regenerated.
    expect(planCorpusRegeneration([{name: "example", native: "native fixture\n", results: results(3),
      previousNative: "native fixture\n", previousResults: corpusJson(results(3))}])).toEqual([]);
    expect(() => planCorpusRegeneration(readCorpusBaseCandidates(base, cwd))).toThrow(
      `Corpus example: results changed under calculation stamp ${CALCULATION_SEMANTICS_VERSION}: sheets.sheet-1.cells.A1.value.value; bump CALCULATION_SEMANTICS_VERSION. No files written.`);
  });
});
it("R3 allows a new workbook absent at base", () => {
  temporaryCorpus((cwd, write, base) => {
    write("new", 3);
    const candidates = readCorpusBaseCandidates(base, cwd);
    expect(candidates.map(candidate => candidate.name)).toEqual(["example", "new"]);
    expect(planCorpusRegeneration(candidates)).toEqual([{name: "new", native: "native fixture\n", results: corpusJson(results(3))}]);
  });
});
it("R3 allows a calculation bump with a changed value", () => {
  temporaryCorpus((cwd, write, base) => {
    write("example", 3);
    const candidates = readCorpusBaseCandidates(base, cwd);
    expect(candidates).toHaveLength(1);
    expect(planCorpusRegeneration(candidates)).toEqual([{name: "example", results: corpusJson(results(3))}]);
  }, CALCULATION_SEMANTICS_VERSION - 1);
});
it("R3 honors an explicit base earlier than HEAD", () => {
  temporaryCorpus((cwd, write, base) => {
    write("example", 3);
    expect(spawnSync("git", ["add", "."], {cwd}).status).toBe(0);
    expect(spawnSync("git", ["commit", "-q", "-m", "hand-edited corpus"], {cwd}).status).toBe(0);
    const candidates = readCorpusBaseCandidates(base, cwd);
    expect(candidates).toHaveLength(1);
    expect(JSON.parse(candidates[0].previousResults).sheets["sheet-1"].cells.A1.value).toEqual({kind: "number", value: 2});
    expect(() => planCorpusRegeneration(candidates)).toThrow(
      `Corpus example: results changed under calculation stamp ${CALCULATION_SEMANTICS_VERSION}: sheets.sheet-1.cells.A1.value.value; bump CALCULATION_SEMANTICS_VERSION. No files written.`);
  });
});

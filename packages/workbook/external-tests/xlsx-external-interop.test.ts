import { execFile } from "node:child_process";
import {
  existsSync,
  mkdtempSync,
  mkdirSync,
  readFileSync,
  rmSync,
  writeFileSync,
} from "node:fs";
import { tmpdir } from "node:os";
import { basename, join } from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
import { promisify } from "node:util";
import { afterAll, beforeAll, describe, expect, it } from "vitest";
import { parseXlsxWorkbook, serializeXlsxWorkbook } from "../src/xlsx-workbook";
import {
  evaluateXlsxCorpusExpectation,
  formatXlsxCorpusFailures,
  getFailingXlsxCorpusCheckKeys,
  loadXlsxCorpusFixture,
  PASSING_XLSX_CORPUS_FIXTURES,
} from "./xlsx-corpus-harness";

const run = promisify(execFile);
const repoRoot = fileURLToPath(new URL("../../../", import.meta.url));
const validatorProject = join(
  repoRoot,
  "tools/openxml-validator/openxml-validator.csproj",
);

interface PreparedExport {
  fixture: (typeof PASSING_XLSX_CORPUS_FIXTURES)[number];
  path: string;
}

let scratchDirectory = "";
let preparedExports: PreparedExport[] = [];

beforeAll(async () => {
  scratchDirectory = mkdtempSync(join(tmpdir(), "msheet-xlsx-interop-"));
  const exportDirectory = join(scratchDirectory, "msheet-exports");
  mkdirSync(exportDirectory);

  preparedExports = await Promise.all(PASSING_XLSX_CORPUS_FIXTURES.map(async (fixture) => {
    const imported = await parseXlsxWorkbook(loadXlsxCorpusFixture(fixture).bytes);
    const exported = await serializeXlsxWorkbook(imported.state);
    const path = join(exportDirectory, `${fixture.id}.xlsx`);
    writeFileSync(path, exported.bytes);
    return { fixture, path };
  }));
}, 30_000);

afterAll(() => {
  if (scratchDirectory) rmSync(scratchDirectory, { recursive: true, force: true });
});

describe("external XLSX consumers", () => {
  it("Microsoft Open XML SDK validates every supported msheet export", async () => {
    const dotnet = process.env.DOTNET_BIN ?? "dotnet";
    try {
      await run(dotnet, [
        "run",
        "--project",
        validatorProject,
        "--",
        ...preparedExports.map((item) => item.path),
      ], {
        cwd: repoRoot,
        maxBuffer: 4 * 1024 * 1024,
      });
    } catch (error) {
      const result = error as Error & { stdout?: string; stderr?: string };
      throw new Error([
        "Open XML SDK rejected an msheet export.",
        result.stdout,
        result.stderr,
      ].filter(Boolean).join("\n"), { cause: error });
    }
  }, 60_000);

  it("LibreOffice opens, resaves, and preserves every supported msheet export", async () => {
    const soffice = process.env.SOFFICE_BIN ?? "soffice";
    const outputDirectory = join(scratchDirectory, "libreoffice-output");
    const profileDirectory = join(scratchDirectory, "libreoffice-profile");
    mkdirSync(outputDirectory);
    mkdirSync(profileDirectory);

    try {
      await run(soffice, [
        "--headless",
        `-env:UserInstallation=${pathToFileURL(profileDirectory).href}`,
        "--convert-to",
        "xlsx",
        "--outdir",
        outputDirectory,
        ...preparedExports.map((item) => item.path),
      ], {
        cwd: repoRoot,
        maxBuffer: 4 * 1024 * 1024,
      });
    } catch (error) {
      const result = error as Error & { stdout?: string; stderr?: string };
      throw new Error([
        "LibreOffice could not reopen the msheet XLSX exports.",
        result.stdout,
        result.stderr,
      ].filter(Boolean).join("\n"), { cause: error });
    }

    for (const item of preparedExports) {
      const outputPath = join(outputDirectory, basename(item.path));
      expect(existsSync(outputPath), `LibreOffice did not produce ${outputPath}`).toBe(true);
      const reparsed = await parseXlsxWorkbook(readFileSync(outputPath));
      const checks = evaluateXlsxCorpusExpectation(reparsed, item.fixture, "roundtrip");
      expect(
        getFailingXlsxCorpusCheckKeys(checks),
        `${item.fixture.id}\n${formatXlsxCorpusFailures(checks)}`,
      ).toEqual([]);
    }
  }, 60_000);
});

import { execFile } from "node:child_process";
import { existsSync, mkdtempSync, mkdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
import { promisify } from "node:util";
import { afterAll, beforeAll, describe, expect, it } from "vitest";
import { SpreadsheetEngine } from "../src/SpreadsheetEngine";
import {
  parseXlsxWorkbookFirstParty,
  serializeXlsxWorkbookFirstParty,
} from "../src/xlsx-first-party";

const run = promisify(execFile);
const repoRoot = fileURLToPath(new URL("../../../", import.meta.url));
const validatorProject = join(
  repoRoot,
  "tools/openxml-validator/openxml-validator.csproj",
);

let scratchDirectory = "";
let workbookPath = "";

beforeAll(async () => {
  scratchDirectory = mkdtempSync(join(tmpdir(), "msheet-first-party-xlsx-"));
  workbookPath = join(scratchDirectory, "first-party-core.xlsx");
  const engine = new SpreadsheetEngine({ persistence: null });
  const sheetId = engine.getState().sheetOrder[0]!;
  engine.renameSheet(sheetId, "Core Data");
  engine.setCellInput(sheetId, 0, 0, "Revenue");
  engine.setCellInput(sheetId, 1, 0, "12.5");
  engine.setCellInput(sheetId, 2, 0, "7.5");
  engine.setCellInput(sheetId, 3, 0, "=SUM(A2:A3)");
  engine.setFreezePanes(sheetId, 1, 1);
  const archiveSheetId = engine.addSheet();
  engine.renameSheet(archiveSheetId, "Archive");
  engine.setSheetVisibility(archiveSheetId, "hidden");
  const serialized = await serializeXlsxWorkbookFirstParty(engine.createPersistedState());
  expect(serialized.warnings).toEqual([]);
  writeFileSync(workbookPath, serialized.bytes);
});

afterAll(() => {
  if (scratchDirectory) rmSync(scratchDirectory, { recursive: true, force: true });
});

describe("first-party XLSX external consumers", () => {
  it("passes Microsoft Open XML SDK validation", async () => {
    await run(process.env.DOTNET_BIN ?? "dotnet", [
      "run",
      "--project",
      validatorProject,
      "--",
      workbookPath,
    ], {
      cwd: repoRoot,
      maxBuffer: 4 * 1024 * 1024,
    });
  }, 60_000);

  it("opens and resaves in LibreOffice without losing the core slice", async () => {
    const outputDirectory = join(scratchDirectory, "libreoffice-output");
    const profileDirectory = join(scratchDirectory, "libreoffice-profile");
    mkdirSync(outputDirectory);
    mkdirSync(profileDirectory);
    await run(process.env.SOFFICE_BIN ?? "soffice", [
      "--headless",
      `-env:UserInstallation=${pathToFileURL(profileDirectory).href}`,
      "--convert-to",
      "xlsx",
      "--outdir",
      outputDirectory,
      workbookPath,
    ], {
      cwd: repoRoot,
      maxBuffer: 4 * 1024 * 1024,
    });

    const outputPath = join(outputDirectory, "first-party-core.xlsx");
    expect(existsSync(outputPath)).toBe(true);
    const parsed = await parseXlsxWorkbookFirstParty(readFileSync(outputPath));
    const sheet = parsed.state.sheets[parsed.state.sheetOrder[0]!]!;
    expect(parsed.state.sheetOrder.map((id) => parsed.state.sheets[id]?.name))
      .toEqual(["Core Data", "Archive"]);
    expect(sheet.cells["3,0"]).toMatchObject({
      input: "=SUM(A2:A3)",
      value: { kind: "number", value: 20 },
    });
    expect(sheet.frozenRows).toBe(1);
    expect(sheet.frozenColumns).toBe(1);
    expect(parsed.state.sheets["sheet-2"]?.visibility).toBe("hidden");
  }, 60_000);
});

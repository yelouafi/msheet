import ExcelJS from "exceljs";
import { createOoxmlPackage, readOoxmlPackageGraph, writeOoxmlArchive } from "@msheet/ooxml";
import { describe, expect, it } from "vitest";
import {
  parseXlsxWorkbookFirstParty,
  serializeXlsxWorkbookFirstParty,
  SpreadsheetEngine,
  XlsxWorkbookFormatError,
  type XlsxCoreWorkbookRecord,
} from "../index";
import { decodeXlsxCoreWorkbook } from "../spreadsheetml-reader";
import { encodeXlsxCoreWorkbook } from "../spreadsheetml-writer";

const SPREADSHEETML_NAMESPACE =
  "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

describe("first-party XLSX core codec", () => {
  it("round-trips neutral workbook records through a valid OPC graph", () => {
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1904",
      calculationMode: "manual",
      fullCalculationOnLoad: false,
      sheets: [{
        name: "Core",
        visibility: "visible",
        showGridlines: false,
        frozenRows: 1,
        frozenColumns: 1,
        cells: [
          { row: 0, col: 0, value: { kind: "string", value: " repeated " } },
          { row: 1, col: 0, value: { kind: "string", value: " repeated " } },
          { row: 2, col: 0, value: { kind: "number", value: 12.5 } },
          { row: 2, col: 1, value: { kind: "boolean", value: true } },
          { row: 2, col: 2, value: { kind: "error", value: "#DIV/0!" } },
          { row: 3, col: 0, value: { kind: "date", value: "2026-08-18T00:00:00.000Z" } },
          {
            row: 4,
            col: 0,
            formula: { kind: "ordinary", expression: "A3*2" },
            value: { kind: "number", value: 25 },
          },
        ],
        merges: [{ start: { row: 5, col: 0 }, end: { row: 5, col: 2 } }],
      }, {
        name: "Archive",
        visibility: "very-hidden",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        cells: [],
        merges: [],
      }],
    };

    const pkg = encodeXlsxCoreWorkbook(source);
    const graph = readOoxmlPackageGraph(pkg);
    const decoded = decodeXlsxCoreWorkbook(pkg);

    expect(graph.relationshipsBySource.get("xl/workbook.xml")?.relationships)
      .toHaveLength(3);
    expect(pkg.parts.has("xl/sharedStrings.xml")).toBe(true);
    expect(decoded.workbook).toEqual(source);
    expect(decoded.warnings).toEqual([]);
  });

  it("round-trips the supported PersistedState slice deterministically", async () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.renameSheet(sheetId, "Core Data");
    engine.setSheetGridlinesVisibility(sheetId, false);
    engine.setFreezePanes(sheetId, 1, 1);
    engine.setCellInput(sheetId, 0, 0, "Revenue");
    engine.setCellInput(sheetId, 1, 0, "12.5");
    engine.setCellInput(sheetId, 2, 0, "7.5");
    engine.setCellInput(sheetId, 3, 0, "=A2+A3");
    engine.setCellInput(sheetId, 4, 0, "TRUE");
    engine.setCellInput(sheetId, 5, 0, "=1/0");
    engine.setCellInput(sheetId, 6, 0, "Revenue");
    engine.mergeRange(sheetId, {
      topLeft: { row: 7, col: 0 },
      bottomRight: { row: 7, col: 2 },
    });
    const hiddenSheetId = engine.addSheet();
    engine.renameSheet(hiddenSheetId, "Archive");
    engine.setSheetVisibility(hiddenSheetId, "hidden");
    const state = engine.createPersistedState();

    const first = await serializeXlsxWorkbookFirstParty(state);
    const second = await serializeXlsxWorkbookFirstParty(state);
    const parsed = await parseXlsxWorkbookFirstParty(first.bytes);
    const restoredId = parsed.state.sheetOrder[0]!;
    const restored = parsed.state.sheets[restoredId]!;

    expect(first.warnings).toEqual([]);
    expect(first.bytes).toEqual(second.bytes);
    expect(parsed.warnings).toEqual([]);
    expect(parsed.state.sheetOrder).toEqual(["sheet-1", "sheet-2"]);
    expect(restored).toMatchObject({
      name: "Core Data",
      visibility: "visible",
      showGridlines: false,
      frozenRows: 1,
      frozenColumns: 1,
    });
    expect(parsed.state.sheets["sheet-2"]).toMatchObject({
      name: "Archive",
      visibility: "hidden",
    });
    expect(restored.cells["0,0"]).toMatchObject({ input: "Revenue", value: "Revenue" });
    expect(restored.cells["1,0"]).toMatchObject({
      input: "12.5",
      value: { kind: "number", value: 12.5 },
    });
    expect(restored.cells["3,0"]).toMatchObject({
      input: "=A2+A3",
      value: { kind: "number", value: 20 },
      source: { kind: "formula" },
    });
    expect(restored.cells["4,0"]).toMatchObject({ input: "TRUE", value: true });
    expect(restored.cells["5,0"]?.value?.toString()).toBe("#DIV/0!");
    expect(restored.merges["7,0"]).toEqual({
      start: { row: 7, col: 0 },
      end: { row: 7, col: 2 },
    });

    const oracle = new ExcelJS.Workbook();
    await oracle.xlsx.load(first.bytes as never);
    expect(oracle.worksheets.map((sheet) => sheet.name)).toEqual(["Core Data", "Archive"]);
    expect(oracle.getWorksheet("Archive")?.state).toBe("hidden");
    expect(oracle.getWorksheet("Core Data")?.getCell("A4").value).toMatchObject({
      formula: "A2+A3",
      result: 20,
    });
  });

  it("imports ExcelJS output with cached formulas and explicit compatibility warnings", async () => {
    const workbook = new ExcelJS.Workbook();
    const data = workbook.addWorksheet("Imported", {
      views: [{ state: "frozen", xSplit: 1, ySplit: 1, showGridLines: false }],
    });
    data.getCell("A1").value = "Name";
    data.getCell("A1").font = { bold: true };
    data.getCell("A2").value = 25;
    data.getCell("B2").value = { formula: "A2*2", result: 50 };
    data.mergeCells("A3:B3");
    const archive = workbook.addWorksheet("Archive");
    archive.state = "hidden";

    const bytes = Uint8Array.from(
      await workbook.xlsx.writeBuffer() as unknown as Uint8Array,
    );
    const parsed = await parseXlsxWorkbookFirstParty(bytes);
    const sheet = parsed.state.sheets[parsed.state.sheetOrder[0]!]!;

    expect(sheet).toMatchObject({
      name: "Imported",
      showGridlines: false,
      frozenRows: 1,
      frozenColumns: 1,
    });
    expect(sheet.cells["1,1"]).toMatchObject({
      input: "=A2*2",
      value: { kind: "number", value: 50 },
    });
    expect(sheet.merges["2,0"]).toEqual({
      start: { row: 2, col: 0 },
      end: { row: 2, col: 1 },
    });
    expect(parsed.state.sheets["sheet-2"]?.visibility).toBe("hidden");
    expect(parsed.warnings.map((warning) => warning.code)).toEqual(expect.arrayContaining([
      "print-settings",
      "unsupported-cell-style",
    ]));
  });

  it("flattens inline rich text and rejects invalid shared-string references", async () => {
    const base = encodeXlsxCoreWorkbook({
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      sheets: [{
        name: "Sheet1",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        cells: [{ row: 0, col: 0, value: { kind: "string", value: "base" } }],
        merges: [],
      }],
    });
    const richWorksheet = new TextEncoder().encode(
      `<?xml version="1.0" encoding="UTF-8"?>`
      + `<worksheet xmlns="${SPREADSHEETML_NAMESPACE}"><sheetData><row r="1">`
      + `<c r="A1" t="inlineStr"><is><r><t>Rich </t></r><r><t>text</t></r></is></c>`
      + `</row></sheetData></worksheet>`,
    );
    const richPackage = createOoxmlPackage([
      ...[...base.parts].filter(([name]) => name !== "xl/worksheets/sheet1.xml"),
      ["xl/worksheets/sheet1.xml", richWorksheet],
    ]);
    const rich = await parseXlsxWorkbookFirstParty(await writeOoxmlArchive(richPackage));
    expect(rich.state.sheets["sheet-1"]?.cells["0,0"]?.value).toBe("Rich text");
    expect(rich.warnings.map((warning) => warning.code)).toContain("rich-text");

    const invalidWorksheet = new TextEncoder().encode(
      `<?xml version="1.0" encoding="UTF-8"?>`
      + `<worksheet xmlns="${SPREADSHEETML_NAMESPACE}"><sheetData><row r="1">`
      + `<c r="A1" t="s"><v>999</v></c></row></sheetData></worksheet>`,
    );
    const invalidPackage = createOoxmlPackage([
      ...[...base.parts].filter(([name]) => name !== "xl/worksheets/sheet1.xml"),
      ["xl/worksheets/sheet1.xml", invalidWorksheet],
    ]);
    await expect(parseXlsxWorkbookFirstParty(await writeOoxmlArchive(invalidPackage)))
      .rejects.toBeInstanceOf(XlsxWorkbookFormatError);
  });
});

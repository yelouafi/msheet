import ExcelJS from "exceljs";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import {
  parseXlsxWorkbook,
  serializeXlsxWorkbook,
  serializeXlsxWorkbookFirstParty,
  SpreadsheetEngine,
  XlsxWorkbookFormatError,
  type PersistedState,
} from "../index";

function restore(state: PersistedState): SpreadsheetEngine {
  return new SpreadsheetEngine({
    persistence: {
      load: () => state,
      save: () => {},
    },
  });
}

describe("XLSX workbook interchange", () => {
  it("round-trips the core grid baseline through real XLSX bytes", async () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 0, 0, "Revenue");
    engine.setCellInput(sheetId, 1, 0, "12.5");
    engine.setCellInput(sheetId, 2, 0, "7.5");
    engine.setCellInput(sheetId, 3, 0, "=SUM(A2:A3)");
    engine.formatCells(sheetId, [{ row: 0, col: 0 }], {
      bold: true,
      bgColor: "#dcfce7",
      textColor: "#166534",
      align: "center",
      verticalAlign: "middle",
      wrapStyle: "wrap",
    });
    engine.formatCells(sheetId, [{ row: 1, col: 0 }, { row: 2, col: 0 }], {
      displayFormat: "$#,##0.00",
    });
    engine.mergeRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 0, col: 1 },
    });
    engine.setColumnWidth(sheetId, 0, 168);
    engine.setRowHeight(sheetId, 0, 36);
    engine.hideRows(sheetId, 4);
    engine.hideColumns(sheetId, 3);
    engine.setFreezePanes(sheetId, 1, 1);

    const exported = await serializeXlsxWorkbook(engine.createPersistedState());
    const parsed = await parseXlsxWorkbook(exported.bytes);
    const restored = restore(parsed.state);
    const restoredId = restored.getState().sheetOrder[0]!;
    const sheet = restored.getSheet(restoredId)!;

    expect(exported.bytes.slice(0, 2)).toEqual(Uint8Array.from([0x50, 0x4b]));
    expect(restored.getCellData(restoredId, 0, 0)).toMatchObject({
      input: "Revenue",
      format: {
        align: "center",
        bgColor: "#dcfce7",
        bold: true,
        textColor: "#166534",
        verticalAlign: "middle",
        wrapStyle: "wrap",
      },
    });
    expect(restored.getCellData(restoredId, 1, 0)).toMatchObject({
      input: "12.5",
      value: { kind: "number", value: 12.5 },
      format: { displayFormat: "$#,##0.00" },
    });
    expect(restored.getCellData(restoredId, 3, 0)).toMatchObject({
      input: "=SUM(A2:A3)",
      value: { kind: "number", value: 20 },
    });
    expect(sheet.merges["0,0"]).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 0, col: 1 },
    });
    expect(sheet.columnWidths[0]).toBeCloseTo(168, 0);
    expect(sheet.rowHeights[0]).toBeCloseTo(36, 0);
    expect(sheet.hiddenRows?.[4]).toBe(true);
    expect(sheet.hiddenColumns?.[3]).toBe(true);
    expect(sheet.frozenRows).toBe(1);
    expect(sheet.frozenColumns).toBe(1);
    expect(parsed.warnings.map((warning) => warning.code)).toContain("dimensions-approximated");
  });

  it("emits SpreadsheetML font children in schema order", async () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 0, 0, "Styled");
    engine.formatCells(sheetId, [{ row: 0, col: 0 }], {
      bold: true,
      italic: true,
      textColor: "#166534",
      underline: true,
    });

    const exported = await serializeXlsxWorkbook(engine.createPersistedState());
    const archive = await JSZip.loadAsync(exported.bytes);
    const stylesXml = await archive.file("xl/styles.xml")!.async("string");
    const fontBodies = [...stylesXml.matchAll(/<font\b[^>]*>([\s\S]*?)<\/font>/g)]
      .map((match) => match[1] ?? "");
    const order = [
      "b",
      "i",
      "strike",
      "condense",
      "extend",
      "outline",
      "shadow",
      "u",
      "vertAlign",
      "sz",
      "color",
      "name",
      "family",
      "charset",
      "scheme",
    ];

    expect(fontBodies.length).toBeGreaterThan(0);
    for (const body of fontBodies) {
      const childNames = [...body.matchAll(/<([A-Za-z][\w.-]*)\b/g)]
        .map((match) => match[1]!);
      const ranks = childNames.map((name) => order.indexOf(name));
      expect(ranks).not.toContain(-1);
      expect(ranks).toEqual([...ranks].sort((left, right) => left - right));
    }
  });

  it("imports Excel-authored values and reports unsupported semantics", async () => {
    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet("Imported");
    worksheet.getCell("A1").value = "Name";
    worksheet.getCell("A1").font = { bold: true };
    worksheet.getCell("A2").value = { text: "OpenAI", hyperlink: "https://openai.com" };
    worksheet.getCell("A2").note = "A durable note";
    worksheet.getCell("B2").value = 25;
    worksheet.getCell("C2").value = { formula: "B2*2", result: 50 };
    worksheet.getCell("B2").dataValidation = {
      type: "whole",
      operator: "greaterThan",
      formulae: [0],
    };
    worksheet.getColumn(2).width = 18;
    worksheet.getRow(2).height = 30;
    worksheet.mergeCells("A3:C3");
    workbook.definedNames.add("Imported!$A$1:$C$3", "ImportArea");

    const parsed = await parseXlsxWorkbook(
      Uint8Array.from(await workbook.xlsx.writeBuffer() as unknown as Uint8Array),
    );
    const restored = restore(parsed.state);
    const sheetId = restored.getState().sheetOrder[0]!;
    const warningCodes = parsed.warnings.map((warning) => warning.code);

    expect(restored.getCellData(sheetId, 0, 0)).toMatchObject({
      input: "Name",
      format: { bold: true },
    });
    expect(restored.getCellData(sheetId, 1, 0)?.input).toBe("OpenAI");
    expect(restored.getCellData(sheetId, 1, 2)).toMatchObject({
      input: "=B2*2",
      value: { kind: "number", value: 50 },
    });
    expect(parsed.state.namedRanges?.IMPORTAREA).toMatchObject({
      name: "ImportArea",
      sheetId,
      start: { row: 0, col: 0 },
      end: { row: 2, col: 2 },
    });
    expect(warningCodes).toEqual(expect.arrayContaining([
      "data-validation",
      "dimensions-approximated",
      "hyperlinks",
      "notes",
    ]));
    expect(warningCodes).not.toContain("named-ranges");
  });

  it("warns when ExcelJS drops durable link, note, and threaded-comment metadata", async () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 0, 0, "Open example");
    const state = engine.createPersistedState();
    state.sheets[sheetId]!.cells["0,0"]!.hyperlink = {
      kind: "external",
      target: "https://example.com",
      display: "Separate metadata",
    };
    state.sheets[sheetId]!.cells["0,0"]!.note = {
      author: "Ada",
      text: "Separate note metadata",
    };
    state.sheets[sheetId]!.cells["0,0"]!.commentThread = {
      persons: [{
        id: "11111111-1111-4111-8111-111111111111",
        displayName: "Ada",
      }],
      comments: [{
        id: "aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa",
        personId: "11111111-1111-4111-8111-111111111111",
        createdAt: "2026-08-19T10:00:00.000Z",
        text: "Separate threaded comment metadata",
      }],
    };

    const exported = await serializeXlsxWorkbook(state);
    const parsed = await parseXlsxWorkbook(exported.bytes);

    expect(exported.warnings).toContainEqual(expect.objectContaining({
      code: "hyperlinks",
      sheetName: "Sheet1",
    }));
    expect(exported.warnings).toContainEqual(expect.objectContaining({
      code: "notes",
      sheetName: "Sheet1",
    }));
    expect(parsed.state.sheets[parsed.state.sheetOrder[0]!]!.cells["0,0"]?.input)
      .toBe("Open example");
    expect(parsed.state.sheets[parsed.state.sheetOrder[0]!]!.cells["0,0"]?.commentThread)
      .toBeUndefined();

    const firstParty = await serializeXlsxWorkbookFirstParty(state);
    const parsedByExcelJs = await parseXlsxWorkbook(firstParty.bytes);
    expect(parsedByExcelJs.warnings).toContainEqual(expect.objectContaining({
      code: "notes",
      message: expect.stringMatching(/Threaded comments are not imported/),
    }));
  });

  it("round-trips supported workbook semantics without compatibility warnings", async () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.renameSheet(sheetId, "Sales Data");
    [
      ["Region", "Sales"],
      ["East", "10"],
      ["West", "20"],
    ].forEach((values, row) => {
      values.forEach((value, col) => engine.setCellInput(sheetId, row, col, value));
    });
    engine.defineNamedRange("Data", {
      sheetId,
      start: { row: 0, col: 0 },
      end: { row: 2, col: 1 },
    });
    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 2, col: 1 },
    }, { name: "SalesTable" });
    expect(table).not.toBeNull();
    expect(engine.setTableTotalRow(table!.id, true)).not.toBeNull();
    expect(engine.setTableColumnTotal(table!.id, 1, "sum")).not.toBeNull();
    expect(engine.applyRangeFilter(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 2, col: 1 },
    }, {})).toBe(true);
    expect(engine.addConditionalFormatRule(sheetId, {
      ranges: [{ start: { row: 1, col: 1 }, end: { row: 2, col: 1 } }],
      condition: { type: "cellValue", operator: "greaterThan", value: 15 },
      format: { bold: true, bgColor: "#dcfce7", textColor: "#166534" },
    })).not.toBeNull();
    expect(engine.addConditionalFormatRule(sheetId, {
      ranges: [{ start: { row: 1, col: 1 }, end: { row: 2, col: 1 } }],
      condition: {
        type: "colorScale",
        minColor: "#ef4444",
        maxColor: "#22c55e",
      },
      format: {},
    })).not.toBeNull();
    engine.setWorksheetPrintSettings(sheetId, {
      orientation: "landscape",
      paperSize: { kind: "preset", id: "legal" },
      margins: { kind: "preset", id: "wide" },
      scaling: { kind: "fit-width" },
      printGridlines: true,
      printHeadings: true,
      printArea: [{ start: { row: 0, col: 0 }, end: { row: 3, col: 1 } }],
      repeatRows: { start: 0, end: 0 },
      repeatColumns: { start: 0, end: 0 },
      headerFooter: {
        header: { left: { kind: "sheet-name" }, right: { kind: "date" } },
        footer: { center: { kind: "page-number" } },
      },
    });

    const exported = await serializeXlsxWorkbook(engine.createPersistedState());
    const parsed = await parseXlsxWorkbook(exported.bytes);
    const restoredSheetId = parsed.state.sheetOrder[0]!;
    const restoredSheet = parsed.state.sheets[restoredSheetId]!;
    const restoredTable = Object.values(parsed.state.tables ?? {})[0];

    expect(exported.warnings).toEqual([]);
    expect(parsed.warnings).toEqual([]);
    expect(parsed.state.namedRanges?.DATA).toMatchObject({
      name: "Data",
      sheetId: restoredSheetId,
      start: { row: 0, col: 0 },
      end: { row: 2, col: 1 },
    });
    expect(restoredTable).toMatchObject({
      name: "SalesTable",
      sheetId: restoredSheetId,
      hasHeaders: true,
      showTotals: true,
      range: { start: { row: 0, col: 0 }, end: { row: 3, col: 1 } },
      columns: [
        { name: "Region", index: 0 },
        { name: "Sales", index: 1, total: { function: "sum" } },
      ],
    });
    expect(restoredSheet.filters).toEqual({
      range: { start: { row: 0, col: 0 }, end: { row: 2, col: 1 } },
      criteria: {},
    });
    expect(restoredSheet.conditionalFormats).toHaveLength(2);
    expect(restoredSheet.conditionalFormats?.map((rule) => rule.condition.type)).toEqual([
      "colorScale",
      "cellValue",
    ]);
    expect(restoredSheet.printSettings).toMatchObject({
      orientation: "landscape",
      paperSize: { kind: "preset", id: "legal" },
      margins: { kind: "preset", id: "wide" },
      scaling: { kind: "fit-width" },
      printGridlines: true,
      printHeadings: true,
      printArea: [{ start: { row: 0, col: 0 }, end: { row: 3, col: 1 } }],
      repeatRows: { start: 0, end: 0 },
      repeatColumns: { start: 0, end: 0 },
      headerFooter: {
        header: { left: { kind: "sheet-name" }, right: { kind: "date" } },
        footer: { center: { kind: "page-number" } },
      },
    });
  });

  it("warns only for unsupported semantic subsets", async () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 0, 0, "Value");
    engine.setCellInput(sheetId, 1, 0, "10");
    engine.applyRangeFilter(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 0 },
    }, { 0: { type: "greaterThan", value: 5 } });
    engine.setWorksheetPrintSettings(sheetId, {
      paperSize: { kind: "custom", widthMm: 120, heightMm: 180 },
      manualColumnBreaks: [1],
    });
    engine.addConditionalFormatRule(sheetId, {
      ranges: [{ start: { row: 1, col: 0 }, end: { row: 1, col: 0 } }],
      condition: { type: "duplicateValues", operator: "duplicate" },
      format: { bgColor: "#fef3c7" },
    });
    engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 3, col: 1 }, width: 320, height: 180 },
      chart: {
        source: {
          kind: "range",
          orientation: "columns",
          sheetId,
          range: { start: { row: 0, col: 0 }, end: { row: 1, col: 0 } },
        },
        type: "column",
      },
      title: "Unsupported XLSX chart",
    });

    const exported = await serializeXlsxWorkbook(engine.createPersistedState());

    expect(exported.warnings.map((warning) => warning.code)).toEqual(expect.arrayContaining([
      "charts",
      "conditional-formats",
      "print-settings",
      "tables-and-filters",
    ]));
  });

  it("round-trips the conditional-format families shared with Excel", async () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    const ranges = [{ start: { row: 0, col: 0 }, end: { row: 4, col: 0 } }];
    const rules = [
      { condition: { type: "formula", formula: "=A1>0" }, format: { bold: true } },
      { condition: { type: "text", operator: "contains", value: "ok" }, format: { textColor: "#166534" } },
      { condition: { type: "blank", operator: "blank" }, format: { bgColor: "#fef3c7" } },
      { condition: { type: "error", operator: "error" }, format: { bgColor: "#fee2e2" } },
      { condition: { type: "rankedValues", direction: "bottom", mode: "percent", value: 20 }, format: { italic: true } },
      { condition: { type: "averageValues", operator: "belowAverage" }, format: { underline: true } },
      { condition: { type: "date", operator: "last7Days" }, format: { bgColor: "#dbeafe" } },
      {
        condition: {
          type: "colorScale",
          minColor: "#ef4444",
          midColor: "#facc15",
          maxColor: "#22c55e",
        },
        format: {},
      },
      {
        condition: {
          type: "dataBar",
          color: "#3b82f6",
        },
        format: {},
      },
    ] as const;
    for (const rule of rules) {
      expect(engine.addConditionalFormatRule(sheetId, { ranges, ...rule })).not.toBeNull();
    }

    const exported = await serializeXlsxWorkbook(engine.createPersistedState());
    const parsed = await parseXlsxWorkbook(exported.bytes);
    const restoredSheetId = parsed.state.sheetOrder[0]!;
    const conditions = parsed.state.sheets[restoredSheetId]!.conditionalFormats
      ?.map((rule) => rule.condition);

    expect(exported.warnings).toEqual([]);
    expect(conditions?.map((condition) => condition.type)).toEqual([
      "dataBar",
      "colorScale",
      "date",
      "averageValues",
      "rankedValues",
      "error",
      "blank",
      "text",
      "formula",
    ]);
    expect(parsed.warnings).toEqual([]);
    expect(conditions?.[0]).toMatchObject({
      type: "dataBar",
      color: "#3b82f6",
    });
    expect(conditions?.[1]).toMatchObject({
      type: "colorScale",
      minColor: "#ef4444",
      midColor: "#facc15",
      maxColor: "#22c55e",
    });
  });

  it("rejects invalid or oversized input with typed errors", async () => {
    await expect(parseXlsxWorkbook(new Uint8Array())).rejects.toMatchObject({
      code: "invalid-file",
    });
    await expect(parseXlsxWorkbook(new TextEncoder().encode("not a zip"))).rejects
      .toBeInstanceOf(XlsxWorkbookFormatError);
    await expect(parseXlsxWorkbook(new Uint8Array(50 * 1024 * 1024 + 1))).rejects
      .toMatchObject({ code: "file-too-large" });

    const workbook = new ExcelJS.Workbook();
    workbook.addWorksheet("Sheet1");
    workbook.definedNames.add("Sheet1!$A$1:$A$2", "HugeRange");
    const archive = await JSZip.loadAsync(
      Uint8Array.from(await workbook.xlsx.writeBuffer() as unknown as Uint8Array),
    );
    const workbookXml = await archive.file("xl/workbook.xml")!.async("string");
    archive.file("xl/workbook.xml", workbookXml.replace("$A$1:$A$2", "$A$1:$A$100001"));
    const expandedName = await archive.generateAsync({ type: "uint8array" });
    await expect(parseXlsxWorkbook(expandedName)).rejects.toMatchObject({
      code: "file-too-large",
    });
  });
});

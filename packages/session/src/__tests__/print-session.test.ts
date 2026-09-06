import { beforeEach, describe, expect, it } from "vitest";
import { SpreadsheetEngine } from "@msheet/workbook";
import { SpreadsheetSession } from "../SpreadsheetSession";

describe("print session", () => {
  let engine: SpreadsheetEngine;
  let session: SpreadsheetSession;
  let sheetId: string;

  beforeEach(() => {
    engine = new SpreadsheetEngine({ persistence: null, rows: 30, cols: 12 });
    session = new SpreadsheetSession(engine);
    sheetId = session.getState().activeSheetId;
    engine.setCellInput(sheetId, 0, 0, "Heading");
    engine.setCellInput(sheetId, 3, 2, "25");
  });

  it("builds semantic read models for selection, active-sheet, and workbook scopes", () => {
    session.selection.setRange({ row: 2, col: 1 }, { row: 4, col: 3 });
    session.printing.setScope("selection");
    expect(session.printing.getReadModel()).toMatchObject({
      scope: "selection",
      sheets: [{
        sheetId,
        regions: [{ topLeft: { row: 2, col: 1 }, bottomRight: { row: 4, col: 3 } }],
        cells: [{ row: 3, col: 2, text: "25", textAlign: "right" }],
      }],
    });
    expect(session.printing.getPageLayoutReadModel()).toMatchObject({
      sheetId,
      regions: [{ topLeft: { row: 0, col: 0 }, bottomRight: { row: 3, col: 2 } }],
    });

    session.printing.setScope("active-sheet");
    expect(session.printing.getReadModel().sheets[0]?.regions).toEqual([{
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 3, col: 2 },
    }]);

    const secondSheetId = session.sheets.addSheet();
    engine.setCellInput(secondSheetId, 1, 1, "Second");
    session.printing.setScope("workbook");
    expect(session.printing.getReadModel().sheets.map((sheet) => sheet.sheetId)).toEqual([
      sheetId,
      secondSheetId,
    ]);
    expect(session.printing.getPageLayoutReadModel()?.sheetId).toBe(secondSheetId);
  });

  it("keeps hyperlink display semantics in print cells without activation metadata", () => {
    engine.setCellHyperlink(sheetId, 0, 0, {
      kind: "external",
      target: "https://example.com",
    });
    const cell = session.printing.getReadModel().sheets[0]?.cells.find(
      (candidate) => candidate.row === 0 && candidate.col === 0,
    );
    expect(cell).toMatchObject({ text: "Heading", hyperlink: true });
    expect(cell).not.toHaveProperty("target");
  });

  it("updates durable settings through one undoable session command", () => {
    expect(session.printing.dispatch({
      kind: "setActiveSheetPrintSettings",
      settings: {
        orientation: "landscape",
        scaling: { kind: "fit-page" },
        printHeadings: true,
      },
    })).toBe(true);
    expect(engine.getWorksheetPrintSettings(sheetId)).toMatchObject({
      orientation: "landscape",
      scaling: { kind: "fit-page" },
      printHeadings: true,
    });
    session.undo();
    expect(engine.getWorksheetPrintSettings(sheetId)).toMatchObject({
      orientation: "portrait",
      scaling: { kind: "actual" },
      printHeadings: false,
    });
  });

  it("sets, applies, clears, and restores a durable print area", () => {
    session.selection.setRange({ row: 1, col: 1 }, { row: 4, col: 3 });
    expect(session.printing.dispatch({ kind: "setPrintAreaFromSelection" })).toBe(true);
    expect(session.printing.getReadModel().activeSheetPrintArea).toMatchObject({
      rangeText: "B2:D5",
      clear: { enabled: true },
    });
    expect(session.printing.getReadModel().sheets[0]?.regions).toEqual([{
      topLeft: { row: 1, col: 1 },
      bottomRight: { row: 4, col: 3 },
    }]);
    expect(session.printing.getReadModel().sheets[0]?.cells).toEqual([
      expect.objectContaining({ row: 3, col: 2, text: "25" }),
    ]);

    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 0 });
    session.printing.setScope("selection");
    expect(session.printing.getReadModel().sheets[0]?.regions).toEqual([{
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 0, col: 0 },
    }]);

    session.printing.setScope("active-sheet");
    expect(session.printing.dispatch({ kind: "clearPrintArea" })).toBe(true);
    expect(session.printing.getReadModel().activeSheetPrintArea.rangeText).toBe("");
    expect(session.printing.getReadModel().sheets[0]?.regions).toEqual([{
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 3, col: 2 },
    }]);
    session.undo();
    expect(engine.getWorksheetPrintSettings(sheetId)?.printArea).toEqual([
      { start: { row: 1, col: 1 }, end: { row: 4, col: 3 } },
    ]);
  });

  it("inserts, moves, removes, clears, and restores manual page breaks", () => {
    session.selection.setRange({ row: 4, col: 3 }, { row: 4, col: 3 });
    expect(session.printing.getPageBreakReadModel()).toMatchObject({
      insertRowAtActiveCell: {
        enabled: true,
        command: { kind: "addManualPageBreak", axis: "row", index: 4 },
      },
      insertColumnAtActiveCell: {
        enabled: true,
        command: { kind: "addManualPageBreak", axis: "column", index: 3 },
      },
      clearAll: { enabled: false },
    });

    expect(session.printing.dispatch({
      kind: "addManualPageBreak",
      axis: "row",
      index: 4,
    })).toBe(true);
    expect(session.printing.dispatch({
      kind: "addManualPageBreak",
      axis: "column",
      index: 3,
    })).toBe(true);
    expect(engine.getWorksheetPrintSettings(sheetId)).toMatchObject({
      manualRowBreaks: [4],
      manualColumnBreaks: [3],
    });
    expect(session.printing.getPageBreakReadModel()).toMatchObject({
      rowBreaks: [{ label: "5", index: 4 }],
      columnBreaks: [{ label: "D", index: 3 }],
      clearAll: { enabled: true },
    });

    expect(session.printing.dispatch({
      kind: "moveManualPageBreak",
      axis: "row",
      fromIndex: 4,
      toIndex: 6,
    })).toBe(true);
    expect(session.printing.dispatch({
      kind: "removeManualPageBreak",
      axis: "column",
      index: 3,
    })).toBe(true);
    expect(session.printing.dispatch({
      kind: "addManualPageBreak",
      axis: "column",
      index: 3,
    })).toBe(true);
    expect(session.printing.dispatch({ kind: "clearManualPageBreaks" })).toBe(true);
    expect(engine.getWorksheetPrintSettings(sheetId)?.manualRowBreaks).toBeUndefined();
    expect(engine.getWorksheetPrintSettings(sheetId)?.manualColumnBreaks).toBeUndefined();
    session.undo();
    expect(engine.getWorksheetPrintSettings(sheetId)).toMatchObject({
      manualRowBreaks: [6],
      manualColumnBreaks: [3],
    });
    expect(session.printing.addManualPageBreak("row", 0)).toBe(false);
    expect(session.printing.addManualPageBreak("column", 12)).toBe(false);
  });

  it("sets, applies, clears, and restores repeating title rows and columns", () => {
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 1 });
    expect(session.printing.dispatch({ kind: "setRepeatTitleRowsFromSelection" })).toBe(true);
    expect(session.printing.dispatch({ kind: "setRepeatTitleColumnsFromSelection" })).toBe(true);
    expect(session.printing.getRepeatTitlesReadModel()).toMatchObject({
      rows: { range: { start: 0, end: 1 }, rangeText: "1:2", clear: { enabled: true } },
      columns: { range: { start: 0, end: 1 }, rangeText: "A:B", clear: { enabled: true } },
      clearAll: { enabled: true },
    });

    engine.setWorksheetPrintSettings(sheetId, {
      printArea: [{ start: { row: 3, col: 2 }, end: { row: 3, col: 2 } }],
    });
    expect(session.printing.getReadModel().sheets[0]?.cells).toEqual([
      expect.objectContaining({ row: 0, col: 0, text: "Heading" }),
      expect.objectContaining({ row: 3, col: 2, text: "25" }),
    ]);

    expect(session.printing.dispatch({ kind: "clearRepeatTitles" })).toBe(true);
    expect(session.printing.getRepeatTitlesReadModel()).toMatchObject({
      rows: { rangeText: "", clear: { enabled: false } },
      columns: { rangeText: "", clear: { enabled: false } },
      clearAll: { enabled: false },
    });
    expect(session.printing.getReadModel().sheets[0]?.cells).toEqual([
      expect.objectContaining({ row: 3, col: 2, text: "25" }),
    ]);
    session.undo();
    expect(engine.getWorksheetPrintSettings(sheetId)).toMatchObject({
      repeatRows: { start: 0, end: 1 },
      repeatColumns: { start: 0, end: 1 },
    });
  });

  it("sets, clears, and restores header and footer fields", () => {
    expect(session.printing.getHeaderFooterReadModel()).toMatchObject({
      header: { left: { clear: { enabled: false } } },
      footer: { center: { clear: { enabled: false } } },
      clearAll: { enabled: false },
    });
    expect(session.printing.dispatch({
      kind: "setHeaderFooterField",
      location: "header",
      alignment: "left",
      field: { kind: "text", text: "Quarterly report" },
    })).toBe(true);
    expect(session.printing.dispatch({
      kind: "setHeaderFooterField",
      location: "footer",
      alignment: "center",
      field: { kind: "page-number" },
    })).toBe(true);
    expect(session.printing.getHeaderFooterReadModel()).toMatchObject({
      header: {
        left: {
          field: { kind: "text", text: "Quarterly report" },
          clear: { enabled: true },
        },
      },
      footer: {
        center: { field: { kind: "page-number" }, clear: { enabled: true } },
      },
      clearAll: { enabled: true },
    });
    expect(engine.getWorksheetPrintSettings(sheetId)?.headerFooter).toEqual({
      header: { left: { kind: "text", text: "Quarterly report" } },
      footer: { center: { kind: "page-number" } },
    });

    expect(session.printing.dispatch({
      kind: "clearHeaderFooterField",
      location: "header",
      alignment: "left",
    })).toBe(true);
    expect(engine.getWorksheetPrintSettings(sheetId)?.headerFooter).toEqual({
      footer: { center: { kind: "page-number" } },
    });
    expect(session.printing.dispatch({ kind: "clearHeaderFooter" })).toBe(true);
    expect(engine.getWorksheetPrintSettings(sheetId)?.headerFooter).toBeUndefined();
    session.undo();
    expect(engine.getWorksheetPrintSettings(sheetId)?.headerFooter).toEqual({
      footer: { center: { kind: "page-number" } },
    });
  });

  it("omits hidden and filtered content from the print read model", () => {
    engine.hideRows(sheetId, 3, 3);
    expect(session.printing.getReadModel().sheets[0]?.cells).toEqual([
      expect.objectContaining({ row: 0, col: 0, text: "Heading" }),
    ]);
  });

  it("exposes merges, border edges, and resolved conditional cell formats", () => {
    session.selection.setRange({ row: 3, col: 2 }, { row: 3, col: 2 });
    expect(session.conditionalFormats.addGreaterThanRule(20, {
      bgColor: "#fef3c7",
      textColor: "#92400e",
      bold: true,
    })).toBe(true);

    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 1 });
    expect(session.toolbar.mergeSelection()).toBe(true);
    session.toolbar.applyBorderPreset("outer");

    const sheet = session.printing.getReadModel().sheets[0]!;
    expect(sheet.merges).toEqual({
      "0,0": {
        start: { row: 0, col: 0 },
        end: { row: 1, col: 1 },
      },
    });
    expect(Object.keys(sheet.borderEdges).length).toBeGreaterThan(0);
    expect(sheet.cells).toContainEqual(expect.objectContaining({
      row: 3,
      col: 2,
      text: "25",
      format: expect.objectContaining({
        bgColor: "#fef3c7",
        textColor: "#92400e",
        bold: true,
      }),
    }));
  });

  it("exposes resolved color-scale fills and data-bar facts for printing", () => {
    engine.setCellInput(sheetId, 4, 2, "-10");
    engine.setCellInput(sheetId, 5, 0, "50");
    session.selection.setRange({ row: 3, col: 2 }, { row: 4, col: 2 });
    expect(session.conditionalFormats.addRule({
      type: "dataBar",
      color: "#2563eb",
      negativeColor: "#dc2626",
      axisColor: "#111827",
      showValue: false,
    }, {})).toBe(true);
    session.selection.setRange({ row: 5, col: 0 }, { row: 5, col: 0 });
    expect(session.conditionalFormats.addRule({
      type: "colorScale",
      minColor: "#fee2e2",
      maxColor: "#dcfce7",
    }, {})).toBe(true);

    const cells = session.printing.getReadModel().sheets[0]!.cells;
    expect(cells).toContainEqual(expect.objectContaining({
      row: 5,
      col: 0,
      format: expect.objectContaining({ bgColor: "#dcfce7" }),
    }));
    expect(cells).toContainEqual(expect.objectContaining({
      row: 3,
      col: 2,
      text: "25",
      format: expect.objectContaining({
        dataBar: {
          color: "#2563eb",
          ratio: 1,
          axisRatio: 2 / 7,
          axisColor: "#111827",
          direction: "positive",
          showValue: false,
        },
      }),
    }));
    expect(cells).toContainEqual(expect.objectContaining({
      row: 4,
      col: 2,
      text: "-10",
      format: expect.objectContaining({
        dataBar: expect.objectContaining({
          color: "#dc2626",
          direction: "negative",
        }),
      }),
    }));
  });

  it("includes durable table definitions in the automatic printable range", () => {
    engine.setCellInput(sheetId, 0, 1, "Amount");
    engine.setCellInput(sheetId, 5, 0, "Tail");
    session.selection.setRange({ row: 0, col: 0 }, { row: 5, col: 1 });
    const table = session.tables.createFromSelection({ name: "PrintTable" });
    expect(table).not.toBeNull();

    const sheet = session.printing.getReadModel().sheets[0]!;
    expect(sheet.regions).toEqual([{
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 5, col: 2 },
    }]);
    expect(sheet.tables).toEqual([
      expect.objectContaining({
        id: table!.id,
        name: "PrintTable",
        range: {
          start: { row: 0, col: 0 },
          end: { row: 5, col: 1 },
        },
      }),
    ]);
  });

  it("materializes generated PivotTable cells and semantic styles for printing", () => {
    const sourceRows = [
      ["Region", "Units", "Sales"],
      ["East", "2", "20"],
      ["West", "3", "30"],
    ];
    sourceRows.forEach((row, rowIndex) => {
      row.forEach((value, colIndex) => {
        engine.setCellInput(sheetId, rowIndex, colIndex, value);
      });
    });
    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 2 });
    const created = session.pivotTables.dispatchCreateCommand({
      kind: "createPivotTableFromSelection",
      destination: { kind: "newSheet" },
      initialFieldPlacement: "automatic",
    });
    if (!created.ok) throw new Error("Expected PivotTable creation to succeed");

    const resultRegion = engine.getPivotTableResultState(created.pivotTable.id)!.region!;
    const sheet = session.printing.getReadModel().sheets[0]!;
    expect(sheet.sheetId).toBe(created.pivotTable.sheetId);
    expect(sheet.regions).toEqual([{
      topLeft: { ...resultRegion.range.start },
      bottomRight: { ...resultRegion.range.end },
    }]);
    expect(sheet.cells).toContainEqual(expect.objectContaining({
      row: 0,
      col: 1,
      text: "Sum of Units",
      pivotTableStyle: expect.objectContaining({
        role: "measureHeader",
        styleId: "lightGreen",
      }),
    }));
    expect(sheet.cells).toContainEqual(expect.objectContaining({
      row: 1,
      col: 0,
      text: "East",
      pivotTableStyle: expect.objectContaining({ role: "rowMember" }),
    }));
  });

  it("includes anchored charts and resolved chart data in automatic print content", () => {
    [
      ["Month", "Sales"],
      ["Jan", "10"],
      ["Feb", "20"],
    ].forEach((row, rowIndex) => row.forEach((value, colIndex) => {
      engine.setCellInput(sheetId, rowIndex, colIndex, value);
    }));
    const chart = engine.createChartSheetObject(sheetId, {
      anchor: {
        cell: { row: 8, col: 5 },
        width: 320,
        height: 200,
      },
      chart: {
        type: "column",
        title: "Monthly Sales",
        source: {
          kind: "range",
          sheetId,
          range: {
            start: { row: 0, col: 0 },
            end: { row: 2, col: 1 },
          },
          orientation: "columns",
        },
      },
    });
    if (!chart) throw new Error("Expected chart creation to succeed");

    const sheet = session.printing.getReadModel().sheets[0]!;
    expect(sheet.regions).toEqual([{
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 8, col: 5 },
    }]);
    expect(sheet.sheetObjects).toContainEqual(expect.objectContaining({
      object: expect.objectContaining({
        id: chart.id,
        name: "Chart 1",
        anchor: expect.objectContaining({ cell: { row: 8, col: 5 } }),
      }),
      chartData: expect.objectContaining({
        categories: [{index: 0, text: "Jan"}, {index: 1, text: "Feb"}],
        series: [expect.objectContaining({ name: "Sales", points: [{index: 0, y: {numericValue: 10}}, {index: 1, y: {numericValue: 20}}] })],
      }),
    }));
  });
});

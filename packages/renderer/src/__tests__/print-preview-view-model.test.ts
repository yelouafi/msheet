import { describe, expect, it } from "vitest";
import type { SpreadsheetPrintReadModel } from "@msheet/session";
import { createSpreadsheetPrintPreviewViewModel } from "../print-preview-view-model";

function createReadModel(
  settings: SpreadsheetPrintReadModel["sheets"][number]["settings"],
): SpreadsheetPrintReadModel {
  return {
    locale: "en-US",
    scope: "active-sheet",
    scopeOptions: [],
    activeSheetPrintArea: {
      ranges: [],
      rangeText: "",
      setFromSelection: {
        enabled: true,
        command: { kind: "setPrintAreaFromSelection" },
      },
      clear: {
        enabled: false,
        command: { kind: "clearPrintArea" },
      },
    },
    activeSheetPageBreaks: {
      rowLimit: 100,
      columnLimit: 26,
      rowBreaks: [],
      columnBreaks: [],
      insertRowAtActiveCell: {
        enabled: false,
        command: { kind: "addManualPageBreak", axis: "row", index: 0 },
      },
      insertColumnAtActiveCell: {
        enabled: false,
        command: { kind: "addManualPageBreak", axis: "column", index: 0 },
      },
      clearAll: {
        enabled: false,
        command: { kind: "clearManualPageBreaks" },
      },
    },
    activeSheetRepeatTitles: {
      rows: {
        rangeText: "",
        setFromSelection: {
          enabled: true,
          command: { kind: "setRepeatTitleRowsFromSelection" },
        },
        clear: { enabled: false, command: { kind: "clearRepeatTitleRows" } },
      },
      columns: {
        rangeText: "",
        setFromSelection: {
          enabled: true,
          command: { kind: "setRepeatTitleColumnsFromSelection" },
        },
        clear: { enabled: false, command: { kind: "clearRepeatTitleColumns" } },
      },
      clearAll: { enabled: false, command: { kind: "clearRepeatTitles" } },
    },
    activeSheetHeaderFooter: {
      header: Object.fromEntries((["left", "center", "right"] as const).map((alignment) => [
        alignment,
        {
          location: "header",
          alignment,
          clear: {
            enabled: false,
            command: { kind: "clearHeaderFooterField", location: "header", alignment },
          },
        },
      ])) as SpreadsheetPrintReadModel["activeSheetHeaderFooter"]["header"],
      footer: Object.fromEntries((["left", "center", "right"] as const).map((alignment) => [
        alignment,
        {
          location: "footer",
          alignment,
          clear: {
            enabled: false,
            command: { kind: "clearHeaderFooterField", location: "footer", alignment },
          },
        },
      ])) as SpreadsheetPrintReadModel["activeSheetHeaderFooter"]["footer"],
      clearAll: { enabled: false, command: { kind: "clearHeaderFooter" } },
    },
    sheets: [{
      sheetId: "sheet-1",
      sheetName: "Sheet1",
      settings,
      regions: [{ topLeft: { row: 0, col: 0 }, bottomRight: { row: 9, col: 3 } }],
      columnWidths: { 0: 240, 1: 240, 2: 240, 3: 240 },
      rowHeights: {},
      hiddenColumns: {},
      hiddenRows: {},
      filteredRows: {},
      cells: [
        { row: 0, col: 0, text: "Revenue", textAlign: "left", format: { bold: true, bgColor: "#d1fae5" } },
        { row: 1, col: 1, text: "100", textAlign: "right" },
      ],
    }],
  };
}

const baseSettings = {
  orientation: "portrait",
  paperSize: { kind: "preset", id: "a4" },
  margins: { kind: "preset", id: "normal" },
  scaling: { kind: "actual" },
  printGridlines: true,
  printHeadings: true,
} as const;

describe("print preview view model", () => {
  it("paginates deterministic page boundaries and cell placement", () => {
    const model = createSpreadsheetPrintPreviewViewModel(createReadModel(baseSettings));
    expect(model.pageCount).toBe(2);
    expect(model.pages[0]).toMatchObject({
      pageNumber: 1,
      pageCount: 2,
      paperWidthMm: 210,
      paperHeightMm: 297,
      printGridlines: true,
      printHeadings: true,
      columns: [
        expect.objectContaining({ index: 0, label: "A" }),
        expect.objectContaining({ index: 1, label: "B" }),
      ],
    });
    expect(model.pages[0]?.cells).toContainEqual(
      expect.objectContaining({ text: "Revenue", backgroundColor: "#d1fae5" }),
    );
    expect(model.pages[1]?.columns.map((column) => column.index)).toEqual([2, 3]);
  });

  it("fits wide content to one landscape page", () => {
    const model = createSpreadsheetPrintPreviewViewModel(createReadModel({
      ...baseSettings,
      orientation: "landscape",
      scaling: { kind: "fit-page" },
    }));
    expect(model.pageCount).toBe(1);
    expect(model.pages[0]?.paperWidthMm).toBe(297);
    expect(model.pages[0]?.paperHeightMm).toBe(210);
    expect(model.pages[0]!.scale).toBeLessThan(1);
  });

  it("honors manual row and column breaks and identifies their page boundaries", () => {
    const model = createSpreadsheetPrintPreviewViewModel(createReadModel({
      ...baseSettings,
      scaling: { kind: "fit-page" },
      manualRowBreaks: [4],
      manualColumnBreaks: [1],
    }));
    expect(model.pageCount).toBe(4);
    expect(model.pages.map((page) => ({
      rows: page.rows.map((row) => row.index),
      columns: page.columns.map((column) => column.index),
      rowBreak: page.manualRowBreakBefore,
      columnBreak: page.manualColumnBreakBefore,
    }))).toEqual([
      { rows: [0, 1, 2, 3], columns: [0], rowBreak: false, columnBreak: false },
      { rows: [0, 1, 2, 3], columns: [1, 2, 3], rowBreak: false, columnBreak: true },
      { rows: [4, 5, 6, 7, 8, 9], columns: [0], rowBreak: true, columnBreak: false },
      { rows: [4, 5, 6, 7, 8, 9], columns: [1, 2, 3], rowBreak: true, columnBreak: true },
    ]);
  });

  it("carries a manual break across a hidden boundary item", () => {
    const readModel = createReadModel({
      ...baseSettings,
      scaling: { kind: "fit-page" },
      manualRowBreaks: [4],
    });
    readModel.sheets[0]!.hiddenRows = { 4: true };
    const model = createSpreadsheetPrintPreviewViewModel(readModel);
    expect(model.pageCount).toBe(2);
    expect(model.pages[1]?.manualRowBreakBefore).toBe(true);
    expect(model.pages[1]?.rows[0]?.index).toBe(5);
  });

  it("repeats title rows and columns on every page without duplicating content", () => {
    const model = createSpreadsheetPrintPreviewViewModel(createReadModel({
      ...baseSettings,
      scaling: { kind: "fit-page" },
      manualRowBreaks: [4],
      manualColumnBreaks: [2],
      repeatRows: { start: 0, end: 1 },
      repeatColumns: { start: 0, end: 0 },
    }));
    expect(model.pageCount).toBe(4);
    expect(model.pages.map((page) => ({
      rows: page.rows.map((row) => row.index),
      columns: page.columns.map((column) => column.index),
      revenueCount: page.cells.filter((cell) => cell.text === "Revenue").length,
    }))).toEqual([
      { rows: [0, 1, 2, 3], columns: [0, 1], revenueCount: 1 },
      { rows: [0, 1, 2, 3], columns: [0, 2, 3], revenueCount: 1 },
      { rows: [0, 1, 4, 5, 6, 7, 8, 9], columns: [0, 1], revenueCount: 1 },
      { rows: [0, 1, 4, 5, 6, 7, 8, 9], columns: [0, 2, 3], revenueCount: 1 },
    ]);
    expect(new Set(model.pages.map((page) => page.key)).size).toBe(4);
  });

  it("preserves a manual break immediately after a repeating title band", () => {
    const model = createSpreadsheetPrintPreviewViewModel(createReadModel({
      ...baseSettings,
      scaling: { kind: "fit-page" },
      manualRowBreaks: [1],
      manualColumnBreaks: [1],
      repeatRows: { start: 0, end: 0 },
      repeatColumns: { start: 0, end: 0 },
    }));
    expect(model.pageCount).toBe(4);
    expect(model.pages.map((page) => ({
      rows: page.rows.map((row) => row.index),
      columns: page.columns.map((column) => column.index),
      rowBreak: page.manualRowBreakBefore,
      columnBreak: page.manualColumnBreakBefore,
    }))).toEqual([
      { rows: [0], columns: [0], rowBreak: false, columnBreak: false },
      { rows: [0], columns: [0, 1, 2, 3], rowBreak: false, columnBreak: true },
      { rows: [0, 1, 2, 3, 4, 5, 6, 7, 8, 9], columns: [0], rowBreak: true, columnBreak: false },
      {
        rows: [0, 1, 2, 3, 4, 5, 6, 7, 8, 9],
        columns: [0, 1, 2, 3],
        rowBreak: true,
        columnBreak: true,
      },
    ]);
  });

  it("resolves header and footer fields for every page", () => {
    const now = new Date("2026-08-03T12:34:00.000Z");
    const model = createSpreadsheetPrintPreviewViewModel(createReadModel({
      ...baseSettings,
      scaling: { kind: "fit-page" },
      manualRowBreaks: [4],
      manualColumnBreaks: [2],
      headerFooter: {
        header: {
          left: { kind: "text", text: "Quarterly report" },
          center: { kind: "workbook-name" },
          right: { kind: "sheet-name" },
        },
        footer: {
          left: { kind: "date" },
          center: { kind: "page-number" },
          right: { kind: "page-count" },
        },
      },
    }), {
      workbookName: "Budget 2026",
      now,
      locale: "en-US",
      timeZone: "UTC",
    });
    expect(model.pageCount).toBe(4);
    const expectedDate = new Intl.DateTimeFormat("en-US", {
      dateStyle: "short",
      timeZone: "UTC",
    }).format(now);
    expect(model.pages.map((page) => Object.fromEntries(
      page.headerFooterItems.map((item) => [`${item.location}:${item.alignment}`, item.text]),
    ))).toEqual([
      {
        "header:left": "Quarterly report",
        "header:center": "Budget 2026",
        "header:right": "Sheet1",
        "footer:left": expectedDate,
        "footer:center": "1",
        "footer:right": "4",
      },
      expect.objectContaining({ "footer:center": "2", "footer:right": "4" }),
      expect.objectContaining({ "footer:center": "3", "footer:right": "4" }),
      expect.objectContaining({ "footer:center": "4", "footer:right": "4" }),
    ]);
  });

  it("resolves time fields and reserves header/footer space with zero custom margins", () => {
    const now = new Date("2026-08-03T12:34:00.000Z");
    const model = createSpreadsheetPrintPreviewViewModel(createReadModel({
      ...baseSettings,
      scaling: { kind: "fit-page" },
      margins: {
        kind: "custom",
        topMm: 0,
        rightMm: 0,
        bottomMm: 0,
        leftMm: 0,
      },
      headerFooter: {
        header: { center: { kind: "time" } },
        footer: { center: { kind: "page-number" } },
      },
    }), { now, locale: "en-US", timeZone: "UTC" });
    const page = model.pages[0]!;
    expect(page.contentTopMm).toBe(14);
    expect(page.contentTopMm + page.contentHeightMm).toBe(283);
    expect(page.headerFooterItems).toContainEqual(expect.objectContaining({
      location: "header",
      text: new Intl.DateTimeFormat("en-US", {
        timeStyle: "short",
        timeZone: "UTC",
      }).format(now),
    }));
  });

  it("keeps extreme custom margins inside the physical page", () => {
    const model = createSpreadsheetPrintPreviewViewModel(createReadModel({
      ...baseSettings,
      paperSize: { kind: "custom", widthMm: 100, heightMm: 120 },
      margins: {
        kind: "custom",
        topMm: 100,
        rightMm: 100,
        bottomMm: 100,
        leftMm: 100,
      },
    }));
    const page = model.pages[0]!;
    expect(page.contentLeftMm + page.contentWidthMm).toBeLessThanOrEqual(page.paperWidthMm);
    expect(page.contentTopMm + page.contentHeightMm).toBeLessThanOrEqual(page.paperHeightMm);
  });
});

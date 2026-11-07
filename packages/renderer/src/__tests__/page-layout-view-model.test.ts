import { describe, expect, it } from "vitest";
import { buildGridLayoutMetrics } from "@msheet/grid-layout";
import { DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT } from "@msheet/core/spreadsheet-defaults";
import type { SpreadsheetPrintSheetReadModel } from "@msheet/session";
import {
  createGridPageLayoutViewModel,
  NORMAL_GRID_PAGE_LAYOUT_VIEW_MODEL,
} from "../page-layout-view-model";

function createSheet(
  overrides: Partial<SpreadsheetPrintSheetReadModel> = {},
): SpreadsheetPrintSheetReadModel {
  return {
    sheetId: "sheet-1",
    sheetName: "Sheet1",
    defaultRowHeight: 24,
    settings: {
      orientation: "portrait",
      paperSize: { kind: "preset", id: "a4" },
      margins: { kind: "preset", id: "normal" },
      scaling: { kind: "actual" },
      printGridlines: false,
      printHeadings: false,
      manualColumnBreaks: [1],
    },
    regions: [{
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 29, col: 3 },
    }],
    columnWidths: { 0: 300, 1: 300, 2: 300, 3: 300 },
    rowHeights: Object.fromEntries(Array.from({ length: 30 }, (_, row) => [row, 40])),
    hiddenColumns: {},
    hiddenRows: {},
    filteredRows: {},
    rowLimit: 100,
    columnLimit: 26,
    borderEdges: {},
    merges: {},
    tables: [],
    sheetObjects: [],
    cells: [], contextCells: [], fillRuns: [],
    ...overrides,
  };
}

function createLayout(sheet: SpreadsheetPrintSheetReadModel) {
  return buildGridLayoutMetrics({
    cols: sheet.columnLimit,
    rows: sheet.rowLimit,
    columnWidths: sheet.columnWidths,
    defaultColumnWidth: DEFAULT_COL_WIDTH,
    defaultRowHeight: DEFAULT_ROW_HEIGHT,
    rowHeights: sheet.rowHeights,
  });
}

describe("grid page-layout view model", () => {
  it("keeps Normal mode free of pagination geometry", () => {
    const sheet = createSheet();
    expect(createGridPageLayoutViewModel({
      layout: createLayout(sheet),
      mode: "normal",
      sheet,
    })).toBe(NORMAL_GRID_PAGE_LAYOUT_VIEW_MODEL);
  });

  it("derives page rectangles, margin boxes, and automatic/manual breaks", () => {
    const sheet = createSheet();
    const model = createGridPageLayoutViewModel({
      layout: createLayout(sheet),
      mode: "page-layout",
      sheet,
    });

    expect(model.mode).toBe("page-layout");
    expect(model.pageCount).toBeGreaterThan(1);
    expect(model.pages.map((page) => page.pageNumber))
      .toEqual(Array.from({ length: model.pageCount }, (_, index) => index + 1));
    expect(model.breaks).toContainEqual({
      axis: "column",
      index: 1,
      kind: "manual",
      position: 300,
      printAreaIndex: 0,
    });
    expect(model.breaks.some((pageBreak) => pageBreak.kind === "automatic")).toBe(true);

    for (const page of model.pages) {
      expect(page.marginRect.left).toBeGreaterThan(page.rect.left);
      expect(page.marginRect.top).toBeGreaterThan(page.rect.top);
      expect(page.marginRect.left + page.marginRect.width)
        .toBeLessThan(page.rect.left + page.rect.width);
      expect(page.marginRect.top + page.marginRect.height)
        .toBeLessThan(page.rect.top + page.rect.height);
    }
  });

  it("keeps page breaks associated with disjoint print areas", () => {
    const sheet = createSheet({
      settings: {
        ...createSheet().settings,
        manualColumnBreaks: [1, 7],
      },
      regions: [{
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 29, col: 3 },
      }, {
        topLeft: { row: 0, col: 6 },
        bottomRight: { row: 29, col: 9 },
      }],
      columnLimit: 12,
      columnWidths: Object.fromEntries(
        Array.from({ length: 10 }, (_, column) => [column, 300]),
      ),
    });
    const model = createGridPageLayoutViewModel({
      layout: createLayout(sheet),
      mode: "page-break-preview",
      sheet,
    });

    expect(model.printAreaRects).toHaveLength(2);
    expect(model.breaks).toEqual(expect.arrayContaining([
      expect.objectContaining({
        axis: "column",
        index: 1,
        kind: "manual",
        printAreaIndex: 0,
      }),
      expect.objectContaining({
        axis: "column",
        index: 7,
        kind: "manual",
        printAreaIndex: 1,
      }),
    ]));
    expect(model.pages.filter((page) => page.printAreaIndex === 0).length)
      .toBeGreaterThan(0);
    expect(model.pages.filter((page) => page.printAreaIndex === 1).length)
      .toBeGreaterThan(0);
  });

  it("uses the print scaling model when fitting the region to one page", () => {
    const base = createSheet();
    const sheet = createSheet({
      settings: {
        ...base.settings,
        manualColumnBreaks: undefined,
        scaling: { kind: "fit-page" },
      },
    });
    const model = createGridPageLayoutViewModel({
      layout: createLayout(sheet),
      mode: "page-break-preview",
      sheet,
    });

    expect(model.pageCount).toBe(1);
    expect(model.breaks).toEqual([]);
    expect(model.pages[0]?.sourceBounds).toEqual(sheet.regions[0]);
  });
});

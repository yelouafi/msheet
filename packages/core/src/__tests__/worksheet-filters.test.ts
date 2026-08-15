import { describe, expect, it } from "vitest";
import { cellKey } from "../cell-address";
import { numberBackend } from "../numeric";
import type { CellData, CellValue, Worksheet, WorksheetFilter } from "../types";
import {
  cloneWorksheetFilter,
  createWorksheetTableFilterRegion,
  createWorksheetRangeFilterRegion,
  criterionForCell,
  evaluateWorksheetFilter,
  evaluateWorksheetFilterRegions,
  getCellColorValue,
  worksheetFilterCriteriaEqual,
} from "../worksheet-filters";

function cell(value: CellValue, input = String(value ?? "")): CellData {
  return { input, value };
}

function worksheet(cells: Worksheet["cells"]): Worksheet {
  return {
    id: "sheet-1",
    name: "Sheet1",
    cells,
    borderEdges: {},
    merges: {},
    columnWidths: {},
    rowHeights: {},
  };
}

describe("worksheet filters", () => {
  it("builds a selected-cell criterion from visible cell values", () => {
    expect(criterionForCell(undefined)).toEqual({ type: "blank" });
    expect(criterionForCell(cell("Open"))).toEqual({ type: "equals", value: "Open" });
    expect(criterionForCell(cell(numberBackend.fromNumber(42)))).toEqual({ type: "equals", value: 42 });
    expect(criterionForCell(cell(true))).toEqual({ type: "equals", value: true });
  });

  it("evaluates value, date, color, and blank criteria into hidden rows", () => {
    const sheet = worksheet({
      [cellKey(1, 0)]: cell("Open"),
      [cellKey(1, 1)]: cell(numberBackend.fromNumber(45292)),
      [cellKey(1, 2)]: { ...cell("green"), format: { bgColor: "#34A853" } },
      [cellKey(2, 0)]: cell("Closed"),
      [cellKey(2, 1)]: cell(numberBackend.fromNumber(45293)),
      [cellKey(2, 2)]: { ...cell("plain"), format: { bgColor: "#ffffff" } },
      [cellKey(3, 0)]: cell(null, ""),
      [cellKey(3, 1)]: cell(numberBackend.fromNumber(45294)),
      [cellKey(3, 2)]: { ...cell("green"), format: { bgColor: "#34a853" } },
    });

    expect(evaluateWorksheetFilter(sheet, {
      range: { start: { row: 0, col: 0 }, end: { row: 3, col: 2 } },
      criteria: {
        0: { type: "oneOf", values: ["Open"], includeBlank: true },
        1: { type: "dateOnOrBefore", value: 45293 },
        2: { type: "color", target: "bgColor", color: "#34A853" },
      },
    })).toEqual({
      2: true,
      3: true,
    });
  });

  it("unions hidden rows from filter regions on the same sheet", () => {
    const sheet = worksheet({
      [cellKey(1, 0)]: cell("Open"),
      [cellKey(1, 1)]: cell("East"),
      [cellKey(2, 0)]: cell("Closed"),
      [cellKey(2, 1)]: cell("West"),
      [cellKey(3, 0)]: cell("Open"),
      [cellKey(3, 1)]: cell("West"),
    });

    const statusRegion = createWorksheetRangeFilterRegion(sheet.id, {
      range: { start: { row: 0, col: 0 }, end: { row: 3, col: 0 } },
      criteria: { 0: { type: "equals", value: "Open" } },
    });
    const regionRegion = createWorksheetRangeFilterRegion(sheet.id, {
      range: { start: { row: 0, col: 1 }, end: { row: 3, col: 1 } },
      criteria: { 1: { type: "equals", value: "West" } },
    });

    expect(statusRegion).not.toBeNull();
    expect(regionRegion).not.toBeNull();
    expect(evaluateWorksheetFilterRegions(sheet, [statusRegion!, regionRegion!])).toEqual({
      1: true,
      2: true,
    });
  });

  it("evaluates table-owned filter regions", () => {
    const sheet = worksheet({
      [cellKey(0, 0)]: cell("Status"),
      [cellKey(1, 0)]: cell("Open"),
      [cellKey(2, 0)]: cell("Closed"),
      [cellKey(3, 0)]: cell("Open"),
    });
    const tableRegion = createWorksheetTableFilterRegion({
      id: "table_1",
      name: "Table1",
      sheetId: sheet.id,
      range: { start: { row: 0, col: 0 }, end: { row: 3, col: 0 } },
      hasHeaders: true,
      columns: [{ id: "column_1", name: "Status", index: 0 }],
      filter: {
        criteria: { 0: { type: "equals", value: "Open" } },
      },
    });

    expect(tableRegion.target).toEqual({
      kind: "table",
      sheetId: sheet.id,
      tableId: "table_1",
    });
    expect(evaluateWorksheetFilterRegions(sheet, [tableRegion])).toEqual({
      2: true,
    });
  });

  it("clones and compares filter criteria without sharing mutable arrays", () => {
    const filter: WorksheetFilter = {
      range: { start: { row: 0, col: 0 }, end: { row: 3, col: 1 } },
      criteria: {
        0: { type: "oneOf", values: ["Open", "Closed"], includeBlank: true },
      },
      sort: { kind: "value", col: 0, order: "asc" },
    };

    const cloned = cloneWorksheetFilter(filter);
    expect(cloned).toEqual(filter);
    expect(cloned).not.toBe(filter);
    expect(cloned?.criteria[0]).not.toBe(filter.criteria[0]);

    expect(worksheetFilterCriteriaEqual(
      { type: "color", target: "bgColor", color: "#34A853" },
      { type: "color", target: "bgColor", color: "#34a853" },
    )).toBe(true);
  });

  it("normalizes cell color values for filter menus and color filters", () => {
    expect(getCellColorValue({ ...cell("x"), format: { textColor: " #EA4335 " } }, "textColor")).toBe("#ea4335");
    expect(getCellColorValue(undefined, "bgColor")).toBe(null);
  });
});

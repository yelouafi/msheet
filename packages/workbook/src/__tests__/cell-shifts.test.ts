import { describe, expect, it, vi } from "vitest";
import { createBorderEdgeKey } from "@msheet/core/borders";
import { getSpreadsheetTableBounds } from "@msheet/core/tables";
import { isNumericValue, numericToApproxNumber } from "@msheet/core/numeric";
import type { CellValue } from "@msheet/core/types";
import {
  createPivotRangeSource,
  SpreadsheetEngine,
  type PersistedState,
  type PersistenceAdapter,
} from "@msheet/workbook";

function createEngine(persistence: PersistenceAdapter | null = null): SpreadsheetEngine {
  return new SpreadsheetEngine({ persistence, rows: 20, cols: 10 });
}

function activeSheetId(engine: SpreadsheetEngine): string {
  return engine.getState().sheetOrder[0]!;
}

function value(engine: SpreadsheetEngine, sheetId: string, row: number, col: number) {
  const cellValue = engine.getCellData(sheetId, row, col)?.value ?? null;
  return isNumericValue(cellValue)
    ? numericToApproxNumber(cellValue)
    : cellValue as CellValue;
}

describe("insert and delete cells", () => {
  it("bounds cell and whole-axis shifts to each worksheet's visible grid", () => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 2, cols: 2 });
    const expandedSheetId = activeSheetId(engine);
    const rowSheetId = engine.addSheet();
    const columnSheetId = engine.addSheet();
    expect(engine.ensureSheetGridSize(expandedSheetId, 5, 5)).toBe(true);
    expect(engine.getState().config).toEqual({ rows: 5, cols: 5 });
    expect(engine.getSheetGridSize(rowSheetId)).toEqual({ rows: 2, cols: 2 });

    engine.setCellInput(rowSheetId, 1, 0, "row edge");
    expect(engine.canInsertCells(rowSheetId, {
      start: { row: 2, col: 0 },
      end: { row: 2, col: 0 },
    }, "down")).toBe(false);
    expect(engine.insertCells(rowSheetId, {
      start: { row: 0, col: 0 },
      end: { row: 0, col: 0 },
    }, "down")).toBe(true);
    expect(engine.getCellData(rowSheetId, 2, 0)).toBeUndefined();
    expect(engine.getSheet(rowSheetId)?.cells["2,0"]).toBeUndefined();
    engine.setCellInput(rowSheetId, 1, 0, "whole-row edge");
    expect(engine.insertRows(rowSheetId, 0)).toBe(true);
    expect(engine.getSheet(rowSheetId)?.cells["2,0"]).toBeUndefined();
    expect(engine.insertRows(rowSheetId, 2)).toBe(false);
    expect(engine.deleteRows(rowSheetId, 2)).toBe(false);

    engine.setCellInput(columnSheetId, 0, 1, "column edge");
    expect(engine.canInsertCells(columnSheetId, {
      start: { row: 0, col: 2 },
      end: { row: 0, col: 2 },
    }, "right")).toBe(false);
    expect(engine.insertCells(columnSheetId, {
      start: { row: 0, col: 0 },
      end: { row: 0, col: 0 },
    }, "right")).toBe(true);
    expect(engine.getCellData(columnSheetId, 0, 2)).toBeUndefined();
    expect(engine.getSheet(columnSheetId)?.cells["0,2"]).toBeUndefined();
    engine.setCellInput(columnSheetId, 0, 1, "whole-column edge");
    expect(engine.insertColumns(columnSheetId, 0)).toBe(true);
    expect(engine.getSheet(columnSheetId)?.cells["0,2"]).toBeUndefined();
    expect(engine.insertColumns(columnSheetId, 2)).toBe(false);
    expect(engine.deleteColumns(columnSheetId, 2)).toBe(false);
  });

  it("inserts blank cells down and rewrites same-sheet and cross-sheet references", () => {
    const engine = createEngine();
    const sheetId = activeSheetId(engine);
    const otherSheetId = engine.addSheet();
    expect(engine.renameSheet(otherSheetId, "Summary")).toBe(true);
    engine.setCellInput(sheetId, 0, 0, "10");
    engine.setCellInput(sheetId, 1, 0, "20");
    engine.setCellInput(sheetId, 0, 1, "fixed");
    engine.setCellInput(sheetId, 0, 3, "=A1+$A$2");
    engine.setCellInput(sheetId, 1, 3, "=SUM(A1:B2)");
    engine.setCellInput(otherSheetId, 0, 0, "=Sheet1!A1");

    expect(engine.canInsertCells(sheetId, {
      start: { row: 0, col: 0 },
      end: { row: 0, col: 0 },
    }, "down")).toBe(true);
    expect(engine.insertCells(sheetId, {
      start: { row: 0, col: 0 },
      end: { row: 0, col: 0 },
    }, "down")).toBe(true);

    expect(engine.getCellData(sheetId, 0, 0)).toBeUndefined();
    expect(value(engine, sheetId, 1, 0)).toBe(10);
    expect(value(engine, sheetId, 2, 0)).toBe(20);
    expect(value(engine, sheetId, 0, 1)).toBe("fixed");
    expect(engine.getCellData(sheetId, 0, 3)?.input).toBe("=A2+$A$3");
    expect(engine.getCellData(sheetId, 1, 3)?.input).toBe("=SUM(A1:B3)");
    expect(engine.getCellData(otherSheetId, 0, 0)?.input).toBe("=Sheet1!A2");
  });

  it("deletes cells left, keeps other rows fixed, and invalidates removed references", () => {
    const engine = createEngine();
    const sheetId = activeSheetId(engine);
    engine.setCellInput(sheetId, 0, 0, "A");
    engine.setCellInput(sheetId, 0, 1, "B");
    engine.setCellInput(sheetId, 0, 2, "C");
    engine.setCellInput(sheetId, 1, 0, "unchanged");
    engine.setCellInput(sheetId, 2, 0, "=B1");
    engine.setCellInput(sheetId, 2, 1, "=C1");

    expect(engine.deleteCells(sheetId, {
      start: { row: 0, col: 1 },
      end: { row: 0, col: 1 },
    }, "left")).toBe(true);

    expect(value(engine, sheetId, 0, 0)).toBe("A");
    expect(value(engine, sheetId, 0, 1)).toBe("C");
    expect(engine.getCellData(sheetId, 0, 2)).toBeUndefined();
    expect(value(engine, sheetId, 1, 0)).toBe("unchanged");
    expect(engine.getCellData(sheetId, 2, 0)?.input).toBe("=#REF!");
    expect(engine.getCellData(sheetId, 2, 1)?.input).toBe("=B1");
  });

  it("inserts right and deletes up without moving cells outside the selected lanes", () => {
    const engine = createEngine();
    const sheetId = activeSheetId(engine);
    engine.setCellInput(sheetId, 0, 1, "B1");
    engine.setCellInput(sheetId, 1, 1, "B2");
    engine.setCellInput(sheetId, 2, 1, "fixed row");
    engine.setCellInput(sheetId, 3, 0, "=B1");

    expect(engine.insertCells(sheetId, {
      start: { row: 0, col: 1 },
      end: { row: 1, col: 1 },
    }, "right")).toBe(true);
    expect(engine.getCellData(sheetId, 0, 1)).toBeUndefined();
    expect(value(engine, sheetId, 0, 2)).toBe("B1");
    expect(value(engine, sheetId, 1, 2)).toBe("B2");
    expect(value(engine, sheetId, 2, 1)).toBe("fixed row");
    expect(engine.getCellData(sheetId, 3, 0)?.input).toBe("=C1");

    engine.setCellInput(sheetId, 5, 0, "remove");
    engine.setCellInput(sheetId, 6, 0, "move up");
    engine.setCellInput(sheetId, 6, 1, "fixed column");
    expect(engine.deleteCells(sheetId, {
      start: { row: 5, col: 0 },
      end: { row: 5, col: 0 },
    }, "up")).toBe(true);
    expect(value(engine, sheetId, 5, 0)).toBe("move up");
    expect(value(engine, sheetId, 6, 1)).toBe("fixed column");
  });

  it("moves a fully contained table right and back left", () => {
    const engine = createEngine();
    const sheetId = activeSheetId(engine);
    engine.setCellInput(sheetId, 2, 2, "Name");
    engine.setCellInput(sheetId, 2, 3, "Value");
    engine.setCellInput(sheetId, 3, 2, "Tea");
    engine.setCellInput(sheetId, 3, 3, "2");
    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 2, col: 2 },
      bottomRight: { row: 4, col: 3 },
    });
    expect(table).not.toBeNull();
    const lane = {
      start: { row: 2, col: 0 },
      end: { row: 4, col: 0 },
    };

    expect(engine.insertCells(sheetId, lane, "right")).toBe(true);
    expect(getSpreadsheetTableBounds(engine.getTable(table!.id)!)).toEqual({
      topLeft: { row: 2, col: 3 },
      bottomRight: { row: 4, col: 4 },
    });
    expect(engine.deleteCells(sheetId, lane, "left")).toBe(true);
    expect(getSpreadsheetTableBounds(engine.getTable(table!.id)!)).toEqual({
      topLeft: { row: 2, col: 2 },
      bottomRight: { row: 4, col: 3 },
    });
  });

  it("moves formatting, borders, validation, conditional formats, merges, tables, and names", () => {
    let persisted: PersistedState | null = null;
    const persistence: PersistenceAdapter = {
      load: () => persisted,
      save: vi.fn((state) => {
        persisted = JSON.parse(JSON.stringify(state)) as PersistedState;
      }),
    };
    const engine = createEngine(persistence);
    const sheetId = activeSheetId(engine);
    engine.setCellInput(sheetId, 1, 0, "Styled");
    engine.formatCells(sheetId, [{ row: 1, col: 0 }], { bold: true, bgColor: "#fee2e2" });
    engine.patchBorderEdges(sheetId, [{
      key: createBorderEdgeKey("horizontal", 2, 0),
      owner: "start",
      style: { color: "#dc2626", width: 2, lineStyle: "solid" },
    }]);
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 1, col: 0 }, end: { row: 1, col: 1 } }],
      values: ["Styled", "Other"],
    });
    engine.addConditionalFormatRule(sheetId, {
      ranges: [{ start: { row: 1, col: 0 }, end: { row: 1, col: 1 } }],
      condition: { type: "text", operator: "contains", value: "Style" },
      format: { textColor: "#dc2626" },
    });
    expect(engine.defineNamedRange("Shifted", {
      sheetId,
      start: { row: 1, col: 0 },
      end: { row: 1, col: 1 },
    })).toBe(true);

    engine.setCellInput(sheetId, 3, 0, "Name");
    engine.setCellInput(sheetId, 3, 1, "Value");
    engine.setCellInput(sheetId, 4, 0, "Tea");
    engine.setCellInput(sheetId, 4, 1, "2");
    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 3, col: 0 },
      bottomRight: { row: 5, col: 1 },
    });
    expect(table).not.toBeNull();
    expect(engine.mergeRange(sheetId, {
      topLeft: { row: 7, col: 0 },
      bottomRight: { row: 7, col: 1 },
    })).toMatchObject({ ok: true, changed: true });

    expect(engine.insertCells(sheetId, {
      start: { row: 0, col: 0 },
      end: { row: 0, col: 1 },
    }, "down")).toBe(true);

    expect(engine.getCellData(sheetId, 2, 0)?.format).toEqual({
      bold: true,
      bgColor: "#fee2e2",
    });
    expect(engine.getState().sheets[sheetId]!.borderEdges[
      createBorderEdgeKey("horizontal", 3, 0)
    ]).toBeDefined();
    expect(engine.getDataValidationRule(sheetId, { row: 2, col: 0 })).toBeDefined();
    expect(engine.getState().sheets[sheetId]!.conditionalFormats?.[0]?.ranges).toEqual([{
      start: { row: 2, col: 0 },
      end: { row: 2, col: 1 },
    }]);
    expect(engine.getState().namedRanges.SHIFTED).toMatchObject({
      start: { row: 2, col: 0 },
      end: { row: 2, col: 1 },
    });
    expect(getSpreadsheetTableBounds(engine.getTable(table!.id)!)).toEqual({
      topLeft: { row: 4, col: 0 },
      bottomRight: { row: 6, col: 1 },
    });
    expect(engine.getMergeInfo(sheetId, { row: 8, col: 0 })?.region).toEqual({
      start: { row: 8, col: 0 },
      end: { row: 8, col: 1 },
    });

    const restored = createEngine(persistence);
    const restoredSheetId = activeSheetId(restored);
    expect(restored.getCellData(restoredSheetId, 2, 0)?.format?.bold).toBe(true);
    expect(restored.getState().namedRanges.SHIFTED?.start).toEqual({ row: 2, col: 0 });
    expect(getSpreadsheetTableBounds(restored.getTable(table!.id)!)).toEqual({
      topLeft: { row: 4, col: 0 },
      bottomRight: { row: 6, col: 1 },
    });
  });

  it("rewrites chart, filter, and formula-bearing rule references", () => {
    const engine = createEngine();
    const sheetId = activeSheetId(engine);
    const chartSheetId = engine.addSheet();
    engine.setCellInput(sheetId, 0, 0, "Status");
    engine.setCellInput(sheetId, 1, 0, "Keep");
    engine.setCellInput(sheetId, 2, 0, "Drop");
    engine.setCellInput(sheetId, 0, 1, "Amount");
    engine.setCellInput(sheetId, 1, 1, "10");
    engine.setCellInput(sheetId, 2, 1, "20");
    expect(engine.applyRangeFilter(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 2, col: 1 },
    }, { 0: { type: "equals", value: "Keep" } })).toBe(true);

    const chart = engine.createChartSheetObject(chartSheetId, {
      anchor: { cell: { row: 0, col: 0 } },
      chart: {
        source: {
          kind: "range",
          orientation: "columns",
          sheetId,
          range: { start: { row: 0, col: 0 }, end: { row: 2, col: 1 } },
        },
      },
    });
    expect(chart).not.toBeNull();
    expect(engine.addConditionalFormatRule(sheetId, {
      ranges: [{ start: { row: 0, col: 3 }, end: { row: 0, col: 3 } }],
      condition: {
        type: "cellValue",
        operator: "greaterThan",
        value: { kind: "formula", formula: "=A2" },
      },
      format: { bold: true },
    })).toBeTruthy();
    expect(engine.addNumericDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 4 }, end: { row: 0, col: 4 } }],
      mode: "wholeNumber",
      operator: "greaterThan",
      operand: "=A2",
      allowBlank: true,
    })).toBeTruthy();

    expect(engine.insertCells(sheetId, {
      start: { row: 0, col: 0 },
      end: { row: 0, col: 1 },
    }, "down")).toBe(true);

    expect(engine.getSheet(sheetId)?.filters?.range).toEqual({
      start: { row: 1, col: 0 },
      end: { row: 3, col: 1 },
    });
    expect(engine.getSheetObject(chart!.id)?.chart?.source).toMatchObject({
      range: { start: { row: 1, col: 0 }, end: { row: 3, col: 1 } },
    });
    expect(engine.getSheet(sheetId)?.conditionalFormats?.[0]?.condition).toEqual({
      type: "cellValue",
      operator: "greaterThan",
      value: { kind: "formula", formula: "=A3" },
    });
    expect(engine.getSheet(sheetId)?.dataValidationRules?.[0]?.condition).toMatchObject({
      kind: "number",
      operand: { kind: "formula", formula: "=A3" },
    });
  });

  it("transforms PivotTable sources and generated regions without allowing partial tears", () => {
    const engine = createEngine();
    const sourceSheetId = activeSheetId(engine);
    const reportSheetId = engine.addSheet();
    [
      ["Region", "Sales"],
      ["East", "10"],
      ["West", "20"],
    ].forEach((inputs, row) => {
      inputs.forEach((input, col) => engine.setCellInput(sourceSheetId, row, col, input));
    });
    const sourceId = "cell-shift-pivot-source";
    expect(engine.addPivotSource(createPivotRangeSource({
      id: sourceId,
      range: { start: { row: 0, col: 0 }, end: { row: 2, col: 1 } },
      sheetId: sourceSheetId,
    }))).not.toBeNull();
    const created = engine.createPivotTable({
      anchor: { row: 2, col: 0 },
      definition: {
        columnFieldIds: [],
        filters: [],
        measures: [{
          caption: "Sum of Sales",
          id: "sales-sum",
          sourceFieldId: `${sourceId}:field:2`,
          summarizeBy: "sum",
        }],
        rowFieldIds: [`${sourceId}:field:1`],
      },
      sheetId: reportSheetId,
      sourceId,
    });
    expect(created.ok).toBe(true);
    if (!created.ok) return;
    const pivotRegion = engine.getPivotTableResultState(created.pivotTable.id)?.region?.range;
    expect(pivotRegion).toBeDefined();
    expect(pivotRegion!.end.row).toBeGreaterThan(pivotRegion!.start.row);
    expect(pivotRegion!.end.col).toBeGreaterThan(pivotRegion!.start.col);
    const protectedRow = pivotRegion!.start.row + 1;
    const protectedCol = pivotRegion!.start.col + 1;
    expect(engine.canInsertRows(reportSheetId, protectedRow)).toBe(false);
    expect(engine.canDeleteRows(reportSheetId, protectedRow)).toBe(false);
    expect(engine.canInsertColumns(reportSheetId, protectedCol)).toBe(false);
    expect(engine.canDeleteColumns(reportSheetId, protectedCol)).toBe(false);
    expect(engine.insertRows(reportSheetId, protectedRow)).toBe(false);
    expect(engine.deleteRows(reportSheetId, protectedRow)).toBe(false);
    expect(engine.insertColumns(reportSheetId, protectedCol)).toBe(false);
    expect(engine.deleteColumns(reportSheetId, protectedCol)).toBe(false);

    expect(engine.canInsertCells(sourceSheetId, {
      start: { row: 0, col: 0 },
      end: { row: 0, col: 0 },
    }, "down")).toBe(false);
    expect(engine.insertCells(sourceSheetId, {
      start: { row: 0, col: 0 },
      end: { row: 0, col: 1 },
    }, "down")).toBe(true);
    expect(engine.getPivotSource(sourceId)).toMatchObject({
      range: { start: { row: 1, col: 0 }, end: { row: 3, col: 1 } },
    });

    expect(engine.insertCells(reportSheetId, {
      start: { row: 0, col: 0 },
      end: { row: 0, col: 9 },
    }, "down")).toBe(true);
    expect(engine.getPivotTable(created.pivotTable.id)?.anchor).toEqual({
      row: 3,
      col: 0,
    });
  });

  it("rejects shifts that would tear a merge or table across the lane", () => {
    const engine = createEngine();
    const sheetId = activeSheetId(engine);
    engine.setCellInput(sheetId, 0, 0, "Name");
    engine.setCellInput(sheetId, 0, 1, "Value");
    expect(engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 2, col: 1 },
    })).not.toBeNull();

    const range = {
      start: { row: 0, col: 0 },
      end: { row: 0, col: 0 },
    };
    expect(engine.canInsertCells(sheetId, range, "down")).toBe(false);
    expect(engine.insertCells(sheetId, range, "down")).toBe(false);
    expect(value(engine, sheetId, 0, 0)).toBe("Name");
  });
});

import { describe, expect, it, vi } from "vitest";
import { createBorderEdgeKey } from "@msheet/core/borders";
import { getSpreadsheetTableBounds } from "@msheet/core/tables";
import { isNumericValue, numericToApproxNumber } from "@msheet/core/numeric";
import type { CellValue } from "@msheet/core/types";
import {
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

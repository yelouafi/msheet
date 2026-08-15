import { describe, expect, it, vi } from "vitest";
import { SpreadsheetEngine, type PersistedState } from "@msheet/workbook";

function setup(rows = 20, cols = 10) {
  const engine = new SpreadsheetEngine({ persistence: null, rows, cols });
  const sheetId = engine.getState().sheetOrder[0]!;
  return { engine, sheetId };
}

describe("SpreadsheetEngine Trim Whitespace", () => {
  it("normalizes ordinary spaces in literal text without reparsing value kinds", () => {
    const { engine, sheetId } = setup();
    engine.setCellInput(sheetId, 0, 0, "  Tea   house  ");
    engine.setCellInput(sheetId, 0, 1, '=\"  formula   text  \"');
    engine.setCellInput(sheetId, 0, 2, "42");
    engine.setCellInput(sheetId, 0, 5, "outside");
    engine.setCellInput(sheetId, 1, 0, "   ");
    engine.formatCells(sheetId, [{ row: 1, col: 0 }], { bold: true });
    expect(engine.writeCells([
      {
        kind: "literal-value",
        sheetId,
        row: 1,
        col: 1,
        input: "  001  ",
        value: "  001  ",
        source: { kind: "text" },
      },
      {
        kind: "literal-value",
        sheetId,
        row: 1,
        col: 2,
        input: "  =A1  ",
        value: "  =A1  ",
        source: { kind: "text" },
      },
      {
        kind: "literal-value",
        sheetId,
        row: 2,
        col: 0,
        input: "\tA\t\tB\u00a0\u00a0C\nD",
        value: "\tA\t\tB\u00a0\u00a0C\nD",
        source: { kind: "text" },
      },
    ]).ok).toBe(true);

    const result = engine.trimWhitespaceInRanges(sheetId, [{
      start: { row: 0, col: 0 },
      end: { row: 2, col: 2 },
    }]);

    expect(result).toMatchObject({
      changedCellCount: 4,
      ok: true,
      scannedCellCount: 9,
    });
    expect(engine.getCellData(sheetId, 0, 0)).toMatchObject({
      input: "Tea house",
      source: { kind: "text" },
      value: "Tea house",
    });
    expect(engine.getCellData(sheetId, 0, 1)).toMatchObject({
      input: '=\"  formula   text  \"',
      source: { kind: "formula" },
      value: "  formula   text  ",
    });
    expect(engine.getCellData(sheetId, 0, 2)).toMatchObject({
      source: { kind: "number" },
    });
    expect(engine.getCellData(sheetId, 1, 0)).toMatchObject({
      format: { bold: true },
      input: "",
      value: null,
    });
    expect(engine.getCellData(sheetId, 1, 1)).toMatchObject({
      input: "001",
      source: { kind: "text" },
      value: "001",
    });
    expect(engine.getCellData(sheetId, 1, 2)).toMatchObject({
      input: "'=A1",
      source: { kind: "text" },
      value: "=A1",
    });
    expect(engine.getCellData(sheetId, 2, 0)?.value).toBe("\tA\t\tB\u00a0\u00a0C\nD");
    expect(engine.getCellData(sheetId, 0, 5)?.input).toBe("outside");
  });

  it("coalesces overlapping ranges, updates table headers, and recalculates dependents", () => {
    const { engine, sheetId } = setup();
    engine.setCellInput(sheetId, 0, 0, "  Product  ");
    engine.setCellInput(sheetId, 0, 1, " Qty ");
    engine.setCellInput(sheetId, 1, 0, "  Tea   leaves ");
    engine.setCellInput(sheetId, 1, 1, "2");
    engine.setCellInput(sheetId, 2, 0, '=A2&\"!\"');
    const table = engine.createTable({
      hasHeaders: true,
      name: "Sales",
      sheetId,
      start: { row: 0, col: 0 },
      end: { row: 1, col: 1 },
    });
    expect(table).not.toBeNull();

    const result = engine.trimWhitespaceInRanges(sheetId, [
      { start: { row: 0, col: 0 }, end: { row: 1, col: 1 } },
      { start: { row: 1, col: 0 }, end: { row: 2, col: 0 } },
    ]);

    expect(result).toMatchObject({ changedCellCount: 3, ok: true, scannedCellCount: 5 });
    expect(engine.getTable(table!.id)?.columns.map((column) => column.name))
      .toEqual(["Product", "Qty"]);
    expect(engine.getCellData(sheetId, 1, 0)?.value).toBe("Tea leaves");
    expect(engine.getCellData(sheetId, 2, 0)).toMatchObject({
      input: '=A2&\"!\"',
      value: "Tea leaves!",
    });
  });

  it("rejects a validation failure atomically", () => {
    const { engine, sheetId } = setup();
    engine.setCellInput(sheetId, 0, 0, " x ");
    engine.setCellInput(sheetId, 0, 1, " y ");
    engine.addNumericDataValidationRule(sheetId, {
      allowBlank: false,
      invalidBehavior: "reject",
      mode: "textLength",
      operand: 3,
      operator: "equal",
      ranges: [{ start: { row: 0, col: 1 }, end: { row: 0, col: 1 } }],
    });

    const result = engine.trimWhitespaceInRanges(sheetId, [{
      start: { row: 0, col: 0 },
      end: { row: 0, col: 1 },
    }]);

    expect(result).toMatchObject({ changedCellCount: 0, ok: false, scannedCellCount: 2 });
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe(" x ");
    expect(engine.getCellData(sheetId, 0, 1)?.input).toBe(" y ");
  });

  it("rejects invalid and greater-than-100,000-cell ranges before scanning", () => {
    const { engine, sheetId } = setup(1_001, 101);
    expect(engine.canTrimWhitespaceInRanges(sheetId, [{
      start: { row: 0, col: 0 },
      end: { row: 1_000, col: 100 },
    }])).toBe(false);
    expect(engine.trimWhitespaceInRanges(sheetId, [{
      start: { row: 0, col: 0 },
      end: { row: 1_000, col: 100 },
    }])).toBeNull();
    expect(engine.canTrimWhitespaceInRanges(sheetId, [{
      start: { row: -1, col: 0 },
      end: { row: 0, col: 0 },
    }])).toBe(false);
  });

  it("persists normalized literal text through the ordinary workbook adapter", () => {
    let persisted: PersistedState | null = null;
    const save = vi.fn((state: PersistedState) => {
      persisted = structuredClone(state);
    });
    const engine = new SpreadsheetEngine({
      persistence: { load: () => null, save },
      rows: 20,
      cols: 10,
    });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 0, 0, "  persisted   text  ");
    save.mockClear();

    expect(engine.trimWhitespaceInRanges(sheetId, [{
      start: { row: 0, col: 0 },
      end: { row: 0, col: 0 },
    }])).toMatchObject({ changedCellCount: 1, ok: true });
    expect(save).toHaveBeenCalledTimes(1);

    const reopened = new SpreadsheetEngine({
      persistence: { load: () => persisted, save: vi.fn() },
      rows: 20,
      cols: 10,
    });
    expect(reopened.getCellData(reopened.getState().sheetOrder[0]!, 0, 0)).toMatchObject({
      input: "persisted text",
      source: { kind: "text" },
      value: "persisted text",
    });
  });
});

import { describe, expect, it, vi } from "vitest";
import {
  createPivotRangeSource,
  SpreadsheetEngine,
  type PersistedState,
} from "@msheet/workbook";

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

  it("accepts and scans exactly 100,000 selected cells", () => {
    const { engine, sheetId } = setup(1_000, 100);
    engine.setCellInput(sheetId, 999, 99, "  boundary   value  ");
    const range = {
      start: { row: 0, col: 0 },
      end: { row: 999, col: 99 },
    };

    expect(engine.canTrimWhitespaceInRanges(sheetId, [range])).toBe(true);
    expect(engine.trimWhitespaceInRanges(sheetId, [range])).toMatchObject({
      changedCellCount: 1,
      ok: true,
      scannedCellCount: 100_000,
    });
    expect(engine.getCellData(sheetId, 999, 99)?.input).toBe("boundary value");
  });

  it("rejects a generated PivotTable region before mutating any selected cell", () => {
    const { engine, sheetId } = setup();
    engine.setCellInput(sheetId, 0, 0, "Region");
    engine.setCellInput(sheetId, 0, 1, "Sales");
    engine.setCellInput(sheetId, 1, 0, "  North  ");
    engine.setCellInput(sheetId, 1, 1, "10");
    engine.setCellInput(sheetId, 2, 0, "South");
    engine.setCellInput(sheetId, 2, 1, "20");
    const sourceId = "trim-source";
    expect(engine.addPivotSource(createPivotRangeSource({
      id: sourceId,
      sheetId,
      range: {
        start: { row: 0, col: 0 },
        end: { row: 2, col: 1 },
      },
    }))?.id).toBe(sourceId);
    const created = engine.createPivotTable({
      name: "Trim protection",
      sourceId,
      sheetId,
      anchor: { row: 5, col: 0 },
      definition: {
        rowFieldIds: [`${sourceId}:field:1`],
        columnFieldIds: [],
        filters: [],
        measures: [{
          id: "sales-sum",
          sourceFieldId: `${sourceId}:field:2`,
          caption: "Sum of Sales",
          summarizeBy: "sum",
        }],
      },
    });
    if (!created.ok) throw new Error("Expected PivotTable creation to succeed");
    const generatedRegion = created.resultState.region;
    if (!generatedRegion) throw new Error("Expected a generated PivotTable region");
    const sourceCell = {
      start: { row: 1, col: 0 },
      end: { row: 1, col: 0 },
    };

    expect(engine.canTrimWhitespaceInRanges(sheetId, [
      sourceCell,
      generatedRegion.range,
    ])).toBe(false);
    expect(engine.trimWhitespaceInRanges(sheetId, [
      sourceCell,
      generatedRegion.range,
    ])).toBeNull();
    expect(engine.getCellData(sheetId, 1, 0)?.input).toBe("  North  ");
  });

  it("automatically refreshes on-source-change PivotTables after trimming their source", async () => {
    const { engine, sheetId } = setup();
    engine.setCellInput(sheetId, 0, 0, "Region");
    engine.setCellInput(sheetId, 0, 1, "Sales");
    engine.setCellInput(sheetId, 1, 0, "  North  ");
    engine.setCellInput(sheetId, 1, 1, "10");
    engine.setCellInput(sheetId, 2, 0, "South");
    engine.setCellInput(sheetId, 2, 1, "20");
    const sourceId = "trim-refresh-source";
    expect(engine.addPivotSource(createPivotRangeSource({
      id: sourceId,
      sheetId,
      range: {
        start: { row: 0, col: 0 },
        end: { row: 2, col: 1 },
      },
    }))?.id).toBe(sourceId);
    const created = engine.createPivotTable({
      name: "Trim refresh",
      sourceId,
      sheetId,
      anchor: { row: 5, col: 0 },
      definition: {
        rowFieldIds: [`${sourceId}:field:1`],
        columnFieldIds: [],
        filters: [],
        measures: [{
          id: "sales-sum",
          sourceFieldId: `${sourceId}:field:2`,
          caption: "Sum of Sales",
          summarizeBy: "sum",
        }],
      },
    });
    if (!created.ok) throw new Error("Expected PivotTable creation to succeed");
    expect(engine.setPivotSourceRefreshPolicy(sourceId, "onSourceChange"))
      .toMatchObject({ refreshPolicy: "onSourceChange", revision: 1 });

    expect(engine.trimWhitespaceInRanges(sheetId, [{
      start: { row: 1, col: 0 },
      end: { row: 1, col: 0 },
    }])).toMatchObject({ changedCellCount: 1, ok: true });

    await vi.waitFor(() => {
      expect(engine.getPivotSource(sourceId)?.revision).toBe(2);
    });
    expect(engine.getPivotTable(created.pivotTable.id)?.resultRevision).toBe(2);
    expect(engine.getPivotTableResultState(created.pivotTable.id)?.layout?.cells
      .some((cell) => cell.value === "North")).toBe(true);
    expect(engine.getPivotTableResultState(created.pivotTable.id)?.layout?.cells
      .some((cell) => cell.value === "  North  ")).toBe(false);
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

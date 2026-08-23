import {
  isNumericValue,
  numericToApproxNumber,
} from "@msheet/core/numeric";
import type { CellValue } from "@msheet/core/types";
import { describe, expect, it } from "vitest";
import {
  createPivotRangeSource,
  SpreadsheetEngine,
  type PersistedState,
  type PivotDefinition,
} from "../../index";

const sourceId = "sales-source";
const regionFieldId = `${sourceId}:field:1`;
const salesFieldId = `${sourceId}:field:2`;

function numericValue(value: CellValue | undefined): number | null {
  return value && isNumericValue(value)
    ? numericToApproxNumber(value)
    : null;
}

function definition(grandTotalMode: "off" | "rowsAndColumns" = "rowsAndColumns"):
  PivotDefinition {
  return {
    rowFieldIds: [regionFieldId],
    columnFieldIds: [],
    filters: [],
    grandTotalMode,
    measures: [{
      id: "sales-sum",
      sourceFieldId: salesFieldId,
      caption: "Sum of Sales",
      summarizeBy: "sum",
    }],
  };
}

function createEngine(
  persistence: {
    load(): PersistedState | null;
    save(state: PersistedState): void;
  } | null = null,
): SpreadsheetEngine {
  return new SpreadsheetEngine({ persistence, rows: 30, cols: 10 });
}

function seedPivot(engine: SpreadsheetEngine) {
  const sourceSheetId = engine.getState().sheetOrder[0]!;
  const reportSheetId = engine.addSheet();
  [
    ["Region", "Sales"],
    ["North", "10"],
    ["South", "20"],
  ].forEach((row, rowIndex) => {
    row.forEach((input, colIndex) => {
      engine.setCellInput(sourceSheetId, rowIndex, colIndex, input);
    });
  });
  engine.addPivotSource(createPivotRangeSource({
    id: sourceId,
    sheetId: sourceSheetId,
    range: {
      start: { row: 0, col: 0 },
      end: { row: 2, col: 1 },
    },
  }));
  const created = engine.createPivotTable({
    sourceId,
    sheetId: reportSheetId,
    anchor: { row: 2, col: 1 },
    definition: definition(),
  });
  if (!created.ok) throw new Error("Expected PivotTable creation to succeed");
  return { created, reportSheetId, sourceSheetId };
}

describe("PivotTable result consumers", () => {
  it("keeps Pivot-backed names materialized across reshape, move, and restore", () => {
    const engine = createEngine();
    const { created, reportSheetId, sourceSheetId } = seedPivot(engine);
    const pivotTableId = created.pivotTable.id;

    expect(engine.defineNamedRange("PivotReport", {
      sheetId: sourceSheetId,
      start: { row: 0, col: 0 },
      source: { kind: "pivotTableResult", pivotTableId },
    })).toBe(true);
    engine.setCellInput(sourceSheetId, 10, 0, "=SUM(PivotReport)");

    expect(engine.getNamedRange("PivotReport")).toEqual({
      name: "PivotReport",
      sheetId: reportSheetId,
      start: { row: 2, col: 1 },
      end: { row: 5, col: 2 },
      source: { kind: "pivotTableResult", pivotTableId },
    });
    expect(numericValue(engine.getCellData(sourceSheetId, 10, 0)?.value)).toBe(60);

    const reshaped = engine.updatePivotTableDefinition(
      pivotTableId,
      definition("off"),
    );
    expect(reshaped.ok).toBe(true);
    expect(engine.getNamedRange("PivotReport")?.end).toEqual({ row: 4, col: 2 });
    expect(numericValue(engine.getCellData(sourceSheetId, 10, 0)?.value)).toBe(30);

    const moved = engine.movePivotTable(pivotTableId, {
      sheetId: sourceSheetId,
      anchor: { row: 15, col: 3 },
    });
    expect(moved.ok).toBe(true);
    expect(engine.getNamedRange("PivotReport")).toMatchObject({
      sheetId: sourceSheetId,
      start: { row: 15, col: 3 },
      end: { row: 17, col: 4 },
      source: { kind: "pivotTableResult", pivotTableId },
    });
    expect(numericValue(engine.getCellData(sourceSheetId, 10, 0)?.value)).toBe(30);

    const restored = SpreadsheetEngine.fromDocument(engine.createWorkbookDocument(), {
      persistence: null,
    });
    expect(restored.getNamedRange("PivotReport")).toMatchObject({
      sheetId: sourceSheetId,
      start: { row: 15, col: 3 },
      end: { row: 17, col: 4 },
      source: { kind: "pivotTableResult", pivotTableId },
    });
    expect(numericValue(restored.getCellData(sourceSheetId, 10, 0)?.value)).toBe(30);

    expect(restored.removePivotTable(pivotTableId)).toBe(true);
    expect(restored.getNamedRange("PivotReport")).toBeUndefined();
  });

  it("resolves ordinary charts from the latest Pivot result without changing source identity", () => {
    let persistedState: PersistedState | null = null;
    const persistence = {
      load: (): PersistedState | null => (
        persistedState
          ? JSON.parse(JSON.stringify(persistedState)) as PersistedState
          : null
      ),
      save: (state: PersistedState): void => {
        persistedState = JSON.parse(JSON.stringify(state)) as PersistedState;
      },
    };
    const engine = createEngine(persistence);
    const { created, sourceSheetId } = seedPivot(engine);
    const pivotTableId = created.pivotTable.id;
    expect(engine.defineNamedRange("PivotReport", {
      sheetId: sourceSheetId,
      start: { row: 0, col: 0 },
      source: { kind: "pivotTableResult", pivotTableId },
    })).toBe(true);
    const chart = engine.createChartSheetObject(sourceSheetId, {
      anchor: { cell: { row: 6, col: 4 } },
      chart: {
        source: {
          kind: "pivotTableResult",
          pivotTableId,
          orientation: "columns",
        },
      },
    });
    if (!chart) throw new Error("Expected chart creation to succeed");

    expect(engine.getResolvedChartData(chart.id)).toMatchObject({
      categories: ["North", "South", "Grand Total"],
      source: { kind: "pivotTableResult", pivotTableId },
      series: [{ name: "Sum of Sales", values: [10, 20, 30] }],
    });

    expect(engine.updatePivotTableDefinition(pivotTableId, definition("off")).ok)
      .toBe(true);
    expect(engine.getResolvedChartData(chart.id)).toMatchObject({
      categories: ["North", "South"],
      series: [{ name: "Sum of Sales", values: [10, 20] }],
    });
    expect(engine.movePivotTable(pivotTableId, {
      sheetId: sourceSheetId,
      anchor: { row: 15, col: 3 },
    }).ok).toBe(true);
    expect(engine.getSheetObject(chart.id)?.chart?.source).toEqual({
      kind: "pivotTableResult",
      pivotTableId,
      orientation: "columns",
    });
    expect(engine.getResolvedChartData(chart.id)?.series[0]?.values).toEqual([10, 20]);

    const restored = createEngine(persistence);
    expect(restored.getNamedRange("PivotReport")?.source).toEqual({
      kind: "pivotTableResult",
      pivotTableId,
    });
    expect(restored.getSheetObject(chart.id)?.chart?.source).toEqual({
      kind: "pivotTableResult",
      pivotTableId,
      orientation: "columns",
    });
    expect(restored.getResolvedChartData(chart.id)?.series[0]?.values).toEqual([10, 20]);
  });
});

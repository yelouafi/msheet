import type { CellCoord, CellRange } from "@msheet/core/types";
import { describe, expect, it } from "vitest";
import {
  createPivotRangeSource,
  SpreadsheetEngine,
  type PersistedState,
  type PersistenceAdapter,
  type PivotDefinition,
  type PivotTableResultState,
} from "../../index";

const sourceId = "pivot-format-source";
const regionFieldId = `${sourceId}:field:1`;
const productFieldId = `${sourceId}:field:2`;
const salesFieldId = `${sourceId}:field:3`;
const measureId = "sales-total";

function expandRanges(ranges: readonly CellRange[]): string[] {
  const cells: string[] = [];
  for (const range of ranges) {
    for (let row = range.start.row; row <= range.end.row; row += 1) {
      for (let col = range.start.col; col <= range.end.col; col += 1) {
        cells.push(`${row},${col}`);
      }
    }
  }
  return cells.sort();
}

function measureCells(state: PivotTableResultState): CellCoord[] {
  if (!state.layout || !state.region) return [];
  return state.layout.cells
    .filter((cell) => cell.coordinates?.measureId === measureId)
    .map((cell) => ({
      row: state.region!.range.start.row + cell.offset.row,
      col: state.region!.range.start.col + cell.offset.col,
    }));
}

function setup(persistence: PersistenceAdapter | null = null) {
  const engine = new SpreadsheetEngine({
    rows: 40,
    cols: 12,
    includeDefaultFormulaFunctionPacks: false,
    persistence,
  });
  const sourceSheetId = engine.getState().sheetOrder[0]!;
  const pivotSheetId = engine.addSheet();
  [
    ["Region", "Product", "Sales"],
    ["North", "A", "10"],
    ["North", "B", "20"],
    ["South", "A", "30"],
  ].forEach((values, row) => {
    values.forEach((value, col) => engine.setCellInput(sourceSheetId, row, col, value));
  });
  engine.addPivotSource(createPivotRangeSource({
    id: sourceId,
    sheetId: sourceSheetId,
    range: { start: { row: 0, col: 0 }, end: { row: 3, col: 2 } },
  }));
  const definition: PivotDefinition = {
    rowFieldIds: [regionFieldId, productFieldId],
    columnFieldIds: [],
    filters: [],
    reportLayout: "compact",
    measures: [{
      id: measureId,
      sourceFieldId: salesFieldId,
      caption: "Sum of Sales",
      summarizeBy: "sum",
    }],
  };
  const created = engine.createPivotTable({
    name: "Sales Pivot",
    sourceId,
    sheetId: pivotSheetId,
    anchor: { row: 1, col: 1 },
    definition,
  });
  if (!created.ok) throw new Error("Expected PivotTable creation to succeed");
  return { engine, pivotSheetId, pivotTableId: created.pivotTable.id };
}

describe("PivotTable conditional-format scope", () => {
  it("materializes semantic measure cells and follows layout and destination changes", () => {
    const { engine, pivotSheetId, pivotTableId } = setup();
    const initialState = engine.getPivotTableResultState(pivotTableId)!;
    const initialMeasureCells = measureCells(initialState);
    const firstMeasureCell = initialMeasureCells[0]!;
    const scope = engine.getConditionalFormatPivotScopeAtCell(
      pivotSheetId,
      firstMeasureCell.row,
      firstMeasureCell.col,
    );
    expect(scope).toEqual({ kind: "pivotTableValues", pivotTableId, measureId });

    const ruleId = engine.addConditionalFormatRule(pivotSheetId, {
      scope: scope!,
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      condition: { type: "cellValue", operator: "greaterThan", value: 15 },
      format: { bgColor: "#ffcccc" },
    });
    expect(ruleId).not.toBeNull();
    expect(expandRanges(engine.getSheet(pivotSheetId)!.conditionalFormats![0]!.ranges))
      .toEqual(initialMeasureCells.map(({ row, col }) => `${row},${col}`).sort());

    const pivotTable = engine.getPivotTable(pivotTableId)!;
    const updated = engine.updatePivotTableDefinition(pivotTableId, {
      ...pivotTable.definition,
      reportLayout: "tabular",
    });
    expect(updated.ok).toBe(true);
    const tabularCells = measureCells(engine.getPivotTableResultState(pivotTableId)!);
    expect(tabularCells).not.toEqual(initialMeasureCells);
    expect(expandRanges(engine.getSheet(pivotSheetId)!.conditionalFormats![0]!.ranges))
      .toEqual(tabularCells.map(({ row, col }) => `${row},${col}`).sort());

    const destinationSheetId = engine.addSheet();
    const moved = engine.movePivotTable(pivotTableId, {
      sheetId: destinationSheetId,
      anchor: { row: 3, col: 4 },
    });
    expect(moved.ok).toBe(true);
    expect(engine.getSheet(pivotSheetId)!.conditionalFormats).toBeUndefined();
    const movedRule = engine.getSheet(destinationSheetId)!.conditionalFormats![0]!;
    expect(movedRule.scope).toEqual(scope);
    expect(expandRanges(movedRule.ranges)).toEqual(
      measureCells(engine.getPivotTableResultState(pivotTableId)!)
        .map(({ row, col }) => `${row},${col}`)
        .sort(),
    );

    expect(engine.removePivotTable(pivotTableId)).toBe(true);
    expect(engine.getSheet(destinationSheetId)!.conditionalFormats).toBeUndefined();
  });

  it("duplicates scoped rules for the copied report with independent identity", () => {
    const { engine, pivotSheetId, pivotTableId } = setup();
    const firstMeasureCell = measureCells(
      engine.getPivotTableResultState(pivotTableId)!,
    )[0]!;
    const scope = engine.getConditionalFormatPivotScopeAtCell(
      pivotSheetId,
      firstMeasureCell.row,
      firstMeasureCell.col,
    )!;
    const ruleId = engine.addConditionalFormatRule(pivotSheetId, {
      scope,
      ranges: [],
      condition: { type: "cellValue", operator: "greaterThan", value: 15 },
      format: { bgColor: "#ffcccc" },
    });
    if (!ruleId) throw new Error("Expected scoped rule creation to succeed");

    const duplicated = engine.duplicatePivotTable(pivotTableId, {
      sheetId: pivotSheetId,
      anchor: { row: 15, col: 1 },
    });
    if (!duplicated.ok) throw new Error("Expected PivotTable duplicate to succeed");
    const rules = engine.getSheet(pivotSheetId)!.conditionalFormats!;
    expect(rules).toHaveLength(2);
    expect(rules[0]).toMatchObject({
      id: ruleId,
      scope: { kind: "pivotTableValues", pivotTableId, measureId },
    });
    expect(rules[1]).toMatchObject({
      scope: {
        kind: "pivotTableValues",
        pivotTableId: duplicated.pivotTable.id,
        measureId,
      },
      condition: rules[0]!.condition,
      format: rules[0]!.format,
    });
    expect(rules[1]!.id).not.toBe(ruleId);
    expect(expandRanges(rules[1]!.ranges)).toEqual(
      measureCells(duplicated.resultState)
        .map(({ row, col }) => `${row},${col}`)
        .sort(),
    );

    expect(engine.removePivotTable(pivotTableId)).toBe(true);
    expect(engine.getSheet(pivotSheetId)!.conditionalFormats).toMatchObject([{
      scope: { pivotTableId: duplicated.pivotTable.id, measureId },
    }]);
  });

  it("does not strand a PivotTable id when scoped-rule id reservation is exhausted", () => {
    const { engine: source, pivotSheetId, pivotTableId } = setup();
    const firstMeasureCell = measureCells(
      source.getPivotTableResultState(pivotTableId)!,
    )[0]!;
    const scope = source.getConditionalFormatPivotScopeAtCell(
      pivotSheetId,
      firstMeasureCell.row,
      firstMeasureCell.col,
    )!;
    for (const value of [10, 20]) {
      expect(source.addConditionalFormatRule(pivotSheetId, {
        scope,
        ranges: [],
        condition: { type: "cellValue", operator: "greaterThan", value },
        format: { bold: true },
      })).not.toBeNull();
    }
    const document = source.createWorkbookDocument();
    const rules = document.sheets[pivotSheetId]!.conditionalFormats!;
    rules[0]!.id = `cf-${Number.MAX_SAFE_INTEGER - 2}`;
    rules[1]!.id = "custom-last-scoped-rule";
    const engine = SpreadsheetEngine.fromDocument(document, { persistence: null });
    const before = engine.createWorkbookDocument();

    expect(() => engine.duplicatePivotTable(pivotTableId, {
      sheetId: pivotSheetId,
      anchor: { row: 15, col: 1 },
    })).toThrow(RangeError);
    expect(engine.createWorkbookDocument()).toEqual(before);

    const pivotTable = engine.getPivotTable(pivotTableId)!;
    const created = engine.createPivotTable({
      name: "Unstranded Pivot",
      sourceId: pivotTable.sourceId,
      sheetId: pivotSheetId,
      anchor: { row: 15, col: 1 },
      definition: pivotTable.definition,
    });
    expect(created).toMatchObject({
      ok: true,
      pivotTable: { id: "pivot-table-2" },
    });
  });

  it("clears the whole semantic rule when any materialized value cell is cleared", () => {
    const { engine, pivotSheetId, pivotTableId } = setup();
    const firstMeasureCell = measureCells(engine.getPivotTableResultState(pivotTableId)!)[0]!;
    const scope = engine.getConditionalFormatPivotScopeAtCell(
      pivotSheetId,
      firstMeasureCell.row,
      firstMeasureCell.col,
    )!;
    engine.addConditionalFormatRule(pivotSheetId, {
      scope,
      ranges: [],
      condition: { type: "cellValue", operator: "greaterThan", value: 15 },
      format: { bgColor: "#ffcccc" },
    });

    expect(engine.clearConditionalFormatRulesInRanges(pivotSheetId, [{
      start: firstMeasureCell,
      end: firstMeasureCell,
    }])).toBe(true);
    expect(engine.getSheet(pivotSheetId)!.conditionalFormats).toBeUndefined();
  });

  it("restores the semantic target and rematerializes it from persisted Pivot state", () => {
    let persisted: PersistedState | null = null;
    const persistence: PersistenceAdapter = {
      load: () => persisted,
      save: (state) => {
        persisted = state;
      },
    };
    const { engine, pivotSheetId, pivotTableId } = setup(persistence);
    const firstMeasureCell = measureCells(engine.getPivotTableResultState(pivotTableId)!)[0]!;
    const scope = engine.getConditionalFormatPivotScopeAtCell(
      pivotSheetId,
      firstMeasureCell.row,
      firstMeasureCell.col,
    )!;
    engine.addConditionalFormatRule(pivotSheetId, {
      scope,
      ranges: [],
      condition: { type: "cellValue", operator: "greaterThan", value: 15 },
      format: { bgColor: "#ffcccc" },
    });

    const restored = new SpreadsheetEngine({
      rows: 40,
      cols: 12,
      includeDefaultFormulaFunctionPacks: false,
      persistence,
    });
    const restoredRule = restored.getSheet(pivotSheetId)!.conditionalFormats![0]!;
    expect(restoredRule.scope).toEqual(scope);
    expect(expandRanges(restoredRule.ranges)).toEqual(
      measureCells(restored.getPivotTableResultState(pivotTableId)!)
        .map(({ row, col }) => `${row},${col}`)
        .sort(),
    );
  });
});

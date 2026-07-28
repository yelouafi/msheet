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
  type PivotTableResultState,
} from "../../index";

const sourceId = "sales-source";
const regionFieldId = `${sourceId}:field:1`;
const salesFieldId = `${sourceId}:field:2`;

function createWorkbook(
  persistence: {
    load(): PersistedState | null;
    save(state: PersistedState): void;
  } | null = null,
): SpreadsheetEngine {
  return new SpreadsheetEngine({
    persistence,
    rows: 30,
    cols: 10,
    includeDefaultFormulaFunctionPacks: false,
  });
}

function firstSheetId(engine: SpreadsheetEngine): string {
  return engine.getState().sheetOrder[0]!;
}

function setSalesSource(engine: SpreadsheetEngine, sheetId: string): void {
  [
    ["Region", "Sales"],
    ["North", "10"],
    ["South", "20"],
  ].forEach((row, rowIndex) => {
    row.forEach((value, colIndex) => {
      engine.setCellInput(sheetId, rowIndex, colIndex, value);
    });
  });
}

function addSalesSource(engine: SpreadsheetEngine, sheetId: string): void {
  const added = engine.addPivotSource(createPivotRangeSource({
    id: sourceId,
    sheetId,
    range: {
      start: { row: 0, col: 0 },
      end: { row: 2, col: 1 },
    },
  }));
  expect(added?.id).toBe(sourceId);
}

function salesDefinition(
  summarizeBy: "sum" | "count" = "sum",
): PivotDefinition {
  return {
    rowFieldIds: [regionFieldId],
    columnFieldIds: [],
    filters: [],
    measures: [{
      id: `sales-${summarizeBy}`,
      sourceFieldId: salesFieldId,
      caption: summarizeBy === "sum" ? "Sum of Sales" : "Count of Sales",
      summarizeBy,
    }],
  };
}

function numericValue(value: CellValue | undefined): number | null {
  return value && isNumericValue(value)
    ? numericToApproxNumber(value)
    : null;
}

function grandTotal(state: PivotTableResultState | undefined): number | null {
  return numericValue(
    state?.result?.cells.find((cell) => cell.role === "grandTotal")?.value,
  );
}

describe("durable PivotTable lifecycle", () => {
  it("creates a durable report and refreshes its result and revisions atomically", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    setSalesSource(engine, sheetId);
    addSalesSource(engine, sheetId);

    const created = engine.createPivotTable({
      sourceId,
      definition: salesDefinition(),
    });
    expect(created.ok).toBe(true);
    if (!created.ok) throw new Error("Expected PivotTable creation to succeed");

    expect(created.pivotTable).toMatchObject({
      id: "pivot-table-1",
      name: "PivotTable1",
      sourceRevision: 1,
      resultRevision: 1,
    });
    expect(grandTotal(created.resultState)).toBe(30);

    engine.setCellInput(sheetId, 1, 1, "15");
    expect(grandTotal(engine.getPivotTableResultState(created.pivotTable.id))).toBe(30);

    const refreshed = engine.refreshPivotTable(created.pivotTable.id);
    expect(refreshed.ok).toBe(true);
    if (!refreshed.ok) throw new Error("Expected PivotTable refresh to succeed");
    expect(refreshed.pivotTable).toMatchObject({
      sourceRevision: 2,
      resultRevision: 2,
    });
    expect(grandTotal(refreshed.resultState)).toBe(35);
  });

  it("preserves the last valid result and definition when refresh or update fails", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    setSalesSource(engine, sheetId);
    addSalesSource(engine, sheetId);
    const created = engine.createPivotTable({
      name: "Sales Pivot",
      sourceId,
      definition: salesDefinition(),
    });
    if (!created.ok) throw new Error("Expected PivotTable creation to succeed");

    engine.setCellInput(sheetId, 0, 1, "Region");
    const failedRefresh = engine.refreshPivotTable(created.pivotTable.id);
    expect(failedRefresh).toMatchObject({
      ok: false,
      error: {
        code: "sourceResolution",
        detailCode: "duplicateHeader",
      },
      pivotTable: {
        sourceRevision: 1,
        resultRevision: 1,
      },
      previousResultState: {
        sourceRevision: 1,
        resultRevision: 1,
        lastRefreshError: {
          code: "sourceResolution",
          detailCode: "duplicateHeader",
        },
      },
    });
    expect(grandTotal(engine.getPivotTableResultState(created.pivotTable.id))).toBe(30);

    engine.setCellInput(sheetId, 0, 1, "Sales");
    const invalidDefinition: PivotDefinition = {
      ...salesDefinition(),
      rowFieldIds: ["missing-field"],
    };
    const failedUpdate = engine.updatePivotTableDefinition(
      created.pivotTable.id,
      invalidDefinition,
    );
    expect(failedUpdate).toMatchObject({
      ok: false,
      error: {
        code: "computation",
        detailCode: "unknownField",
      },
    });
    expect(engine.getPivotTable(created.pivotTable.id)).toMatchObject({
      definition: salesDefinition(),
      sourceRevision: 1,
      resultRevision: 1,
    });
    expect(grandTotal(engine.getPivotTableResultState(created.pivotTable.id))).toBe(30);

    const recovered = engine.refreshPivotTable(created.pivotTable.id);
    expect(recovered.ok).toBe(true);
    if (!recovered.ok) throw new Error("Expected PivotTable recovery to succeed");
    expect(recovered.resultState.lastRefreshError).toBeUndefined();
    expect(recovered.pivotTable.resultRevision).toBe(2);
  });

  it("updates a shared source and all dependent reports as one transaction", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    setSalesSource(engine, sheetId);
    addSalesSource(engine, sheetId);
    const sumPivot = engine.createPivotTable({
      name: "Sum Pivot",
      sourceId,
      definition: salesDefinition("sum"),
    });
    const countPivot = engine.createPivotTable({
      name: "Count Pivot",
      sourceId,
      definition: salesDefinition("count"),
    });
    if (!sumPivot.ok || !countPivot.ok) {
      throw new Error("Expected both PivotTables to be created");
    }

    const failedUpdate = engine.updatePivotSource(createPivotRangeSource({
      id: sourceId,
      sheetId,
      range: {
        start: { row: 0, col: 0 },
        end: { row: 2, col: 0 },
      },
      fieldIds: [regionFieldId],
    }));
    expect(failedUpdate).toMatchObject({
      ok: false,
      error: {
        code: "computation",
        detailCode: "unknownField",
      },
    });
    expect(engine.getPivotSource(sourceId)).toMatchObject({
      range: {
        start: { row: 0, col: 0 },
        end: { row: 2, col: 1 },
      },
    });
    expect(engine.getPivotTable(sumPivot.pivotTable.id)).toMatchObject({
      sourceRevision: 1,
      resultRevision: 1,
    });
    expect(engine.getPivotTable(countPivot.pivotTable.id)).toMatchObject({
      sourceRevision: 1,
      resultRevision: 1,
    });

    engine.setCellInput(sheetId, 3, 0, "North");
    engine.setCellInput(sheetId, 3, 1, "5");
    const updated = engine.updatePivotSource(createPivotRangeSource({
      id: sourceId,
      sheetId,
      range: {
        start: { row: 0, col: 0 },
        end: { row: 3, col: 1 },
      },
      fieldIds: [regionFieldId, salesFieldId],
    }));

    expect(updated.ok).toBe(true);
    if (!updated.ok) throw new Error("Expected pivot source update to succeed");
    expect(updated.pivotTables.map((pivotTable) => [
      pivotTable.name,
      pivotTable.sourceRevision,
      pivotTable.resultRevision,
    ])).toEqual([
      ["Sum Pivot", 2, 2],
      ["Count Pivot", 2, 2],
    ]);
    expect(grandTotal(engine.getPivotTableResultState(sumPivot.pivotTable.id))).toBe(35);
    expect(grandTotal(engine.getPivotTableResultState(countPivot.pivotTable.id))).toBe(3);
  });

  it("persists definitions and revisions, then rederives local results on load", () => {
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
    const engine = createWorkbook(persistence);
    const sheetId = firstSheetId(engine);
    setSalesSource(engine, sheetId);
    addSalesSource(engine, sheetId);
    const created = engine.createPivotTable({
      name: "Durable Sales",
      sourceId,
      definition: salesDefinition(),
    });
    if (!created.ok) throw new Error("Expected PivotTable creation to succeed");
    engine.setCellInput(sheetId, 1, 1, "15");
    const refreshed = engine.refreshPivotTable(created.pivotTable.id);
    if (!refreshed.ok) throw new Error("Expected PivotTable refresh to succeed");

    const savedState = persistence.load();
    if (!savedState) throw new Error("Expected PivotTable state to be persisted");
    expect(savedState.pivotSources?.[sourceId]).toBeDefined();
    expect(savedState.pivotTables?.[created.pivotTable.id]).toMatchObject({
      name: "Durable Sales",
      sourceRevision: 2,
      resultRevision: 2,
    });

    const restored = createWorkbook(persistence);
    expect(restored.getPivotTable("Durable Sales")).toMatchObject({
      id: created.pivotTable.id,
      sourceRevision: 2,
      resultRevision: 2,
    });
    expect(grandTotal(restored.getPivotTableResultState("Durable Sales"))).toBe(35);
  });

  it("includes pivot definitions in document snapshots and rebuilds results on restore", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    setSalesSource(engine, sheetId);
    addSalesSource(engine, sheetId);
    const created = engine.createPivotTable({
      sourceId,
      definition: salesDefinition(),
    });
    if (!created.ok) throw new Error("Expected PivotTable creation to succeed");
    const snapshot = engine.createDocumentSnapshot();

    expect(engine.removePivotTable(created.pivotTable.id)).toBe(true);
    expect(engine.removePivotSource(sourceId)).toBe(true);
    expect(engine.getPivotTable(created.pivotTable.id)).toBeUndefined();

    engine.replaceDocument(snapshot);
    expect(engine.getPivotSource(sourceId)).toBeDefined();
    expect(engine.getPivotTable(created.pivotTable.id)).toBeDefined();
    expect(grandTotal(engine.getPivotTableResultState(created.pivotTable.id))).toBe(30);
  });

  it("supports report naming and guarded source/report deletion", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    setSalesSource(engine, sheetId);
    addSalesSource(engine, sheetId);
    const first = engine.createPivotTable({
      name: "Sales Analysis",
      sourceId,
      definition: salesDefinition(),
    });
    if (!first.ok) throw new Error("Expected PivotTable creation to succeed");

    const duplicate = engine.createPivotTable({
      name: "sales analysis",
      sourceId,
      definition: salesDefinition(),
    });
    expect(duplicate).toMatchObject({
      ok: false,
      error: { code: "nameConflict" },
    });
    expect(engine.renamePivotTable(first.pivotTable.id, "Regional Sales")).toBe(true);
    expect(engine.getPivotTable("regional sales")?.id).toBe(first.pivotTable.id);
    expect(engine.removePivotSource(sourceId)).toBe(false);
    expect(engine.removePivotTable("Regional Sales")).toBe(true);
    expect(engine.getPivotTableResultState(first.pivotTable.id)).toBeUndefined();
    expect(engine.removePivotSource(sourceId)).toBe(true);
  });
});

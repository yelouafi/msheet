import {
  isNumericValue,
  numberBackend,
  numericToApproxNumber,
} from "@msheet/core/numeric";
import { ErrorType } from "@msheet/core/errors";
import { buildDateSerial } from "@msheet/core/temporal";
import type { CellValue } from "@msheet/core/types";
import { describe, expect, it, vi } from "vitest";
import {
  createPivotRangeSource,
  createPivotTableSource,
  clonePivotDefinition,
  SpreadsheetEngine,
  type PersistedState,
  type PivotDefinition,
  type PivotTableResultState,
} from "../../index";
import { WorkbookKernel } from "../../WorkbookKernel";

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

function destination(sheetId: string, row: number = 5) {
  return {
    sheetId,
    anchor: { row, col: 0 },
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
  it("clones PivotTable style options without sharing durable references", () => {
    const definition: PivotDefinition = {
      ...salesDefinition(),
      style: {
        styleId: "mediumGreen",
        showRowHeaders: true,
        showColumnHeaders: true,
        bandedRows: true,
        bandedColumns: false,
      },
    };
    const clone = clonePivotDefinition(definition);

    expect(clone.style).toEqual(definition.style);
    expect(clone.style).not.toBe(definition.style);
  });

  it("clones show-items-with-no-data field identities without sharing references", () => {
    const definition: PivotDefinition = {
      ...salesDefinition(),
      showItemsWithNoDataFieldIds: [regionFieldId],
    };
    const clone = clonePivotDefinition(definition);

    expect(clone.showItemsWithNoDataFieldIds)
      .toEqual(definition.showItemsWithNoDataFieldIds);
    expect(clone.showItemsWithNoDataFieldIds)
      .not.toBe(definition.showItemsWithNoDataFieldIds);
  });

  it("clones date-grouping rules without sharing durable references", () => {
    const definition: PivotDefinition = {
      ...salesDefinition(),
      dateGroupings: [{
        fieldId: regionFieldId,
        levels: ["year", "quarter", "month"],
      }],
    };
    const clone = clonePivotDefinition(definition);

    expect(clone.dateGroupings).toEqual(definition.dateGroupings);
    expect(clone.dateGroupings).not.toBe(definition.dateGroupings);
    expect(clone.dateGroupings?.[0]).not.toBe(definition.dateGroupings?.[0]);
    expect(clone.dateGroupings?.[0]?.levels)
      .not.toBe(definition.dateGroupings?.[0]?.levels);
  });

  it("clones numeric-grouping rules without sharing durable references", () => {
    const definition: PivotDefinition = {
      ...salesDefinition(),
      numericGroupings: [{
        fieldId: regionFieldId,
        start: numberBackend.fromNumber(0),
        end: numberBackend.fromNumber(100),
        step: numberBackend.fromNumber(10),
      }],
    };
    const clone = clonePivotDefinition(definition);

    expect(clone.numericGroupings).toEqual(definition.numericGroupings);
    expect(clone.numericGroupings).not.toBe(definition.numericGroupings);
    expect(clone.numericGroupings[0]).not.toBe(definition.numericGroupings?.[0]);
    expect(clone.numericGroupings[0]?.start)
      .not.toBe(definition.numericGroupings?.[0]?.start);
  });

  it("creates a durable report and refreshes its result and revisions atomically", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    setSalesSource(engine, sheetId);
    addSalesSource(engine, sheetId);

    const created = engine.createPivotTable({
      sourceId,
      ...destination(sheetId),
      definition: {
        ...salesDefinition(),
        measures: salesDefinition().measures.map((measure) => ({
          ...measure,
          displayFormat: "\"$\"#,##0.00",
        })),
      },
    });
    expect(created.ok).toBe(true);
    if (!created.ok) throw new Error("Expected PivotTable creation to succeed");

    expect(created.pivotTable).toMatchObject({
      id: "pivot-table-1",
      name: "PivotTable1",
      sheetId,
      anchor: { row: 5, col: 0 },
      resultRevision: 1,
    });
    expect(created.resultState).toMatchObject({
      layout: {
        width: 2,
        height: 4,
      },
      region: {
        sheetId,
        range: {
          start: { row: 5, col: 0 },
          end: { row: 8, col: 1 },
        },
      },
    });
    expect(engine.getCellData(sheetId, 5, 0)).toMatchObject({
      input: "",
      value: "Region",
    });
    expect(engine.getState().sheets[sheetId]?.cells["5,0"]).toBeUndefined();
    expect(grandTotal(created.resultState)).toBe(30);

    engine.setCellInput(sheetId, 1, 1, "15");
    expect(grandTotal(engine.getPivotTableResultState(created.pivotTable.id))).toBe(30);

    const refreshed = engine.refreshPivotTable(created.pivotTable.id);
    expect(refreshed.ok).toBe(true);
    if (!refreshed.ok) throw new Error("Expected PivotTable refresh to succeed");
    expect(refreshed.pivotTable).toMatchObject({
      resultRevision: 2,
    });
    expect(engine.getPivotSource(sourceId)?.revision).toBe(2);
    expect(refreshed.resultState.sourceRevision).toBe(2);
    expect(grandTotal(refreshed.resultState)).toBe(35);
  });

  it("expands only the destination sheet to fit published PivotTable results", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    const siblingSheetId = engine.addSheet();
    setSalesSource(engine, sheetId);
    addSalesSource(engine, sheetId);

    const created = engine.createPivotTable({
      sourceId,
      sheetId,
      anchor: { row: 29, col: 9 },
      definition: salesDefinition(),
    });
    if (!created.ok) throw new Error("Expected PivotTable creation to succeed");

    expect(created.resultState.region?.range.end).toEqual({ row: 32, col: 10 });
    expect(engine.getState().config).toEqual({ rows: 33, cols: 11 });
    expect(engine.getSheetGridSize(sheetId)).toEqual({ rows: 33, cols: 11 });
    expect(engine.getSheetGridSize(siblingSheetId)).toEqual({ rows: 30, cols: 10 });

    const expandedDefinition: PivotDefinition = {
      ...salesDefinition(),
      measures: [
        ...salesDefinition().measures,
        {
          id: "sales-count",
          sourceFieldId: salesFieldId,
          caption: "Count of Sales",
          summarizeBy: "count",
        },
      ],
    };
    const expanded = engine.updatePivotTableDefinition(
      created.pivotTable.id,
      expandedDefinition,
    );
    if (!expanded.ok) throw new Error("Expected PivotTable resize to succeed");

    expect(expanded.resultState.region?.range.end).toEqual({ row: 32, col: 11 });
    expect(engine.getState().config).toEqual({ rows: 33, cols: 12 });
    expect(engine.getSheetGridSize(sheetId)).toEqual({ rows: 33, cols: 12 });
    expect(engine.getSheetGridSize(siblingSheetId)).toEqual({ rows: 30, cols: 10 });
  });

  it("duplicates a retained report with a shared source and independent report identity", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    setSalesSource(engine, sheetId);
    addSalesSource(engine, sheetId);
    const created = engine.createPivotTable({
      name: "Regional Sales",
      sourceId,
      ...destination(sheetId),
      definition: {
        ...salesDefinition(),
        filters: [{
          id: "regional-sales-filter",
          kind: "axisItems",
          fieldId: regionFieldId,
          mode: "include",
          items: ["North"],
        }],
        style: {
          styleId: "mediumGreen",
          showRowHeaders: true,
          showColumnHeaders: true,
          bandedRows: true,
          bandedColumns: false,
        },
      },
    });
    if (!created.ok) throw new Error("Expected PivotTable creation to succeed");

    expect(engine.duplicatePivotTable(created.pivotTable.id, {
      sheetId,
      anchor: { row: 6, col: 0 },
    })).toMatchObject({
      ok: false,
      error: { code: "collision" },
    });

    engine.setCellInput(sheetId, 1, 1, "15");
    const duplicated = engine.duplicatePivotTable(created.pivotTable.id, {
      sheetId,
      anchor: { row: 12, col: 0 },
    });
    if (!duplicated.ok) throw new Error("Expected PivotTable duplicate to succeed");

    expect(duplicated.pivotTable).toMatchObject({
      id: "pivot-table-2",
      name: "PivotTable1",
      sourceId,
      sheetId,
      anchor: { row: 12, col: 0 },
      resultRevision: 1,
    });
    expect(duplicated.pivotTable.definition.measures)
      .toEqual(created.pivotTable.definition.measures);
    expect(duplicated.pivotTable.definition.filters).toMatchObject([{
      id: "pivot-table-2:filter:1",
      kind: "axisItems",
      fieldId: regionFieldId,
      items: ["North"],
    }]);
    expect(created.pivotTable.definition.filters[0]?.id)
      .toBe("regional-sales-filter");
    expect(duplicated.resultState).toMatchObject({
      pivotTableId: duplicated.pivotTable.id,
      sourceRevision: 1,
      resultRevision: 1,
      region: {
        sheetId,
        anchor: { row: 12, col: 0 },
      },
    });
    expect(grandTotal(duplicated.resultState)).toBe(10);
    expect(engine.getPivotSource(sourceId)?.revision).toBe(1);

    const updatedDuplicate = engine.updatePivotTableDefinition(
      duplicated.pivotTable.id,
      {
        ...duplicated.pivotTable.definition,
        filters: [],
      },
    );
    if (!updatedDuplicate.ok) {
      throw new Error("Expected duplicated PivotTable update to succeed");
    }
    expect(grandTotal(updatedDuplicate.resultState)).toBe(30);
    expect(engine.getPivotTable(created.pivotTable.id)?.definition.filters)
      .toHaveLength(1);
    expect(grandTotal(engine.getPivotTableResultState(created.pivotTable.id)))
      .toBe(10);

    const refreshed = engine.refreshPivotTable(duplicated.pivotTable.id);
    expect(refreshed).toMatchObject({
      ok: true,
      pivotTable: { id: duplicated.pivotTable.id, resultRevision: 3 },
      resultState: { sourceRevision: 2 },
    });
    expect(grandTotal(engine.getPivotTableResultState(created.pivotTable.id)))
      .toBe(15);
    expect(grandTotal(engine.getPivotTableResultState(duplicated.pivotTable.id)))
      .toBe(35);

    expect(engine.removePivotTable(created.pivotTable.id)).toBe(true);
    expect(engine.removePivotSource(sourceId)).toBe(false);
    expect(engine.removePivotTable(duplicated.pivotTable.id)).toBe(true);
    expect(engine.removePivotSource(sourceId)).toBe(true);
  });

  it("refreshes all reports per shared source and automatically refreshes opted-in sources", async () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    setSalesSource(engine, sheetId);
    addSalesSource(engine, sheetId);
    const first = engine.createPivotTable({
      name: "First Sales",
      sourceId,
      ...destination(sheetId),
      definition: salesDefinition(),
    });
    const second = engine.createPivotTable({
      name: "Second Sales",
      sourceId,
      ...destination(sheetId, 10),
      definition: salesDefinition(),
    });
    if (!first.ok || !second.ok) {
      throw new Error("Expected both PivotTables to be created");
    }

    expect(engine.getPivotSource(sourceId)).toMatchObject({
      refreshPolicy: "manual",
      revision: 1,
    });
    engine.setCellInput(sheetId, 1, 1, "15");
    expect(grandTotal(engine.getPivotTableResultState(first.pivotTable.id))).toBe(30);
    expect(grandTotal(engine.getPivotTableResultState(second.pivotTable.id))).toBe(30);

    expect(engine.refreshAllPivotTables()).toMatchObject({
      ok: true,
      sources: [{ id: sourceId, revision: 2 }],
      pivotTables: [
        { id: first.pivotTable.id, resultRevision: 2 },
        { id: second.pivotTable.id, resultRevision: 2 },
      ],
    });
    expect(grandTotal(engine.getPivotTableResultState(first.pivotTable.id))).toBe(35);
    expect(grandTotal(engine.getPivotTableResultState(second.pivotTable.id))).toBe(35);

    engine.setCellInput(sheetId, 2, 1, "25");
    expect(grandTotal(engine.getPivotTableResultState(first.pivotTable.id))).toBe(35);
    expect(engine.setPivotSourceRefreshPolicy(sourceId, "onSourceChange"))
      .toMatchObject({ refreshPolicy: "onSourceChange", revision: 2 });
    await vi.waitFor(() => {
      expect(engine.getPivotSource(sourceId)?.revision).toBe(3);
    });
    expect(grandTotal(engine.getPivotTableResultState(first.pivotTable.id))).toBe(40);
    expect(grandTotal(engine.getPivotTableResultState(second.pivotTable.id))).toBe(40);

    engine.setCellInput(sheetId, 1, 1, "17");
    await vi.waitFor(() => {
      expect(engine.getPivotSource(sourceId)?.revision).toBe(4);
    });
    expect(engine.getPivotSource(sourceId)).toMatchObject({
      refreshPolicy: "onSourceChange",
      revision: 4,
    });
    expect(engine.getPivotTable(first.pivotTable.id)).toMatchObject({
      resultRevision: 4,
    });
    expect(engine.getPivotTable(second.pivotTable.id)).toMatchObject({
      resultRevision: 4,
    });
    expect(grandTotal(engine.getPivotTableResultState(first.pivotTable.id))).toBe(42);
    expect(grandTotal(engine.getPivotTableResultState(second.pivotTable.id))).toBe(42);

    engine.setCellInput(sheetId, 20, 5, "unrelated");
    expect(engine.getPivotSource(sourceId)?.revision).toBe(4);
    expect(engine.getPivotTable(first.pivotTable.id)?.resultRevision).toBe(4);

    expect(engine.setPivotSourceRefreshPolicy(sourceId, "manual"))
      .toMatchObject({ refreshPolicy: "manual", revision: 4 });
    engine.setCellInput(sheetId, 1, 1, "50");
    expect(grandTotal(engine.getPivotTableResultState(first.pivotTable.id))).toBe(42);
  });

  it("automatically refreshes formula-backed sources after range duplicate removal", async () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    engine.setCellInput(sheetId, 0, 0, "10");
    engine.setCellInput(sheetId, 1, 0, "10");
    engine.setCellInput(sheetId, 2, 0, "20");
    engine.setCellInput(sheetId, 0, 3, "Region");
    engine.setCellInput(sheetId, 0, 4, "Sales");
    engine.setCellInput(sheetId, 1, 3, "North");
    engine.setCellInput(sheetId, 1, 4, "=A2");
    engine.setCellInput(sheetId, 2, 3, "South");
    engine.setCellInput(sheetId, 2, 4, "=A3");
    expect(engine.addPivotSource(createPivotRangeSource({
      id: sourceId,
      sheetId,
      range: {
        start: { row: 0, col: 3 },
        end: { row: 2, col: 4 },
      },
    }))?.id).toBe(sourceId);
    const created = engine.createPivotTable({
      name: "Formula Sales",
      sourceId,
      ...destination(sheetId),
      definition: salesDefinition(),
    });
    if (!created.ok) throw new Error("Expected PivotTable creation to succeed");
    expect(grandTotal(engine.getPivotTableResultState(created.pivotTable.id))).toBe(30);
    expect(engine.setPivotSourceRefreshPolicy(sourceId, "onSourceChange"))
      .toMatchObject({ refreshPolicy: "onSourceChange", revision: 1 });

    expect(engine.removeDuplicatesFromRange(sheetId, {
      start: { row: 0, col: 0 },
      end: { row: 2, col: 0 },
    }, [0], { hasHeaders: false })).toMatchObject({
      removedRowCount: 1,
      uniqueRowCount: 2,
    });

    await vi.waitFor(() => {
      expect(engine.getPivotSource(sourceId)?.revision).toBe(2);
    });
    expect(grandTotal(engine.getPivotTableResultState(created.pivotTable.id))).toBe(20);
  });

  it("resolves one runtime cache per shared source revision", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    setSalesSource(engine, sheetId);
    addSalesSource(engine, sheetId);
    const resolveSource = vi.spyOn(WorkbookKernel.prototype, "resolvePivotSource");

    const first = engine.createPivotTable({
      name: "Cached Sum",
      sourceId,
      ...destination(sheetId),
      definition: salesDefinition(),
    });
    if (!first.ok) throw new Error("Expected first PivotTable creation to succeed");
    expect(resolveSource).not.toHaveBeenCalled();

    engine.setCellInput(sheetId, 1, 1, "15");
    const second = engine.createPivotTable({
      name: "Cached Count",
      sourceId,
      ...destination(sheetId, 10),
      definition: salesDefinition(),
    });
    if (!second.ok) throw new Error("Expected second PivotTable creation to succeed");
    expect(resolveSource).not.toHaveBeenCalled();
    expect(grandTotal(second.resultState)).toBe(30);

    const updated = engine.updatePivotTableDefinition(
      second.pivotTable.id,
      salesDefinition("count"),
    );
    if (!updated.ok) throw new Error("Expected cached definition update to succeed");
    expect(resolveSource).not.toHaveBeenCalled();
    expect(grandTotal(updated.resultState)).toBe(2);

    expect(engine.refreshPivotTable(first.pivotTable.id)).toMatchObject({
      ok: true,
      pivotTable: { id: first.pivotTable.id, resultRevision: 2 },
    });
    expect(resolveSource).toHaveBeenCalledTimes(1);
    expect(grandTotal(engine.getPivotTableResultState(first.pivotTable.id))).toBe(35);
    expect(grandTotal(engine.getPivotTableResultState(second.pivotTable.id))).toBe(2);
    expect(engine.getPivotTable(second.pivotTable.id)?.resultRevision).toBe(3);
  });

  it("keeps every shared-source report when one explicit refresh cannot be placed", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    setSalesSource(engine, sheetId);
    engine.setCellInput(sheetId, 3, 0, "North");
    engine.setCellInput(sheetId, 3, 1, "5");
    engine.addPivotSource(createPivotRangeSource({
      id: sourceId,
      sheetId,
      range: {
        start: { row: 0, col: 0 },
        end: { row: 3, col: 1 },
      },
    }));
    const first = engine.createPivotTable({
      name: "First Sales",
      sourceId,
      ...destination(sheetId),
      definition: salesDefinition(),
    });
    const second = engine.createPivotTable({
      name: "Second Sales",
      sourceId,
      ...destination(sheetId, 10),
      definition: salesDefinition(),
    });
    if (!first.ok || !second.ok) {
      throw new Error("Expected both PivotTables to be created");
    }
    engine.setCellInput(sheetId, 9, 0, "blocker");
    engine.setCellInput(sheetId, 3, 0, "East");
    engine.setCellInput(sheetId, 3, 1, "50");

    expect(engine.refreshPivotTable(second.pivotTable.id)).toMatchObject({
      ok: false,
      error: {
        code: "collision",
        pivotTableId: first.pivotTable.id,
        blockingRegion: {
          kind: "cell",
          range: {
            start: { row: 9, col: 0 },
            end: { row: 9, col: 0 },
          },
        },
      },
    });
    expect(engine.getPivotSource(sourceId)?.revision).toBe(1);
    expect(engine.getPivotTable(first.pivotTable.id)?.resultRevision).toBe(1);
    expect(engine.getPivotTable(second.pivotTable.id)?.resultRevision).toBe(1);
    expect(grandTotal(engine.getPivotTableResultState(first.pivotTable.id))).toBe(35);
    expect(grandTotal(engine.getPivotTableResultState(second.pivotTable.id))).toBe(35);
  });

  it("projects immutable PivotTable result windows before cloning layout cells", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    setSalesSource(engine, sheetId);
    addSalesSource(engine, sheetId);

    const created = engine.createPivotTable({
      sourceId,
      ...destination(sheetId),
      definition: salesDefinition(),
    });
    if (!created.ok) throw new Error("Expected PivotTable creation to succeed");

    const query = {
      ranges: [{
        start: { row: 6, col: 1 },
        end: { row: 6, col: 1 },
      }],
    };
    const window = engine.getPivotTableResultWindow(
      created.pivotTable.id,
      query,
    );

    expect(window).toMatchObject({
      pivotTableId: created.pivotTable.id,
      sourceFields: [
        { id: regionFieldId, name: "Region" },
        { id: salesFieldId, name: "Sales" },
      ],
      layoutWindow: {
        width: 2,
        height: 4,
        cells: [{
          offset: { row: 1, col: 1 },
          role: "value",
        }],
      },
      region: {
        anchor: { row: 5, col: 0 },
      },
    });
    expect(window?.layoutWindow?.cells).toHaveLength(1);
    expect(numericValue(window?.layoutWindow?.cells[0]?.value)).toBe(10);

    window!.sourceFields![0]!.name = "Mutated";
    window!.layoutWindow!.cells[0]!.offset.row = 99;
    window!.layoutWindow!.cells[0]!.value = "Mutated";
    window!.region!.anchor.row = 99;

    const nextWindow = engine.getPivotTableResultWindow(
      created.pivotTable.id,
      query,
    );
    expect(nextWindow?.sourceFields?.[0]?.name).toBe("Region");
    expect(nextWindow?.layoutWindow?.cells[0]?.offset).toEqual({
      row: 1,
      col: 1,
    });
    expect(numericValue(nextWindow?.layoutWindow?.cells[0]?.value)).toBe(10);
    expect(nextWindow?.region?.anchor).toEqual({ row: 5, col: 0 });
  });

  it("exposes generated cells to formulas and invalidates them on refresh, move, and removal", () => {
    const engine = new SpreadsheetEngine({
      rows: 30,
      cols: 10,
    });
    const sheetId = firstSheetId(engine);
    setSalesSource(engine, sheetId);
    addSalesSource(engine, sheetId);
    engine.setCellInput(sheetId, 10, 0, "=SUM(B7:B9)");
    engine.setCellInput(sheetId, 20, 0, "=B16");

    const created = engine.createPivotTable({
      sourceId,
      ...destination(sheetId),
      definition: {
        ...salesDefinition(),
        measures: salesDefinition().measures.map((measure) => ({
          ...measure,
          displayFormat: "\"$\"#,##0.00",
        })),
      },
    });
    if (!created.ok) throw new Error("Expected PivotTable creation to succeed");

    expect(engine.getCellData(sheetId, 5, 0)?.value).toBe("Region");
    expect(engine.getCellData(sheetId, 5, 1)?.value).toBe("Sum of Sales");
    expect(engine.getCellData(sheetId, 6, 0)?.value).toBe("North");
    expect(numericValue(engine.getCellData(sheetId, 6, 1)?.value)).toBe(10);
    expect(engine.getCellData(sheetId, 6, 1)?.format?.displayFormat)
      .toBe("\"$\"#,##0.00");
    expect(numericValue(engine.getCellData(sheetId, 8, 1)?.value)).toBe(30);
    expect(numericValue(engine.getCellData(sheetId, 10, 0)?.value)).toBe(60);
    expect(numericValue(engine.getCellData(sheetId, 20, 0)?.value)).toBeNull();
    expect(engine.getState().sheets[sheetId]?.cells["6,1"]).toBeUndefined();

    engine.setCellInput(sheetId, 1, 1, "15");
    expect(numericValue(engine.getCellData(sheetId, 10, 0)?.value)).toBe(60);

    const refreshed = engine.refreshPivotTable(created.pivotTable.id);
    if (!refreshed.ok) throw new Error("Expected PivotTable refresh to succeed");
    expect(numericValue(engine.getCellData(sheetId, 8, 1)?.value)).toBe(35);
    expect(engine.getCellData(sheetId, 8, 1)?.format?.displayFormat)
      .toBe("\"$\"#,##0.00");
    expect(numericValue(engine.getCellData(sheetId, 10, 0)?.value)).toBe(70);

    const moved = engine.movePivotTable(created.pivotTable.id, {
      sheetId,
      anchor: { row: 12, col: 0 },
    });
    if (!moved.ok) throw new Error("Expected PivotTable move to succeed");
    expect(engine.getCellData(sheetId, 5, 0)).toBeUndefined();
    expect(numericValue(engine.getCellData(sheetId, 10, 0)?.value)).toBe(0);
    expect(numericValue(engine.getCellData(sheetId, 15, 1)?.value)).toBe(35);
    expect(numericValue(engine.getCellData(sheetId, 20, 0)?.value)).toBe(35);

    expect(engine.removePivotTable(created.pivotTable.id)).toBe(true);
    expect(engine.getCellData(sheetId, 12, 0)).toBeUndefined();
    expect(numericValue(engine.getCellData(sheetId, 20, 0)?.value)).toBeNull();
  });

  it("rejects direct and bulk writes into generated regions without partial mutation", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    setSalesSource(engine, sheetId);
    addSalesSource(engine, sheetId);
    engine.formatCells(sheetId, [{ row: 6, col: 1 }], { bold: true });
    const created = engine.createPivotTable({
      sourceId,
      ...destination(sheetId),
      definition: {
        ...salesDefinition(),
        measures: salesDefinition().measures.map((measure) => ({
          ...measure,
          displayFormat: "\"$\"#,##0.00",
        })),
      },
    });
    if (!created.ok) throw new Error("Expected PivotTable creation to succeed");

    expect(engine.getCellData(sheetId, 6, 1)).toMatchObject({
      value: expect.anything(),
      format: {
        bold: true,
        displayFormat: "\"$\"#,##0.00",
      },
    });
    expect(engine.setCellInput(sheetId, 6, 1, "999")).toMatchObject({
      ok: false,
      error: {
        code: "protectedPivotTableRegion",
        pivotTableId: created.pivotTable.id,
        sheetId,
        coord: { row: 6, col: 1 },
        range: {
          start: { row: 5, col: 0 },
          end: { row: 8, col: 1 },
        },
      },
    });
    expect(numericValue(engine.getCellData(sheetId, 6, 1)?.value)).toBe(10);

    const bulkWrite = engine.writeCells([
      {
        kind: "input",
        sheetId,
        row: 10,
        col: 2,
        input: "must not commit",
      },
      {
        kind: "delete",
        sheetId,
        row: 7,
        col: 1,
      },
    ]);
    expect(bulkWrite).toMatchObject({
      ok: false,
      error: {
        code: "protectedPivotTableRegion",
        coord: { row: 7, col: 1 },
      },
    });
    expect(engine.getCellData(sheetId, 10, 2)).toBeUndefined();
    expect(numericValue(engine.getCellData(sheetId, 7, 1)?.value)).toBe(20);

    expect(engine.clearCells(sheetId, [{ row: 5, col: 0 }])).toMatchObject({
      ok: false,
      error: { code: "protectedPivotTableRegion" },
    });
    expect(engine.formatCells(
      sheetId,
      [{ row: 6, col: 1 }],
      { italic: true },
    )).toMatchObject({
      ok: false,
      error: { code: "protectedPivotTableRegion" },
    });
    expect(engine.formatCellPatches(sheetId, [{
      coord: { row: 6, col: 1 },
      format: { underline: true },
    }])).toMatchObject({
      ok: false,
      error: { code: "protectedPivotTableRegion" },
    });
    expect(engine.getCellData(sheetId, 6, 1)?.format).toEqual({
      bold: true,
      displayFormat: "\"$\"#,##0.00",
    });
    expect(engine.getState().sheets[sheetId]?.cells["6,1"]).toMatchObject({
      input: "",
      value: null,
      format: { bold: true },
    });
  });

  it("blocks dynamic-array spills from projecting into a generated region", () => {
    const engine = new SpreadsheetEngine({
      rows: 30,
      cols: 10,
    });
    const sheetId = firstSheetId(engine);
    setSalesSource(engine, sheetId);
    addSalesSource(engine, sheetId);
    const created = engine.createPivotTable({
      sourceId,
      sheetId,
      anchor: { row: 5, col: 3 },
      definition: salesDefinition(),
    });
    if (!created.ok) throw new Error("Expected PivotTable creation to succeed");

    expect(engine.setCellInput(sheetId, 6, 0, "=SEQUENCE(1,5)")).toEqual({
      ok: true,
    });
    expect(engine.getCellData(sheetId, 6, 0)?.value).toMatchObject({
      type: ErrorType.SPILL,
    });
    expect(engine.getCellData(sheetId, 6, 0)?.spill).toBeUndefined();
    expect(engine.getCellData(sheetId, 6, 3)?.value).toBe("North");
    expect(numericValue(engine.getCellData(sheetId, 6, 4)?.value)).toBe(10);
  });

  it("rejects reverse collisions from merges, tables, sorts, and border edits", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    setSalesSource(engine, sheetId);
    addSalesSource(engine, sheetId);
    const created = engine.createPivotTable({
      sourceId,
      ...destination(sheetId),
      definition: salesDefinition(),
    });
    if (!created.ok) throw new Error("Expected PivotTable creation to succeed");

    const pivotHeaderBounds = {
      topLeft: { row: 5, col: 0 },
      bottomRight: { row: 5, col: 1 },
    };
    expect(engine.canMergeRange(sheetId, pivotHeaderBounds)).toEqual({
      ok: false,
      reason: "protected-region",
    });
    expect(engine.mergeRange(sheetId, pivotHeaderBounds)).toEqual({
      ok: false,
      reason: "protected-region",
    });
    expect(engine.getState().sheets[sheetId]?.merges).toEqual({});

    expect(engine.createTableFromRange(sheetId, {
      topLeft: { row: 5, col: 0 },
      bottomRight: { row: 6, col: 1 },
    })).toBeNull();

    const totalRowTable = engine.createTableFromRange(sheetId, {
      topLeft: { row: 3, col: 0 },
      bottomRight: { row: 4, col: 1 },
    });
    if (!totalRowTable) throw new Error("Expected adjacent table creation to succeed");
    expect(engine.setTableTotalRow(totalRowTable.id, true)).toBeNull();
    expect(engine.getTable(totalRowTable.id)?.range).toMatchObject({
      start: { row: 3, col: 0 },
      end: { row: 4, col: 1 },
    });

    const sideTable = engine.createTableFromRange(sheetId, {
      topLeft: { row: 5, col: 3 },
      bottomRight: { row: 6, col: 4 },
    });
    if (!sideTable) throw new Error("Expected side table creation to succeed");
    expect(engine.resizeTable(sideTable.id, {
      topLeft: { row: 5, col: 1 },
      bottomRight: { row: 6, col: 4 },
    })).toBeNull();
    expect(engine.getTable(sideTable.id)?.range).toMatchObject({
      start: { row: 5, col: 3 },
      end: { row: 6, col: 4 },
    });

    engine.setCellInput(sheetId, 5, 2, "Sort");
    engine.setCellInput(sheetId, 6, 2, "2");
    engine.setCellInput(sheetId, 7, 2, "1");
    engine.setCellInput(sheetId, 8, 2, "3");
    expect(engine.sortRangeByColumn(
      sheetId,
      {
        topLeft: { row: 5, col: 0 },
        bottomRight: { row: 8, col: 2 },
      },
      2,
    )).toBe(false);
    expect(numericValue(engine.getCellData(sheetId, 6, 2)?.value)).toBe(2);
    expect(numericValue(engine.getCellData(sheetId, 7, 2)?.value)).toBe(1);

    expect(engine.patchBorderEdges(sheetId, [{
      key: "h:6:0",
      owner: "start",
      style: {
        color: "#ff0000",
        width: 1,
        lineStyle: "solid",
      },
    }])).toMatchObject({
      ok: false,
      error: {
        code: "protectedPivotTableRegion",
        pivotTableId: created.pivotTable.id,
        coord: { row: 5, col: 0 },
      },
    });
    expect(engine.getState().sheets[sheetId]?.borderEdges).toEqual({});
    expect(engine.getCellData(sheetId, 5, 0)?.value).toBe("Region");
    expect(numericValue(engine.getCellData(sheetId, 8, 1)?.value)).toBe(30);
  });

  it("keeps a safe adjacent edit while suppressing table auto-expansion into a pivot", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    setSalesSource(engine, sheetId);
    addSalesSource(engine, sheetId);
    const created = engine.createPivotTable({
      sourceId,
      ...destination(sheetId),
      definition: salesDefinition(),
    });
    if (!created.ok) throw new Error("Expected PivotTable creation to succeed");

    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 3, col: 0 },
      bottomRight: { row: 4, col: 2 },
    });
    if (!table) throw new Error("Expected adjacent table creation to succeed");

    expect(engine.setCellInput(sheetId, 5, 2, "standalone")).toEqual({
      ok: true,
    });
    expect(engine.getCellData(sheetId, 5, 2)?.value).toBe("standalone");
    expect(engine.getTable(table.id)?.range).toMatchObject({
      start: { row: 3, col: 0 },
      end: { row: 4, col: 2 },
    });
    expect(engine.getCellData(sheetId, 5, 0)?.value).toBe("Region");
    expect(engine.getCellData(sheetId, 5, 1)?.value).toBe("Sum of Sales");
  });

  it("preflights result resizing and moves without changing the last valid placement", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    setSalesSource(engine, sheetId);
    addSalesSource(engine, sheetId);
    const created = engine.createPivotTable({
      sourceId,
      ...destination(sheetId),
      definition: salesDefinition(),
    });
    if (!created.ok) throw new Error("Expected PivotTable creation to succeed");

    engine.setCellInput(sheetId, 5, 2, "Blocked");
    const expandedDefinition: PivotDefinition = {
      ...salesDefinition(),
      measures: [
        ...salesDefinition().measures,
        {
          id: "sales-count",
          sourceFieldId: salesFieldId,
          caption: "Count of Sales",
          summarizeBy: "count",
        },
      ],
    };
    const failedResize = engine.updatePivotTableDefinition(
      created.pivotTable.id,
      expandedDefinition,
    );
    expect(failedResize).toMatchObject({
      ok: false,
      error: {
        code: "collision",
        blockingRegion: {
          kind: "cell",
          sheetId,
          range: {
            start: { row: 5, col: 2 },
            end: { row: 5, col: 2 },
          },
        },
      },
      pivotTable: {
        anchor: { row: 5, col: 0 },
        resultRevision: 1,
      },
      previousResultState: {
        layout: { width: 2, height: 4 },
        region: {
          range: {
            start: { row: 5, col: 0 },
            end: { row: 8, col: 1 },
          },
        },
      },
    });

    engine.setCellInput(sheetId, 5, 2, "");
    const expanded = engine.updatePivotTableDefinition(
      created.pivotTable.id,
      expandedDefinition,
    );
    if (!expanded.ok) throw new Error("Expected PivotTable resize to succeed");
    expect(expanded).toMatchObject({
      pivotTable: {
        resultRevision: 2,
      },
      resultState: {
        sourceRevision: 1,
        layout: { width: 3, height: 4 },
        region: {
          range: {
            start: { row: 5, col: 0 },
            end: { row: 8, col: 2 },
          },
        },
      },
    });

    const failedMove = engine.movePivotTable(created.pivotTable.id, {
      sheetId,
      anchor: { row: 0, col: 0 },
    });
    expect(failedMove).toMatchObject({
      ok: false,
      error: {
        code: "collision",
        blockingRegion: { kind: "source" },
      },
      pivotTable: {
        anchor: { row: 5, col: 0 },
        resultRevision: 2,
      },
    });

    const moved = engine.movePivotTable(created.pivotTable.id, {
      sheetId,
      anchor: { row: 10, col: 2 },
    });
    if (!moved.ok) throw new Error("Expected PivotTable move to succeed");
    expect(moved).toMatchObject({
      pivotTable: {
        anchor: { row: 10, col: 2 },
        resultRevision: 2,
      },
      resultState: {
        region: {
          range: {
            start: { row: 10, col: 2 },
            end: { row: 13, col: 4 },
          },
        },
      },
    });
    expect(moved.resultState.lastRefreshError).toBeUndefined();
  });

  it("reports each destination blocker with a structured blocking region", () => {
    function setup(includeFormulaPacks: boolean = false) {
      const engine = new SpreadsheetEngine({
        persistence: null,
        rows: 30,
        cols: 10,
        includeDefaultFormulaFunctionPacks: includeFormulaPacks,
      });
      const sheetId = firstSheetId(engine);
      setSalesSource(engine, sheetId);
      addSalesSource(engine, sheetId);
      return { engine, sheetId };
    }

    function createAt(
      engine: SpreadsheetEngine,
      sheetId: string,
      row: number,
      col: number = 0,
    ) {
      return engine.createPivotTable({
        sourceId,
        sheetId,
        anchor: { row, col },
        definition: salesDefinition(),
      });
    }

    {
      const { engine, sheetId } = setup();
      expect(createAt(engine, sheetId, 0)).toMatchObject({
        ok: false,
        error: {
          code: "collision",
          blockingRegion: { kind: "source" },
        },
      });
    }
    {
      const { engine, sheetId } = setup();
      engine.setCellInput(sheetId, 5, 0, "Blocked");
      expect(createAt(engine, sheetId, 5)).toMatchObject({
        ok: false,
        error: {
          code: "collision",
          blockingRegion: { kind: "cell" },
        },
      });
    }
    {
      const { engine, sheetId } = setup();
      engine.mergeRange(sheetId, {
        topLeft: { row: 5, col: 0 },
        bottomRight: { row: 5, col: 1 },
      });
      expect(createAt(engine, sheetId, 5)).toMatchObject({
        ok: false,
        error: {
          code: "collision",
          blockingRegion: { kind: "merge" },
        },
      });
    }
    {
      const { engine, sheetId } = setup();
      expect(engine.createTableFromRange(sheetId, {
        topLeft: { row: 5, col: 0 },
        bottomRight: { row: 6, col: 1 },
      })).not.toBeNull();
      expect(createAt(engine, sheetId, 5)).toMatchObject({
        ok: false,
        error: {
          code: "collision",
          blockingRegion: { kind: "table" },
        },
      });
    }
    {
      const { engine, sheetId } = setup(true);
      engine.setCellInput(sheetId, 5, 0, "=SEQUENCE(2,2)");
      expect(engine.getCellData(sheetId, 5, 0)?.spill).toMatchObject({
        kind: "anchor",
        width: 2,
        height: 2,
      });
      expect(createAt(engine, sheetId, 5)).toMatchObject({
        ok: false,
        error: {
          code: "collision",
          blockingRegion: { kind: "spill" },
        },
      });
    }
    {
      const { engine, sheetId } = setup();
      const first = createAt(engine, sheetId, 5);
      if (!first.ok) throw new Error("Expected first PivotTable to succeed");
      expect(createAt(engine, sheetId, 6)).toMatchObject({
        ok: false,
        error: {
          code: "collision",
          blockingRegion: {
            kind: "pivotTable",
            objectId: first.pivotTable.id,
          },
        },
      });
    }
    {
      const { engine, sheetId } = setup();
      expect(createAt(engine, sheetId, 30, 9)).toMatchObject({
        ok: false,
        error: { code: "destinationOutOfBounds" },
      });
    }
  });

  it("preserves the last valid result and definition when refresh or update fails", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    setSalesSource(engine, sheetId);
    addSalesSource(engine, sheetId);
    const created = engine.createPivotTable({
      name: "Sales Pivot",
      sourceId,
      ...destination(sheetId),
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
      ...destination(sheetId),
      definition: salesDefinition("sum"),
    });
    const countPivot = engine.createPivotTable({
      name: "Count Pivot",
      sourceId,
      ...destination(sheetId, 9),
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
      resultRevision: 1,
    });
    expect(engine.getPivotTable(countPivot.pivotTable.id)).toMatchObject({
      resultRevision: 1,
    });

    engine.setCellInput(sheetId, 3, 0, "East");
    engine.setCellInput(sheetId, 3, 1, "5");
    const expandedSource = createPivotRangeSource({
      id: sourceId,
      sheetId,
      range: {
        start: { row: 0, col: 0 },
        end: { row: 3, col: 1 },
      },
      fieldIds: [regionFieldId, salesFieldId],
    });
    const failedPlacementUpdate = engine.updatePivotSource(expandedSource);
    expect(failedPlacementUpdate).toMatchObject({
      ok: false,
      error: {
        code: "collision",
        blockingRegion: {
          kind: "pivotTable",
          objectId: sumPivot.pivotTable.id,
        },
      },
    });
    expect(engine.getPivotSource(sourceId)).toMatchObject({
      range: {
        start: { row: 0, col: 0 },
        end: { row: 2, col: 1 },
      },
    });
    expect(engine.getPivotTable(sumPivot.pivotTable.id)).toMatchObject({
      resultRevision: 1,
    });
    expect(engine.getPivotTable(countPivot.pivotTable.id)).toMatchObject({
      resultRevision: 1,
    });

    const moved = engine.movePivotTable(countPivot.pivotTable.id, {
      sheetId,
      anchor: { row: 10, col: 0 },
    });
    expect(moved.ok).toBe(true);
    const updated = engine.updatePivotSource(expandedSource);

    expect(updated.ok).toBe(true);
    if (!updated.ok) throw new Error("Expected pivot source update to succeed");
    expect(updated.source.revision).toBe(2);
    expect(updated.pivotTables.map((pivotTable) => [
      pivotTable.name,
      pivotTable.resultRevision,
    ])).toEqual([
      ["Sum Pivot", 2],
      ["Count Pivot", 2],
    ]);
    expect(grandTotal(engine.getPivotTableResultState(sumPivot.pivotTable.id))).toBe(35);
    expect(grandTotal(engine.getPivotTableResultState(countPivot.pivotTable.id))).toBe(3);
  });

  it("keeps definition changes report-owned and refreshes a shared source atomically", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    setSalesSource(engine, sheetId);
    addSalesSource(engine, sheetId);
    const first = engine.createPivotTable({
      name: "First Report",
      sourceId,
      ...destination(sheetId),
      definition: salesDefinition(),
    });
    const second = engine.createPivotTable({
      name: "Second Report",
      sourceId,
      ...destination(sheetId, 10),
      definition: salesDefinition(),
    });
    if (!first.ok || !second.ok) {
      throw new Error("Expected both PivotTables to be created");
    }

    const definitionUpdate = engine.updatePivotTableDefinition(
      first.pivotTable.id,
      salesDefinition("count"),
    );
    expect(definitionUpdate.ok).toBe(true);
    if (!definitionUpdate.ok) throw new Error("Expected definition update to succeed");
    expect(engine.getPivotSource(sourceId)?.revision).toBe(1);
    expect(definitionUpdate.pivotTable.resultRevision).toBe(2);
    expect(definitionUpdate.resultState.sourceRevision).toBe(1);
    expect(engine.getPivotTableResultState(second.pivotTable.id)).toMatchObject({
      sourceRevision: 1,
      resultRevision: 1,
    });

    engine.setCellInput(sheetId, 1, 1, "15");
    const refreshed = engine.refreshPivotTable(first.pivotTable.id);
    expect(refreshed.ok).toBe(true);
    if (!refreshed.ok) throw new Error("Expected refresh to succeed");
    expect(engine.getPivotSource(sourceId)?.revision).toBe(2);
    expect(refreshed.resultState).toMatchObject({
      sourceRevision: 2,
      resultRevision: 3,
    });
    expect(engine.getPivotTableResultState(second.pivotTable.id)).toMatchObject({
      sourceRevision: 2,
      resultRevision: 2,
    });
    expect(grandTotal(engine.getPivotTableResultState(first.pivotTable.id))).toBe(2);
    expect(grandTotal(engine.getPivotTableResultState(second.pivotTable.id))).toBe(35);
  });

  it("rejects formula-to-PivotTable dependency cycles without advancing revisions", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    setSalesSource(engine, sheetId);
    addSalesSource(engine, sheetId);
    const created = engine.createPivotTable({
      sourceId,
      ...destination(sheetId),
      definition: salesDefinition(),
    });
    if (!created.ok) throw new Error("Expected PivotTable creation to succeed");

    engine.setCellInput(sheetId, 1, 1, "=B9+1");
    expect(numericValue(engine.getCellData(sheetId, 1, 1)?.value)).toBe(31);
    for (let attempt = 0; attempt < 3; attempt += 1) {
      const refresh = engine.refreshPivotTable(created.pivotTable.id);
      expect(refresh).toMatchObject({
        ok: false,
        error: { code: "dependencyCycle" },
        pivotTable: { resultRevision: 1 },
        previousResultState: {
          sourceRevision: 1,
          resultRevision: 1,
        },
      });
      expect(engine.getPivotSource(sourceId)?.revision).toBe(1);
      expect(grandTotal(engine.getPivotTableResultState(created.pivotTable.id))).toBe(30);
      expect(numericValue(engine.getCellData(sheetId, 1, 1)?.value)).toBe(31);
    }

    const restored = SpreadsheetEngine.fromDocument(engine.createWorkbookDocument(), {
      persistence: null,
    });
    expect(restored.getPivotTableResultState(created.pivotTable.id)).toMatchObject({
      region: null,
      lastRefreshError: { code: "dependencyCycle" },
    });
    expect(restored.getCellData(sheetId, 5, 0)).toBeUndefined();
    expect(restored.movePivotTable(created.pivotTable.id, destination(sheetId)))
      .toMatchObject({
        ok: false,
        error: { code: "dependencyCycle" },
      });

    const recoveredMove = engine.movePivotTable(
      created.pivotTable.id,
      destination(sheetId, 10),
    );
    expect(recoveredMove).toMatchObject({
      ok: true,
      pivotTable: {
        anchor: { row: 10, col: 0 },
        resultRevision: 1,
      },
      resultState: {
        sourceRevision: 1,
        resultRevision: 1,
      },
    });
    if (!recoveredMove.ok) throw new Error("Expected recovery move to succeed");
    expect(recoveredMove.resultState).not.toHaveProperty("lastRefreshError");
    expect(engine.getCellData(sheetId, 5, 0)).toBeUndefined();
    expect(engine.getCellData(sheetId, 10, 0)?.value).toBe("Region");
    expect(numericValue(engine.getCellData(sheetId, 1, 1)?.value)).toBe(1);
    expect(grandTotal(engine.getPivotTableResultState(created.pivotTable.id))).toBe(30);

    const recoveredRefresh = engine.refreshPivotTable(created.pivotTable.id);
    expect(recoveredRefresh).toMatchObject({
      ok: true,
      pivotTable: { resultRevision: 2 },
      resultState: {
        sourceRevision: 2,
        resultRevision: 2,
      },
    });
    expect(engine.getPivotSource(sourceId)?.revision).toBe(2);
    expect(grandTotal(engine.getPivotTableResultState(created.pivotTable.id))).toBe(21);

    const createEngine = createWorkbook();
    const createSheetId = firstSheetId(createEngine);
    setSalesSource(createEngine, createSheetId);
    createEngine.setCellInput(createSheetId, 1, 1, "=B9+1");
    addSalesSource(createEngine, createSheetId);
    expect(createEngine.createPivotTable({
      sourceId,
      ...destination(createSheetId),
      definition: salesDefinition(),
    })).toMatchObject({
      ok: false,
      error: { code: "dependencyCycle" },
    });
    expect(createEngine.getPivotTables()).toEqual({});
  });

  it("quarantines overlapping persisted reports with a deterministic active winner", () => {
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
    const first = engine.createPivotTable({
      name: "First Report",
      sourceId,
      ...destination(sheetId),
      definition: salesDefinition(),
    });
    const second = engine.createPivotTable({
      name: "Second Report",
      sourceId,
      ...destination(sheetId, 10),
      definition: salesDefinition(),
    });
    const collisionState = persistence.load();
    if (!first.ok || !second.ok || !collisionState?.pivotTables) {
      throw new Error("Expected persisted PivotTables");
    }

    const firstPersisted = collisionState.pivotTables[first.pivotTable.id]!;
    const secondPersisted = collisionState.pivotTables[second.pivotTable.id]!;
    secondPersisted.anchor = { ...firstPersisted.anchor };
    collisionState.pivotTables = {
      [second.pivotTable.id]: secondPersisted,
      [first.pivotTable.id]: firstPersisted,
    };
    persistedState = collisionState;

    const restored = createWorkbook(persistence);
    expect(restored.getPivotTableResultState(first.pivotTable.id)).toMatchObject({
      region: {
        range: {
          start: { row: 5, col: 0 },
          end: { row: 8, col: 1 },
        },
      },
    });
    expect(restored.getPivotTableResultState(second.pivotTable.id)).toMatchObject({
      result: { includedRecordCount: 2 },
      layout: { width: 2, height: 4 },
      region: null,
      lastRefreshError: {
        code: "collision",
        blockingRegion: {
          kind: "pivotTable",
          objectId: first.pivotTable.id,
        },
      },
    });
    expect(restored.getCellData(sheetId, 5, 0)?.value).toBe("Region");

    const moved = restored.movePivotTable(second.pivotTable.id, {
      sheetId,
      anchor: { row: 10, col: 0 },
    });
    expect(moved.ok).toBe(true);
    expect(restored.getCellData(sheetId, 10, 0)?.value).toBe("Region");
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
      ...destination(sheetId),
      definition: {
        ...salesDefinition(),
        measures: salesDefinition().measures.map((measure) => ({
          ...measure,
          displayFormat: "\"$\"#,##0.00",
        })),
        sort: [{
          fieldId: regionFieldId,
          direction: "descending",
          by: { kind: "label" },
        }],
      },
    });
    if (!created.ok) throw new Error("Expected PivotTable creation to succeed");
    engine.setCellInput(sheetId, 1, 1, "15");
    const refreshed = engine.refreshPivotTable(created.pivotTable.id);
    if (!refreshed.ok) throw new Error("Expected PivotTable refresh to succeed");
    engine.setPivotSourceRefreshPolicy(sourceId, "onSourceChange");
    engine.setCellInput(sheetId, 10, 0, "=B9");

    const savedState = persistence.load();
    if (!savedState) throw new Error("Expected PivotTable state to be persisted");
    expect(savedState.pivotSources?.[sourceId]).toMatchObject({
      refreshPolicy: "onSourceChange",
      revision: 2,
    });
    expect(savedState.pivotTables?.[created.pivotTable.id]).toMatchObject({
      name: "Durable Sales",
      sheetId,
      anchor: { row: 5, col: 0 },
      resultRevision: 2,
      definition: {
        schemaVersion: 6,
        grandTotalMode: "rowsAndColumns",
        reportLayout: "tabular",
        repeatItemLabels: true,
        measures: [{
          displayFormat: "\"$\"#,##0.00",
        }],
        sort: [{
          fieldId: regionFieldId,
          direction: "descending",
          by: { kind: "label" },
        }],
      },
    });

    const restored = createWorkbook(persistence);
    expect(restored.getPivotTable("Durable Sales")).toMatchObject({
      id: created.pivotTable.id,
      sheetId,
      anchor: { row: 5, col: 0 },
      resultRevision: 2,
    });
    expect(restored.getPivotSource(sourceId)).toMatchObject({
      refreshPolicy: "onSourceChange",
      revision: 2,
    });
    expect(
      restored.getPivotTable("Durable Sales")?.definition.measures[0]
        ?.displayFormat,
    ).toBe("\"$\"#,##0.00");
    expect(restored.getPivotTable("Durable Sales")?.definition).toMatchObject({
      collapsedRowMemberIds: [],
      collapsedColumnMemberIds: [],
      grandTotalMode: "rowsAndColumns",
      subtotals: [],
      reportLayout: "tabular",
      repeatItemLabels: true,
      showItemsWithNoDataFieldIds: [],
      sort: [{
        fieldId: regionFieldId,
        direction: "descending",
        by: { kind: "label" },
      }],
    });
    expect(restored.getPivotTable("Durable Sales")?.definition)
      .not.toHaveProperty("schemaVersion");
    expect(restored.getCellData(sheetId, 8, 1)?.format?.displayFormat)
      .toBe("\"$\"#,##0.00");
    expect(restored.getPivotTableResultState("Durable Sales")).toMatchObject({
      sourceRevision: 2,
      layout: { width: 2, height: 4 },
      region: {
        range: {
          start: { row: 5, col: 0 },
          end: { row: 8, col: 1 },
        },
      },
    });
    expect(grandTotal(restored.getPivotTableResultState("Durable Sales"))).toBe(35);
    expect(
      restored
        .getPivotTableResultState("Durable Sales")
        ?.result?.rowTree.map((member) => member.value),
    ).toEqual(["South", "North"]);
    expect(numericValue(restored.getCellData(sheetId, 10, 0)?.value)).toBe(35);
    expect(restored.getState().sheets[sheetId]?.cells["8,1"]).toBeUndefined();
  });

  it("persists repeated source fields as independent value measures", () => {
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
      name: "Sales Views",
      sourceId,
      ...destination(sheetId),
      definition: {
        ...salesDefinition(),
        measures: [
          salesDefinition().measures[0]!,
          {
            id: "sales-copy",
            sourceFieldId: salesFieldId,
            caption: "% of Parent Row Total",
            summarizeBy: "sum",
            valueCalculation: { kind: "percentOfParentRowTotal" },
          },
        ],
      },
    });
    if (!created.ok) throw new Error("Expected PivotTable creation to succeed");

    const restored = createWorkbook(persistence);
    expect(restored.getPivotTable("Sales Views")?.definition.measures)
      .toEqual([
        {
          id: "sales-sum",
          sourceFieldId: salesFieldId,
          caption: "Sum of Sales",
          summarizeBy: "sum",
        },
        {
          id: "sales-copy",
          sourceFieldId: salesFieldId,
          caption: "% of Parent Row Total",
          summarizeBy: "sum",
          valueCalculation: { kind: "percentOfParentRowTotal" },
        },
      ]);
    expect(restored.getCellData(sheetId, 5, 1)?.value).toBe("Sum of Sales");
    expect(restored.getCellData(sheetId, 5, 2)?.value).toBe(
      "% of Parent Row Total",
    );
    expect(numericValue(restored.getCellData(sheetId, 6, 1)?.value)).toBe(10);
    expect(numericValue(restored.getCellData(sheetId, 6, 2)?.value))
      .toBeCloseTo(1 / 3);
    expect(restored.getCellData(sheetId, 6, 2)?.format?.displayFormat)
      .toBe("0.00%");
  });

  it("persists calendar date grouping and reapplies it across refresh", () => {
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
    [
      ["Date", "Sales"],
      [String(buildDateSerial(2024, 1, 5)), "10"],
      [String(buildDateSerial(2024, 4, 2)), "20"],
      [String(buildDateSerial(2025, 1, 10)), "30"],
    ].forEach((row, rowIndex) => {
      row.forEach((value, colIndex) => {
        engine.setCellInput(sheetId, rowIndex, colIndex, value);
      });
    });
    engine.formatCells(sheetId, [
      { row: 1, col: 0 },
      { row: 2, col: 0 },
      { row: 3, col: 0 },
    ], { displayFormat: "yyyy-mm-dd" });
    const dateSourceId = "dated-sales-source";
    const dateFieldId = `${dateSourceId}:field:1`;
    engine.addPivotSource(createPivotRangeSource({
      id: dateSourceId,
      sheetId,
      range: {
        start: { row: 0, col: 0 },
        end: { row: 3, col: 1 },
      },
    }));
    const created = engine.createPivotTable({
      name: "Sales by Calendar",
      sourceId: dateSourceId,
      sheetId,
      anchor: { row: 10, col: 0 },
      definition: {
        rowFieldIds: [dateFieldId],
        columnFieldIds: [],
        filters: [],
        dateGroupings: [{
          fieldId: dateFieldId,
          levels: ["year", "quarter", "month"],
        }],
        measures: [{
          id: "dated-sales-sum",
          sourceFieldId: `${dateSourceId}:field:2`,
          caption: "Sum of Sales",
          summarizeBy: "sum",
        }],
      },
    });
    if (!created.ok) throw new Error("Expected grouped PivotTable creation");
    expect(created.resultState.result?.rowTree.map((year) => year.value))
      .toEqual(["2024", "2025"]);
    expect(created.resultState.sourceFields?.slice(-3)).toMatchObject([
      { name: "Years", dateGrouping: { level: "year" } },
      { name: "Quarters", dateGrouping: { level: "quarter" } },
      { name: "Months", dateGrouping: { level: "month" } },
    ]);
    expect(
      persistence.load()?.pivotTables?.[created.pivotTable.id]
        ?.definition.dateGroupings,
    ).toEqual([{
      fieldId: dateFieldId,
      levels: ["year", "quarter", "month"],
    }]);

    engine.setCellInput(sheetId, 1, 0, String(buildDateSerial(2026, 7, 8)));
    const refreshed = engine.refreshPivotTable(created.pivotTable.id);
    if (!refreshed.ok) throw new Error("Expected grouped PivotTable refresh");
    expect(refreshed.resultState.result?.rowTree.map((year) => year.value))
      .toEqual(["2024", "2025", "2026"]);
    expect(refreshed.pivotTable.definition.dateGroupings).toEqual([{
      fieldId: dateFieldId,
      levels: ["year", "quarter", "month"],
    }]);

    const restored = createWorkbook(persistence);
    expect(restored.getPivotTable("Sales by Calendar")?.definition.dateGroupings)
      .toEqual([{
        fieldId: dateFieldId,
        levels: ["year", "quarter", "month"],
      }]);
    expect(
      restored.getPivotTableResultState("Sales by Calendar")
        ?.result?.rowTree.map((year) => year.value),
    ).toEqual(["2024", "2025", "2026"]);
  });

  it("persists grand-total visibility across reload", () => {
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
      name: "No Grand Totals",
      sourceId,
      ...destination(sheetId),
      definition: {
        ...salesDefinition(),
        grandTotalMode: "off",
      },
    });
    if (!created.ok) throw new Error("Expected PivotTable creation to succeed");

    expect(persistence.load()?.pivotTables?.[created.pivotTable.id]?.definition)
      .toMatchObject({ grandTotalMode: "off" });
    expect(created.resultState.layout).toMatchObject({ width: 2, height: 3 });
    expect(grandTotal(created.resultState)).toBe(30);
    expect(engine.getCellData(sheetId, 8, 0)).toBeUndefined();

    const restored = createWorkbook(persistence);
    expect(restored.getPivotTable("No Grand Totals")?.definition)
      .toMatchObject({ grandTotalMode: "off" });
    expect(restored.getPivotTableResultState("No Grand Totals")?.layout)
      .toMatchObject({ width: 2, height: 3 });
    expect(grandTotal(restored.getPivotTableResultState("No Grand Totals")))
      .toBe(30);
  });

  it("persists automatic field subtotals across reload", () => {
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
    [
      ["Region", "City", "Sales"],
      ["North", "New York", "10"],
      ["North", "Boston", "20"],
      ["South", "Miami", "7"],
    ].forEach((row, rowIndex) => {
      row.forEach((value, colIndex) => {
        engine.setCellInput(sheetId, rowIndex, colIndex, value);
      });
    });
    const subtotalSourceId = "subtotal-source";
    engine.addPivotSource(createPivotRangeSource({
      id: subtotalSourceId,
      sheetId,
      range: {
        start: { row: 0, col: 0 },
        end: { row: 3, col: 2 },
      },
    }));
    const created = engine.createPivotTable({
      name: "Regional Subtotals",
      sourceId: subtotalSourceId,
      sheetId,
      anchor: { row: 6, col: 0 },
      definition: {
        rowFieldIds: [
          `${subtotalSourceId}:field:1`,
          `${subtotalSourceId}:field:2`,
        ],
        columnFieldIds: [],
        filters: [],
        measures: [{
          id: "subtotal-sales",
          sourceFieldId: `${subtotalSourceId}:field:3`,
          caption: "Sum of Sales",
          summarizeBy: "sum",
        }],
        subtotals: [{
          fieldId: `${subtotalSourceId}:field:1`,
          mode: "automatic",
        }],
      },
    });
    if (!created.ok) throw new Error("Expected PivotTable creation to succeed");

    expect(persistence.load()?.pivotTables?.[created.pivotTable.id]?.definition)
      .toMatchObject({
        subtotals: [{
          fieldId: `${subtotalSourceId}:field:1`,
          mode: "automatic",
        }],
      });
    expect(created.resultState.layout).toMatchObject({ width: 3, height: 7 });
    expect(engine.getCellData(sheetId, 9, 0)?.value).toBe("North Total");
    expect(numericValue(engine.getCellData(sheetId, 9, 2)?.value)).toBe(30);

    const restored = createWorkbook(persistence);
    expect(restored.getPivotTable("Regional Subtotals")?.definition.subtotals)
      .toEqual([{
        fieldId: `${subtotalSourceId}:field:1`,
        mode: "automatic",
      }]);
    expect(restored.getPivotTableResultState("Regional Subtotals")?.layout)
      .toMatchObject({ width: 3, height: 7 });
    expect(restored.getCellData(sheetId, 9, 0)?.value).toBe("North Total");
  });

  it("persists report layout across reload", () => {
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
    [
      ["Region", "City", "Sales"],
      ["East", "Boston", "20"],
      ["West", "Miami", "30"],
    ].forEach((row, rowIndex) => {
      row.forEach((value, colIndex) => {
        engine.setCellInput(sheetId, rowIndex, colIndex, value);
      });
    });
    const layoutSourceId = "layout-source";
    engine.addPivotSource(createPivotRangeSource({
      id: layoutSourceId,
      sheetId,
      range: {
        start: { row: 0, col: 0 },
        end: { row: 2, col: 2 },
      },
    }));
    const created = engine.createPivotTable({
      name: "Compact Sales",
      sourceId: layoutSourceId,
      sheetId,
      anchor: { row: 6, col: 0 },
      definition: {
        rowFieldIds: [
          `${layoutSourceId}:field:1`,
          `${layoutSourceId}:field:2`,
        ],
        columnFieldIds: [],
        filters: [],
        measures: [{
          id: "layout-sales",
          sourceFieldId: `${layoutSourceId}:field:3`,
          caption: "Sum of Sales",
          summarizeBy: "sum",
        }],
        reportLayout: "compact",
      },
    });
    if (!created.ok) throw new Error("Expected PivotTable creation to succeed");

    expect(persistence.load()?.pivotTables?.[created.pivotTable.id]?.definition)
      .toMatchObject({ reportLayout: "compact" });
    expect(created.resultState.layout).toMatchObject({ width: 2, height: 6 });
    expect(engine.getCellData(sheetId, 6, 0)?.value).toBe("Row Labels");
    expect(engine.getCellData(sheetId, 7, 0)?.value).toBe("East");
    expect(engine.getCellData(sheetId, 8, 0)).toMatchObject({
      value: "Boston",
      format: { indent: 3 },
    });
    expect(numericValue(engine.getCellData(sheetId, 8, 1)?.value)).toBe(20);

    const restored = createWorkbook(persistence);
    expect(restored.getPivotTable("Compact Sales")?.definition.reportLayout)
      .toBe("compact");
    expect(restored.getPivotTableResultState("Compact Sales")?.layout)
      .toMatchObject({ width: 2, height: 6 });
    expect(restored.getCellData(sheetId, 8, 0)).toMatchObject({
      value: "Boston",
      format: { indent: 3 },
    });
  });

  it("persists repeated item labels across reload", () => {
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
    [
      ["Region", "City", "Sales"],
      ["East", "Boston", "20"],
      ["East", "Cambridge", "10"],
      ["West", "Miami", "30"],
    ].forEach((row, rowIndex) => {
      row.forEach((value, colIndex) => {
        engine.setCellInput(sheetId, rowIndex, colIndex, value);
      });
    });
    const itemLabelSourceId = "item-label-source";
    engine.addPivotSource(createPivotRangeSource({
      id: itemLabelSourceId,
      sheetId,
      range: {
        start: { row: 0, col: 0 },
        end: { row: 3, col: 2 },
      },
    }));
    const created = engine.createPivotTable({
      name: "Unrepeated Labels",
      sourceId: itemLabelSourceId,
      sheetId,
      anchor: { row: 6, col: 0 },
      definition: {
        rowFieldIds: [
          `${itemLabelSourceId}:field:1`,
          `${itemLabelSourceId}:field:2`,
        ],
        columnFieldIds: [],
        filters: [],
        measures: [{
          id: "item-label-sales",
          sourceFieldId: `${itemLabelSourceId}:field:3`,
          caption: "Sum of Sales",
          summarizeBy: "sum",
        }],
        reportLayout: "tabular",
        repeatItemLabels: false,
      },
    });
    if (!created.ok) throw new Error("Expected PivotTable creation to succeed");

    expect(persistence.load()?.pivotTables?.[created.pivotTable.id]?.definition)
      .toMatchObject({
        reportLayout: "tabular",
        repeatItemLabels: false,
      });
    expect(created.resultState.layout).toMatchObject({ width: 3, height: 5 });
    expect(engine.getCellData(sheetId, 7, 0)?.value).toBe("East");
    expect(engine.getCellData(sheetId, 8, 0)?.value).toBeNull();
    expect(engine.getCellData(sheetId, 8, 1)?.value).toBe("Cambridge");
    expect(numericValue(engine.getCellData(sheetId, 8, 2)?.value)).toBe(10);

    const restored = createWorkbook(persistence);
    expect(
      restored.getPivotTable("Unrepeated Labels")?.definition.repeatItemLabels,
    ).toBe(false);
    expect(restored.getCellData(sheetId, 8, 0)?.value).toBeNull();
    expect(restored.getCellData(sheetId, 8, 1)?.value).toBe("Cambridge");
  });

  it("persists show-items-with-no-data fields across reload", () => {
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
    [
      ["Region", "Channel", "Sales"],
      ["East", "Online", "10"],
      ["West", "Retail", "20"],
      ["North", "Online", "30"],
    ].forEach((row, rowIndex) => {
      row.forEach((value, colIndex) => {
        engine.setCellInput(sheetId, rowIndex, colIndex, value);
      });
    });
    const noDataSourceId = "no-data-source";
    const noDataRegionFieldId = `${noDataSourceId}:field:1`;
    engine.addPivotSource(createPivotRangeSource({
      id: noDataSourceId,
      sheetId,
      range: {
        start: { row: 0, col: 0 },
        end: { row: 3, col: 2 },
      },
    }));
    const created = engine.createPivotTable({
      name: "All Regions",
      sourceId: noDataSourceId,
      sheetId,
      anchor: { row: 6, col: 0 },
      definition: {
        rowFieldIds: [noDataRegionFieldId],
        columnFieldIds: [],
        filters: [{
          id: "online-only",
          kind: "items",
          fieldId: `${noDataSourceId}:field:2`,
          mode: "include",
          items: ["Online"],
        }],
        measures: [{
          id: "no-data-sales",
          sourceFieldId: `${noDataSourceId}:field:3`,
          caption: "Sum of Sales",
          summarizeBy: "sum",
        }],
        showItemsWithNoDataFieldIds: [noDataRegionFieldId],
      },
    });
    if (!created.ok) throw new Error("Expected PivotTable creation to succeed");

    expect(
      persistence.load()?.pivotTables?.[created.pivotTable.id]?.definition
        .showItemsWithNoDataFieldIds,
    ).toEqual([noDataRegionFieldId]);
    expect(engine.getCellData(sheetId, 8, 0)?.value).toBe("West");
    expect(engine.getCellData(sheetId, 8, 1)?.value).toBeNull();

    const restored = createWorkbook(persistence);
    expect(
      restored.getPivotTable("All Regions")
        ?.definition.showItemsWithNoDataFieldIds,
    ).toEqual([noDataRegionFieldId]);
    expect(restored.getCellData(sheetId, 8, 0)?.value).toBe("West");
    expect(restored.getCellData(sheetId, 8, 1)?.value).toBeNull();
  });

  it("persists PivotTable style intent across reload", () => {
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
      name: "Styled Sales",
      sourceId,
      ...destination(sheetId),
      definition: {
        ...salesDefinition(),
        style: {
          styleId: "mediumGreen",
          showRowHeaders: true,
          showColumnHeaders: true,
          bandedRows: true,
          bandedColumns: true,
        },
      },
    });
    if (!created.ok) throw new Error("Expected PivotTable creation to succeed");

    expect(persistence.load()?.pivotTables?.[created.pivotTable.id]?.definition)
      .toMatchObject({
        style: {
          styleId: "mediumGreen",
          showRowHeaders: true,
          showColumnHeaders: true,
          bandedRows: true,
          bandedColumns: true,
        },
      });
    const restored = createWorkbook(persistence);
    expect(restored.getPivotTable("Styled Sales")?.definition.style).toEqual({
      styleId: "mediumGreen",
      showRowHeaders: true,
      showColumnHeaders: true,
      bandedRows: true,
      bandedColumns: true,
    });
    expect(restored.getPivotGeneratedCell(sheetId, 5, 0)?.style).toMatchObject({
      styleId: "mediumGreen",
      bandedRows: true,
      bandedColumns: true,
    });
  });

  it("persists collapsed row members by stable identity across refresh", () => {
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
    [
      ["Region", "City", "Sales"],
      ["East", "Boston", "20"],
      ["East", "Cambridge", "10"],
      ["West", "Miami", "30"],
    ].forEach((row, rowIndex) => {
      row.forEach((value, colIndex) => {
        engine.setCellInput(sheetId, rowIndex, colIndex, value);
      });
    });
    const collapseSourceId = "collapse-source";
    engine.addPivotSource(createPivotRangeSource({
      id: collapseSourceId,
      sheetId,
      range: {
        start: { row: 0, col: 0 },
        end: { row: 3, col: 2 },
      },
    }));
    const created = engine.createPivotTable({
      name: "Collapsed Sales",
      sourceId: collapseSourceId,
      sheetId,
      anchor: { row: 6, col: 0 },
      definition: {
        rowFieldIds: [
          `${collapseSourceId}:field:1`,
          `${collapseSourceId}:field:2`,
        ],
        columnFieldIds: [],
        filters: [],
        measures: [{
          id: "collapse-sales",
          sourceFieldId: `${collapseSourceId}:field:3`,
          caption: "Sum of Sales",
          summarizeBy: "sum",
        }],
      },
    });
    if (!created.ok) throw new Error("Expected PivotTable creation to succeed");
    const eastId = created.resultState.result?.rowTree[0]?.id;
    if (!eastId) throw new Error("Expected East member identity");

    const collapsed = engine.updatePivotTableDefinition(
      created.pivotTable.id,
      {
        ...created.pivotTable.definition,
        collapsedRowMemberIds: [eastId],
      },
    );
    if (!collapsed.ok) throw new Error("Expected collapse to succeed");

    expect(persistence.load()?.pivotTables?.[created.pivotTable.id]?.definition)
      .toMatchObject({ collapsedRowMemberIds: [eastId] });
    expect(collapsed.resultState.layout).toMatchObject({ width: 3, height: 4 });
    expect(engine.getCellData(sheetId, 7, 0)?.value).toBe("East");
    expect(engine.getCellData(sheetId, 7, 1)?.value).toBeNull();
    expect(numericValue(engine.getCellData(sheetId, 7, 2)?.value)).toBe(30);

    const restored = createWorkbook(persistence);
    expect(
      restored.getPivotTable("Collapsed Sales")
        ?.definition.collapsedRowMemberIds,
    ).toEqual([eastId]);
    expect(restored.getPivotTableResultState("Collapsed Sales")?.layout)
      .toMatchObject({ width: 3, height: 4 });

    restored.setCellInput(sheetId, 1, 2, "25");
    const refreshed = restored.refreshPivotTable("Collapsed Sales");
    if (!refreshed.ok) throw new Error("Expected refresh to succeed");
    expect(
      refreshed.resultState.result?.rowTree[0]?.id,
    ).toBe(eastId);
    expect(numericValue(restored.getCellData(sheetId, 7, 2)?.value)).toBe(35);
    expect(
      restored.getPivotTable("Collapsed Sales")
        ?.definition.collapsedRowMemberIds,
    ).toEqual([eastId]);
  });

  it("persists collapsed column members by stable identity across refresh", () => {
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
    [
      ["Region", "Year", "Quarter", "Sales"],
      ["East", "FY25", "Q1", "20"],
      ["East", "FY25", "Q2", "10"],
      ["West", "FY25", "Q1", "5"],
      ["West", "FY26", "Q1", "7"],
    ].forEach((row, rowIndex) => {
      row.forEach((value, colIndex) => {
        engine.setCellInput(sheetId, rowIndex, colIndex, value);
      });
    });
    const collapseSourceId = "column-collapse-source";
    engine.addPivotSource(createPivotRangeSource({
      id: collapseSourceId,
      sheetId,
      range: {
        start: { row: 0, col: 0 },
        end: { row: 4, col: 3 },
      },
    }));
    const created = engine.createPivotTable({
      name: "Collapsed Columns",
      sourceId: collapseSourceId,
      sheetId,
      anchor: { row: 6, col: 0 },
      definition: {
        rowFieldIds: [`${collapseSourceId}:field:1`],
        columnFieldIds: [
          `${collapseSourceId}:field:2`,
          `${collapseSourceId}:field:3`,
        ],
        filters: [],
        measures: [{
          id: "column-collapse-sales",
          sourceFieldId: `${collapseSourceId}:field:4`,
          caption: "Sum of Sales",
          summarizeBy: "sum",
        }],
      },
    });
    if (!created.ok) throw new Error("Expected PivotTable creation to succeed");
    const fy25Id = created.resultState.result?.columnTree[0]?.id;
    if (!fy25Id) throw new Error("Expected FY25 member identity");

    const collapsed = engine.updatePivotTableDefinition(
      created.pivotTable.id,
      {
        ...created.pivotTable.definition,
        collapsedColumnMemberIds: [fy25Id],
      },
    );
    if (!collapsed.ok) throw new Error("Expected collapse to succeed");

    expect(persistence.load()?.pivotTables?.[created.pivotTable.id]?.definition)
      .toMatchObject({ collapsedColumnMemberIds: [fy25Id] });
    expect(collapsed.resultState.layout).toMatchObject({ width: 4, height: 6 });
    expect(engine.getCellData(sheetId, 6, 1)?.value).toBe("FY25");
    expect(engine.getCellData(sheetId, 7, 1)?.value).toBeNull();
    expect(numericValue(engine.getCellData(sheetId, 9, 1)?.value)).toBe(30);

    const restored = createWorkbook(persistence);
    expect(
      restored.getPivotTable("Collapsed Columns")
        ?.definition.collapsedColumnMemberIds,
    ).toEqual([fy25Id]);
    expect(restored.getPivotTableResultState("Collapsed Columns")?.layout)
      .toMatchObject({ width: 4, height: 6 });

    restored.setCellInput(sheetId, 1, 3, "25");
    const refreshed = restored.refreshPivotTable("Collapsed Columns");
    if (!refreshed.ok) throw new Error("Expected refresh to succeed");
    expect(
      refreshed.resultState.result?.columnTree[0]?.id,
    ).toBe(fy25Id);
    expect(numericValue(restored.getCellData(sheetId, 9, 1)?.value)).toBe(35);
    expect(
      restored.getPivotTable("Collapsed Columns")
        ?.definition.collapsedColumnMemberIds,
    ).toEqual([fy25Id]);
  });

  it("persists label filters and reapplies them while rebuilding results", () => {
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
    const definition: PivotDefinition = {
      ...salesDefinition(),
      filters: [{
        id: "region-begins-n",
        kind: "label",
        fieldId: regionFieldId,
        operator: "beginsWith",
        value: "n",
      }],
    };
    const created = engine.createPivotTable({
      name: "Filtered Sales",
      sourceId,
      ...destination(sheetId),
      definition,
    });
    if (!created.ok) throw new Error("Expected PivotTable creation to succeed");

    expect(persistence.load()?.pivotTables?.[created.pivotTable.id]?.definition)
      .toMatchObject({
        filters: [{
          id: "region-begins-n",
          kind: "label",
          fieldId: regionFieldId,
          operator: "beginsWith",
          value: "n",
        }],
      });

    const restored = createWorkbook(persistence);
    expect(restored.getPivotTable("Filtered Sales")?.definition.filters)
      .toEqual(definition.filters);
    expect(
      restored
        .getPivotTableResultState("Filtered Sales")
        ?.result?.rowTree.map((member) => member.value),
    ).toEqual(["North"]);
    expect(grandTotal(restored.getPivotTableResultState("Filtered Sales")))
      .toBe(10);
  });

  it("persists value filters and reapplies them while rebuilding results", () => {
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
    const definition: PivotDefinition = {
      ...salesDefinition(),
      filters: [{
        id: "region-sales-over-15",
        kind: "value",
        fieldId: regionFieldId,
        measureId: "sales-sum",
        operator: "greaterThan",
        value: engine.getNumericBackend().fromNumber(15),
      }],
    };
    const created = engine.createPivotTable({
      name: "Value Filtered Sales",
      sourceId,
      ...destination(sheetId),
      definition,
    });
    if (!created.ok) throw new Error("Expected PivotTable creation to succeed");

    expect(persistence.load()?.pivotTables?.[created.pivotTable.id]?.definition)
      .toMatchObject({
        filters: [{
          id: "region-sales-over-15",
          kind: "value",
          fieldId: regionFieldId,
          measureId: "sales-sum",
          operator: "greaterThan",
          value: { kind: "number", value: 15 },
        }],
      });

    const restored = createWorkbook(persistence);
    expect(restored.getPivotTable("Value Filtered Sales")?.definition.filters)
      .toEqual(definition.filters);
    expect(
      restored
        .getPivotTableResultState("Value Filtered Sales")
        ?.result?.rowTree.map((member) => member.value),
    ).toEqual(["South"]);
    expect(
      grandTotal(
        restored.getPivotTableResultState("Value Filtered Sales"),
      ),
    ).toBe(20);
  });

  it("persists rank filters and reapplies them while rebuilding results", () => {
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
    const definition: PivotDefinition = {
      ...salesDefinition(),
      filters: [{
        id: "top-region-by-sales",
        kind: "rank",
        fieldId: regionFieldId,
        measureId: "sales-sum",
        direction: "top",
        count: 1,
      }],
    };
    const created = engine.createPivotTable({
      name: "Top Sales Region",
      sourceId,
      ...destination(sheetId),
      definition,
    });
    if (!created.ok) throw new Error("Expected PivotTable creation to succeed");

    expect(persistence.load()?.pivotTables?.[created.pivotTable.id]?.definition)
      .toMatchObject({
        filters: [{
          id: "top-region-by-sales",
          kind: "rank",
          fieldId: regionFieldId,
          measureId: "sales-sum",
          direction: "top",
          count: 1,
        }],
      });

    const restored = createWorkbook(persistence);
    expect(restored.getPivotTable("Top Sales Region")?.definition.filters)
      .toEqual(definition.filters);
    expect(
      restored
        .getPivotTableResultState("Top Sales Region")
        ?.result?.rowTree.map((member) => member.value),
    ).toEqual(["South"]);
    expect(grandTotal(restored.getPivotTableResultState("Top Sales Region")))
      .toBe(20);
  });

  it("restores pivot definitions and runtime results from engine checkpoints", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    setSalesSource(engine, sheetId);
    addSalesSource(engine, sheetId);
    const created = engine.createPivotTable({
      sourceId,
      ...destination(sheetId),
      definition: salesDefinition(),
    });
    if (!created.ok) throw new Error("Expected PivotTable creation to succeed");
    const checkpoint = engine.captureDocumentHistoryCheckpoint();

    expect(engine.removePivotTable(created.pivotTable.id)).toBe(true);
    expect(engine.removePivotSource(sourceId)).toBe(true);
    expect(engine.getPivotTable(created.pivotTable.id)).toBeUndefined();

    expect(engine.restoreHistoryCheckpoint(checkpoint)).toBe(true);
    expect(engine.getPivotSource(sourceId)).toBeDefined();
    expect(engine.getPivotTable(created.pivotTable.id)).toBeDefined();
    expect(grandTotal(engine.getPivotTableResultState(created.pivotTable.id))).toBe(30);
  });

  it("moves generated regions and range sources through safe structural edits", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    setSalesSource(engine, sheetId);
    addSalesSource(engine, sheetId);
    engine.setCellInput(sheetId, 10, 3, "=B9");
    const created = engine.createPivotTable({
      sourceId,
      ...destination(sheetId),
      definition: salesDefinition(),
    });
    if (!created.ok) throw new Error("Expected PivotTable creation to succeed");
    const beforeInsertCheckpoint = engine.captureDocumentHistoryCheckpoint();

    expect(engine.insertRows(sheetId, 0)).toBe(true);
    expect(engine.getPivotSource(sourceId)).toMatchObject({
      range: {
        start: { row: 1, col: 0 },
        end: { row: 3, col: 1 },
      },
      fieldIds: [regionFieldId, salesFieldId],
    });
    expect(engine.getPivotTable(created.pivotTable.id)).toMatchObject({
      anchor: { row: 6, col: 0 },
      resultRevision: 1,
    });
    expect(engine.getPivotTableResultState(created.pivotTable.id)).toMatchObject({
      region: {
        range: {
          start: { row: 6, col: 0 },
          end: { row: 9, col: 1 },
        },
      },
    });
    expect(engine.getCellData(sheetId, 6, 0)?.value).toBe("Region");
    expect(numericValue(engine.getCellData(sheetId, 9, 1)?.value)).toBe(30);
    expect(engine.getCellData(sheetId, 11, 3)?.input).toBe("=B10");
    expect(numericValue(engine.getCellData(sheetId, 11, 3)?.value)).toBe(30);
    const afterInsertCheckpoint = engine.captureDocumentHistoryCheckpoint();

    expect(engine.restoreHistoryCheckpoint(beforeInsertCheckpoint)).toBe(true);
    expect(engine.getPivotSource(sourceId)).toMatchObject({
      range: {
        start: { row: 0, col: 0 },
        end: { row: 2, col: 1 },
      },
    });
    expect(engine.getPivotTable(created.pivotTable.id)?.anchor).toEqual({ row: 5, col: 0 });
    expect(engine.getCellData(sheetId, 5, 0)?.value).toBe("Region");

    expect(engine.restoreHistoryCheckpoint(afterInsertCheckpoint)).toBe(true);
    expect(engine.getPivotTable(created.pivotTable.id)?.anchor).toEqual({ row: 6, col: 0 });
    expect(engine.getCellData(sheetId, 6, 0)?.value).toBe("Region");
    expect(engine.deleteRows(sheetId, 0)).toBe(true);
    expect(engine.getPivotTable(created.pivotTable.id)?.anchor).toEqual({ row: 5, col: 0 });
    expect(engine.getCellData(sheetId, 10, 3)?.input).toBe("=B9");
    expect(numericValue(engine.getCellData(sheetId, 10, 3)?.value)).toBe(30);
    expect(engine.getPivotSource(sourceId)).toMatchObject({
      range: {
        start: { row: 0, col: 0 },
        end: { row: 2, col: 1 },
      },
    });

    expect(engine.insertRows(sheetId, 5)).toBe(true);
    expect(engine.getPivotTable(created.pivotTable.id)?.anchor).toEqual({ row: 6, col: 0 });
    expect(engine.deleteRows(sheetId, 5)).toBe(true);
    expect(engine.getPivotTable(created.pivotTable.id)?.anchor).toEqual({ row: 5, col: 0 });

    const columnEngine = createWorkbook();
    const columnSheetId = firstSheetId(columnEngine);
    setSalesSource(columnEngine, columnSheetId);
    addSalesSource(columnEngine, columnSheetId);
    const columnPivot = columnEngine.createPivotTable({
      sourceId,
      sheetId: columnSheetId,
      anchor: { row: 5, col: 4 },
      definition: salesDefinition(),
    });
    if (!columnPivot.ok) throw new Error("Expected PivotTable creation to succeed");

    expect(columnEngine.insertColumns(columnSheetId, 1)).toBe(true);
    expect(columnEngine.getPivotSource(sourceId)).toMatchObject({
      range: {
        start: { row: 0, col: 0 },
        end: { row: 2, col: 2 },
      },
      fieldIds: [
        regionFieldId,
        `${sourceId}:field:3`,
        salesFieldId,
      ],
    });
    expect(columnEngine.getPivotTable(columnPivot.pivotTable.id)).toMatchObject({
      anchor: { row: 5, col: 5 },
      resultRevision: 1,
    });
    expect(columnEngine.getPivotTableResultState(columnPivot.pivotTable.id)).toMatchObject({
      region: {
        range: {
          start: { row: 5, col: 5 },
          end: { row: 8, col: 6 },
        },
      },
    });
    expect(columnEngine.getCellData(columnSheetId, 5, 5)?.value).toBe("Region");

    expect(columnEngine.deleteColumns(columnSheetId, 1)).toBe(true);
    expect(columnEngine.getPivotSource(sourceId)).toMatchObject({
      range: {
        start: { row: 0, col: 0 },
        end: { row: 2, col: 1 },
      },
      fieldIds: [regionFieldId, salesFieldId],
    });
    expect(columnEngine.getPivotTable(columnPivot.pivotTable.id)?.anchor).toEqual({
      row: 5,
      col: 4,
    });
  });

  it("rejects structural edits that split, delete, or push a generated region off-grid", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    setSalesSource(engine, sheetId);
    addSalesSource(engine, sheetId);
    const created = engine.createPivotTable({
      sourceId,
      ...destination(sheetId),
      definition: salesDefinition(),
    });
    if (!created.ok) throw new Error("Expected PivotTable creation to succeed");

    expect(engine.insertRows(sheetId, 6)).toBe(false);
    expect(engine.deleteRows(sheetId, 5)).toBe(false);
    expect(engine.insertColumns(sheetId, 1)).toBe(false);
    expect(engine.deleteColumns(sheetId, 0)).toBe(false);
    expect(engine.getPivotTable(created.pivotTable.id)).toMatchObject({
      anchor: { row: 5, col: 0 },
      resultRevision: 1,
    });
    expect(engine.getPivotTableResultState(created.pivotTable.id)).toMatchObject({
      region: {
        range: {
          start: { row: 5, col: 0 },
          end: { row: 8, col: 1 },
        },
      },
    });
    expect(engine.getCellData(sheetId, 5, 0)?.value).toBe("Region");
    expect(numericValue(engine.getCellData(sheetId, 8, 1)?.value)).toBe(30);
    expect(engine.getCellData(sheetId, 1, 0)?.input).toBe("North");

    const moved = engine.movePivotTable(created.pivotTable.id, {
      sheetId,
      anchor: { row: 26, col: 0 },
    });
    expect(moved.ok).toBe(true);
    expect(engine.insertRows(sheetId, 0)).toBe(false);
    expect(engine.getPivotTable(created.pivotTable.id)?.anchor).toEqual({ row: 26, col: 0 });
    expect(engine.getPivotTableResultState(created.pivotTable.id)?.region?.range.end).toEqual({
      row: 29,
      col: 1,
    });
  });

  it("protects live PivotTable sources from complete row, column, and sheet deletion", () => {
    const engine = createWorkbook();
    const sourceSheetId = firstSheetId(engine);
    const destinationSheetId = engine.addSheet();
    setSalesSource(engine, sourceSheetId);
    addSalesSource(engine, sourceSheetId);
    const created = engine.createPivotTable({
      sourceId,
      ...destination(destinationSheetId),
      definition: salesDefinition(),
    });
    if (!created.ok) throw new Error("Expected PivotTable creation to succeed");

    expect(engine.renameSheet(sourceSheetId, "Source Data")).toBe(true);
    expect(engine.renameSheet(destinationSheetId, "Pivot Report")).toBe(true);
    expect(engine.getPivotSource(sourceId)).toMatchObject({ sheetId: sourceSheetId });
    expect(engine.getPivotTable(created.pivotTable.id)).toMatchObject({
      sheetId: destinationSheetId,
    });
    expect(grandTotal(engine.getPivotTableResultState(created.pivotTable.id))).toBe(30);

    expect(engine.deleteRows(sourceSheetId, 0, 3)).toBe(false);
    expect(engine.deleteColumns(sourceSheetId, 0, 2)).toBe(false);
    expect(engine.deleteColumns(sourceSheetId, 1)).toBe(false);
    expect(engine.getPivotSource(sourceId)).toMatchObject({
      range: {
        start: { row: 0, col: 0 },
        end: { row: 2, col: 1 },
      },
      fieldIds: [regionFieldId, salesFieldId],
    });
    expect(engine.getCellData(sourceSheetId, 2, 0)?.input).toBe("South");
    expect(grandTotal(engine.getPivotTableResultState(created.pivotTable.id))).toBe(30);

    expect(engine.deleteRows(sourceSheetId, 2)).toBe(true);
    expect(engine.getPivotSource(sourceId)).toMatchObject({
      range: {
        start: { row: 0, col: 0 },
        end: { row: 1, col: 1 },
      },
    });
    expect(engine.getPivotTable(created.pivotTable.id)).toMatchObject({
      resultRevision: 1,
    });
    expect(grandTotal(engine.getPivotTableResultState(created.pivotTable.id))).toBe(30);

    const refreshed = engine.refreshPivotTable(created.pivotTable.id);
    expect(refreshed.ok).toBe(true);
    if (!refreshed.ok) throw new Error("Expected PivotTable refresh to succeed");
    expect(grandTotal(refreshed.resultState)).toBe(10);
    expect(engine.removeSheet(sourceSheetId)).toBe(false);
    expect(engine.getState().sheets[sourceSheetId]).toBeDefined();

    expect(engine.removeSheet(destinationSheetId)).toBe(true);
    expect(engine.getPivotTable(created.pivotTable.id)).toBeUndefined();
    expect(engine.getPivotTableResultState(created.pivotTable.id)).toBeUndefined();
    expect(engine.getPivotSource(sourceId)).toBeDefined();
  });

  it("keeps table-backed sources attached to stable table and column ids", () => {
    const engine = createWorkbook();
    const sourceSheetId = firstSheetId(engine);
    const destinationSheetId = engine.addSheet();
    setSalesSource(engine, sourceSheetId);
    const table = engine.createTable({
      sheetId: sourceSheetId,
      start: { row: 0, col: 0 },
      end: { row: 2, col: 1 },
      name: "SalesData",
      hasHeaders: true,
    });
    if (!table) throw new Error("Expected table creation to succeed");
    const tableSourceId = "sales-table-source";
    const added = engine.addPivotSource(createPivotTableSource({
      id: tableSourceId,
      tableId: table.id,
    }));
    expect(added).toEqual({
      id: tableSourceId,
      kind: "table",
      refreshPolicy: "manual",
      revision: 1,
      tableId: table.id,
    });
    const created = engine.createPivotTable({
      sourceId: tableSourceId,
      ...destination(destinationSheetId),
      definition: {
        rowFieldIds: [table.columns[0]!.id],
        columnFieldIds: [],
        filters: [],
        measures: [{
          id: "table-sales-sum",
          sourceFieldId: table.columns[1]!.id,
          caption: "Sum of Sales",
          summarizeBy: "sum",
        }],
      },
    });
    if (!created.ok) throw new Error("Expected PivotTable creation to succeed");
    const originalColumnIds = table.columns.map((column) => column.id);

    expect(engine.insertRows(sourceSheetId, 0)).toBe(true);
    expect(engine.getTable(table.id)?.range).toEqual({
      start: { row: 1, col: 0 },
      end: { row: 3, col: 1 },
    });
    expect(engine.insertColumns(sourceSheetId, 0)).toBe(true);
    expect(engine.getTable(table.id)).toMatchObject({
      range: {
        start: { row: 1, col: 1 },
        end: { row: 3, col: 2 },
      },
      columns: [
        { id: originalColumnIds[0] },
        { id: originalColumnIds[1] },
      ],
    });
    expect(engine.getPivotSource(tableSourceId)).toEqual({
      id: tableSourceId,
      kind: "table",
      refreshPolicy: "manual",
      revision: 1,
      tableId: table.id,
    });
    const refreshed = engine.refreshPivotTable(created.pivotTable.id);
    expect(refreshed.ok).toBe(true);
    if (!refreshed.ok) throw new Error("Expected PivotTable refresh to succeed");
    expect(grandTotal(refreshed.resultState)).toBe(30);

    expect(engine.deleteRows(sourceSheetId, 1, 3)).toBe(false);
    expect(engine.deleteColumns(sourceSheetId, 1, 2)).toBe(false);
    expect(engine.deleteColumns(sourceSheetId, 2)).toBe(false);
    expect(engine.getTable(table.id)).toBeDefined();
    expect(engine.getPivotSource(tableSourceId)).toBeDefined();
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
      ...destination(sheetId),
      definition: salesDefinition(),
    });
    if (!first.ok) throw new Error("Expected PivotTable creation to succeed");

    const duplicate = engine.createPivotTable({
      name: "sales analysis",
      sourceId,
      ...destination(sheetId, 10),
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

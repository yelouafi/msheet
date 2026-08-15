import { isNumericValue, numericToApproxNumber } from "@msheet/core/numeric";
import type { CellValue } from "@msheet/core/types";
import { describe, expect, it } from "vitest";
import {
  createPivotRangeSource,
  SpreadsheetEngine,
  type PersistedState,
} from "../../index";

const sourceId = "slicer-source";
const regionFieldId = `${sourceId}:field:1`;
const productFieldId = `${sourceId}:field:2`;
const salesFieldId = `${sourceId}:field:3`;

function createFixture(
  persistence: {
    load(): PersistedState | null;
    save(state: PersistedState): void;
  } | null = null,
) {
  const engine = new SpreadsheetEngine({
    cols: 12,
    persistence,
    rows: 30,
  });
  const sheetId = engine.getState().sheetOrder[0]!;
  [
    ["Region", "Product", "Sales"],
    ["East", "Apples", "10"],
    ["East", "Pears", "20"],
    ["West", "Apples", "5"],
  ].forEach((values, row) => {
    values.forEach((value, col) => engine.setCellInput(sheetId, row, col, value));
  });
  engine.addPivotSource(createPivotRangeSource({
    id: sourceId,
    sheetId,
    range: {
      start: { row: 0, col: 0 },
      end: { row: 3, col: 2 },
    },
  }));
  const created = engine.createPivotTable({
    sourceId,
    sheetId,
    anchor: { row: 8, col: 0 },
    definition: {
      rowFieldIds: [productFieldId],
      columnFieldIds: [],
      filters: [],
      measures: [{
        id: "sales-sum",
        sourceFieldId: salesFieldId,
        caption: "Sum of Sales",
        summarizeBy: "sum",
      }],
    },
  });
  if (!created.ok) throw new Error("Expected PivotTable creation to succeed.");
  return { engine, pivotTableId: created.pivotTable.id, sheetId };
}

function grandTotal(value: CellValue | undefined): number | null {
  return value && isNumericValue(value) ? numericToApproxNumber(value) : null;
}

function getGrandTotal(engine: SpreadsheetEngine, pivotTableId: string): number | null {
  return grandTotal(
    engine.getPivotTableResultState(pivotTableId)?.result?.cells
      .find((cell) => cell.role === "grandTotal")?.value,
  );
}

function createConnectedPivot(
  engine: SpreadsheetEngine,
  sheetId: string,
  row: number,
): string {
  const created = engine.createPivotTable({
    sourceId,
    sheetId,
    anchor: { row, col: 0 },
    definition: {
      rowFieldIds: [productFieldId],
      columnFieldIds: [],
      filters: [],
      measures: [{
        id: `sales-sum-${row}`,
        sourceFieldId: salesFieldId,
        caption: "Sum of Sales",
        summarizeBy: "sum",
      }],
    },
  });
  if (!created.ok) throw new Error("Expected connected PivotTable creation.");
  return created.pivotTable.id;
}

describe("Pivot slicer workbook lifecycle", () => {
  it("duplicates sheet-owned PivotTables, sources, and slicer connections", () => {
    const { engine, pivotTableId, sheetId } = createFixture();
    const slicer = engine.createPivotSlicerSheetObject(sheetId, {
      anchor: { cell: { row: 8, col: 4 }, width: 220, height: 280 },
      fieldId: regionFieldId,
      pivotTableId,
    });
    if (!slicer) throw new Error("Expected slicer creation to succeed.");
    expect(engine.setPivotSlicerSelection(
      slicer.id,
      ["string:4:East"],
    )).not.toBeNull();

    const copiedSheetId = engine.duplicateSheet(sheetId);
    expect(copiedSheetId).not.toBeNull();
    const copiedPivot = Object.values(engine.getPivotTables()).find(
      (pivotTable) => pivotTable.sheetId === copiedSheetId,
    );
    const copiedSlicer = engine.getSheetObjects(copiedSheetId!).find(
      (object) => object.kind === "slicer",
    );

    expect(copiedPivot?.id).not.toBe(pivotTableId);
    expect(copiedPivot?.sourceId).not.toBe(sourceId);
    expect(engine.getPivotSource(copiedPivot!.sourceId)).toMatchObject({
      kind: "range",
      sheetId: copiedSheetId,
    });
    expect(copiedSlicer?.id).not.toBe(slicer.id);
    expect(copiedSlicer).toMatchObject({
      kind: "slicer",
      slicer: {
        sourceId: copiedPivot?.sourceId,
        pivotTableIds: [copiedPivot?.id],
        selectedMemberKeys: ["string:4:East"],
      },
    });
    expect(copiedPivot?.definition.filters).toEqual([
      expect.objectContaining({
        kind: "slicerItems",
        slicerId: copiedSlicer?.id,
      }),
    ]);
    expect(getGrandTotal(engine, copiedPivot!.id)).toBe(30);
    expect(getGrandTotal(engine, pivotTableId)).toBe(30);
  });

  it("owns off-axis member selection and preserves it across report edits", () => {
    const { engine, pivotTableId, sheetId } = createFixture();
    const slicer = engine.createPivotSlicerSheetObject(sheetId, {
      anchor: { cell: { row: 8, col: 4 }, width: 220, height: 280 },
      fieldId: regionFieldId,
      pivotTableId,
    });
    expect(slicer).toMatchObject({
      kind: "slicer",
      name: "Region",
      slicer: {
        sourceId,
        fieldId: regionFieldId,
        pivotTableIds: [pivotTableId],
      },
    });
    if (!slicer) throw new Error("Expected slicer creation to succeed.");

    expect(engine.setPivotSlicerSelection(
      slicer.id,
      ["string:4:East"],
    )).toMatchObject({
      slicer: { selectedMemberKeys: ["string:4:East"] },
    });
    expect(engine.getPivotTable(pivotTableId)?.definition.filters).toEqual([
      {
        id: `pivot-slicer-filter:${slicer.id}`,
        kind: "slicerItems",
        slicerId: slicer.id,
        fieldId: regionFieldId,
        mode: "include",
        items: ["East"],
      },
    ]);
    expect(getGrandTotal(engine, pivotTableId)).toBe(30);

    const pivotTable = engine.getPivotTable(pivotTableId)!;
    expect(engine.updatePivotTableDefinition(pivotTableId, {
      ...pivotTable.definition,
      filters: [],
      reportLayout: "tabular",
    }).ok).toBe(true);
    expect(engine.getPivotTable(pivotTableId)?.definition.filters)
      .toEqual([expect.objectContaining({
        kind: "slicerItems",
        slicerId: slicer.id,
      })]);
    expect(getGrandTotal(engine, pivotTableId)).toBe(30);

    expect(engine.setPivotSlicerSelection(slicer.id, null)).toMatchObject({
      slicer: { pivotTableIds: [pivotTableId] },
    });
    expect(engine.getSheetObject(slicer.id)?.kind).toBe("slicer");
    expect(engine.getPivotTable(pivotTableId)?.definition.filters).toEqual([]);
    expect(getGrandTotal(engine, pivotTableId)).toBe(35);
  });

  it("clears slicer filters on object deletion and cascades objects on report deletion", () => {
    const { engine, pivotTableId, sheetId } = createFixture();
    const connectedPivotTableId = createConnectedPivot(engine, sheetId, 16);
    const first = engine.createPivotSlicerSheetObject(sheetId, {
      anchor: { cell: { row: 8, col: 4 } },
      fieldId: regionFieldId,
      pivotTableId,
    });
    if (!first) throw new Error("Expected slicer creation to succeed.");
    expect(engine.setPivotSlicerConnections(
      first.id,
      [pivotTableId, connectedPivotTableId],
    )).not.toBeNull();
    expect(engine.setPivotSlicerSelection(first.id, ["string:4:West"]))
      .not.toBeNull();
    expect(getGrandTotal(engine, pivotTableId)).toBe(5);
    expect(getGrandTotal(engine, connectedPivotTableId)).toBe(5);
    expect(engine.removeSheetObject(first.id)).toBe(true);
    expect(engine.getPivotTable(pivotTableId)?.definition.filters).toEqual([]);
    expect(engine.getPivotTable(connectedPivotTableId)?.definition.filters)
      .toEqual([]);
    expect(getGrandTotal(engine, pivotTableId)).toBe(35);
    expect(getGrandTotal(engine, connectedPivotTableId)).toBe(35);

    const second = engine.createPivotSlicerSheetObject(sheetId, {
      anchor: { cell: { row: 8, col: 4 } },
      fieldId: regionFieldId,
      pivotTableId,
    });
    if (!second) throw new Error("Expected slicer creation to succeed.");
    expect(engine.removePivotTable(pivotTableId)).toBe(true);
    expect(engine.getSheetObject(second.id)).toBeUndefined();
  });

  it("restores durable slicer identity, connection, selection, and filtering", () => {
    let persisted: PersistedState | null = null;
    const persistence = {
      load: () => persisted,
      save: (state: PersistedState) => {
        persisted = state;
      },
    };
    const { engine, pivotTableId, sheetId } = createFixture(persistence);
    const secondPivotTableId = createConnectedPivot(engine, sheetId, 16);
    const slicer = engine.createPivotSlicerSheetObject(sheetId, {
      anchor: { cell: { row: 8, col: 4 } },
      fieldId: regionFieldId,
      pivotTableId,
    });
    if (!slicer) throw new Error("Expected slicer creation to succeed.");
    expect(engine.setPivotSlicerConnections(
      slicer.id,
      [pivotTableId, secondPivotTableId],
    )).not.toBeNull();
    expect(engine.setPivotSlicerSelection(slicer.id, ["string:4:West"]))
      .not.toBeNull();

    const restored = new SpreadsheetEngine({
      cols: 12,
      persistence,
      rows: 30,
    });
    expect(restored.getSheetObject(slicer.id)).toMatchObject({
      id: slicer.id,
      kind: "slicer",
      slicer: {
        sourceId,
        fieldId: regionFieldId,
        pivotTableIds: [pivotTableId, secondPivotTableId],
        selectedMemberKeys: ["string:4:West"],
      },
    });
    expect(restored.getPivotTable(pivotTableId)?.definition.filters)
      .toEqual([expect.objectContaining({
        kind: "slicerItems",
        slicerId: slicer.id,
        items: ["West"],
      })]);
    expect(getGrandTotal(restored, pivotTableId)).toBe(5);
    expect(restored.getPivotTable(secondPivotTableId)?.definition.filters)
      .toEqual([expect.objectContaining({
        kind: "slicerItems",
        slicerId: slicer.id,
        items: ["West"],
      })]);
    expect(getGrandTotal(restored, secondPivotTableId)).toBe(5);
  });

  it("clears a connected report when the slicer's host sheet is removed", () => {
    const { engine, pivotTableId } = createFixture();
    const slicerSheetId = engine.addSheet();
    const slicer = engine.createPivotSlicerSheetObject(slicerSheetId, {
      anchor: { cell: { row: 0, col: 0 } },
      fieldId: regionFieldId,
      pivotTableId,
    });
    if (!slicer) throw new Error("Expected slicer creation to succeed.");
    expect(engine.setPivotSlicerSelection(slicer.id, ["string:4:West"]))
      .not.toBeNull();
    expect(getGrandTotal(engine, pivotTableId)).toBe(5);

    expect(engine.removeSheet(slicerSheetId)).toBe(true);
    expect(engine.getSheetObject(slicer.id)).toBeUndefined();
    expect(engine.getPivotTable(pivotTableId)?.definition.filters).toEqual([]);
    expect(getGrandTotal(engine, pivotTableId)).toBe(35);
  });

  it("connects and disconnects same-source reports while preserving one selection", () => {
    const { engine, pivotTableId, sheetId } = createFixture();
    const secondPivotTableId = createConnectedPivot(engine, sheetId, 16);
    const slicer = engine.createPivotSlicerSheetObject(sheetId, {
      anchor: { cell: { row: 8, col: 5 } },
      fieldId: regionFieldId,
      pivotTableId,
    });
    if (!slicer) throw new Error("Expected slicer creation to succeed.");
    expect(engine.setPivotSlicerSelection(slicer.id, ["string:4:West"]))
      .not.toBeNull();
    expect(getGrandTotal(engine, pivotTableId)).toBe(5);
    expect(getGrandTotal(engine, secondPivotTableId)).toBe(35);

    expect(engine.setPivotSlicerConnections(
      slicer.id,
      [pivotTableId, secondPivotTableId],
    )).toMatchObject({
      slicer: { pivotTableIds: [pivotTableId, secondPivotTableId] },
    });
    expect(getGrandTotal(engine, pivotTableId)).toBe(5);
    expect(getGrandTotal(engine, secondPivotTableId)).toBe(5);
    expect(engine.getPivotTable(secondPivotTableId)?.definition.filters)
      .toEqual([expect.objectContaining({
        kind: "slicerItems",
        slicerId: slicer.id,
        items: ["West"],
      })]);

    expect(engine.setPivotSlicerConnections(
      slicer.id,
      [secondPivotTableId],
    )).toMatchObject({
      slicer: { pivotTableIds: [secondPivotTableId] },
    });
    expect(getGrandTotal(engine, pivotTableId)).toBe(35);
    expect(getGrandTotal(engine, secondPivotTableId)).toBe(5);
    expect(engine.getPivotTable(pivotTableId)?.definition.filters).toEqual([]);
  });

  it("rejects incompatible connections without changing the slicer", () => {
    const { engine, pivotTableId, sheetId } = createFixture();
    const otherSourceId = "other-slicer-source";
    engine.addPivotSource(createPivotRangeSource({
      id: otherSourceId,
      sheetId,
      range: {
        start: { row: 0, col: 0 },
        end: { row: 3, col: 2 },
      },
    }));
    const other = engine.createPivotTable({
      sourceId: otherSourceId,
      sheetId,
      anchor: { row: 22, col: 0 },
      definition: {
        rowFieldIds: [`${otherSourceId}:field:2`],
        columnFieldIds: [],
        filters: [],
        measures: [{
          id: "other-sales-sum",
          sourceFieldId: `${otherSourceId}:field:3`,
          caption: "Sum of Sales",
          summarizeBy: "sum",
        }],
      },
    });
    if (!other.ok) throw new Error("Expected incompatible PivotTable creation.");
    const slicer = engine.createPivotSlicerSheetObject(sheetId, {
      anchor: { cell: { row: 8, col: 5 } },
      fieldId: regionFieldId,
      pivotTableId,
    });
    if (!slicer) throw new Error("Expected slicer creation to succeed.");

    expect(engine.setPivotSlicerConnections(
      slicer.id,
      [pivotTableId, other.pivotTable.id],
    )).toBeNull();
    expect(engine.getSheetObject(slicer.id)).toMatchObject({
      slicer: { pivotTableIds: [pivotTableId] },
    });
  });

  it("keeps every connected report and the slicer unchanged when batch placement fails", () => {
    const { engine, pivotTableId, sheetId } = createFixture();
    const secondPivotTableId = createConnectedPivot(engine, sheetId, 16);
    const slicer = engine.createPivotSlicerSheetObject(sheetId, {
      anchor: { cell: { row: 8, col: 5 } },
      fieldId: regionFieldId,
      pivotTableId,
    });
    if (!slicer) throw new Error("Expected slicer creation to succeed.");
    expect(engine.setPivotSlicerConnections(
      slicer.id,
      [pivotTableId, secondPivotTableId],
    )).not.toBeNull();
    expect(engine.setPivotSlicerSelection(slicer.id, ["string:4:West"]))
      .not.toBeNull();
    const firstRevision = engine.getPivotTable(pivotTableId)!.resultRevision;
    const secondRevision = engine.getPivotTable(secondPivotTableId)!.resultRevision;
    const secondRegion = engine.getPivotTableResultState(secondPivotTableId)!.region!;
    const blockingRow = secondRegion.range.end.row + 1;
    const blockingCol = secondRegion.range.start.col;
    expect(engine.setCellInput(sheetId, blockingRow, blockingCol, "Blocked").ok)
      .toBe(true);

    expect(engine.setPivotSlicerSelection(slicer.id, null)).toBeNull();
    expect(engine.getSheetObject(slicer.id)).toMatchObject({
      slicer: { selectedMemberKeys: ["string:4:West"] },
    });
    expect(engine.getPivotTable(pivotTableId)?.resultRevision).toBe(firstRevision);
    expect(engine.getPivotTable(secondPivotTableId)?.resultRevision).toBe(secondRevision);
    expect(getGrandTotal(engine, pivotTableId)).toBe(5);
    expect(getGrandTotal(engine, secondPivotTableId)).toBe(5);

    expect(engine.setCellInput(sheetId, blockingRow, blockingCol, "").ok)
      .toBe(true);
    expect(engine.setPivotSlicerSelection(slicer.id, null)).not.toBeNull();
    expect(getGrandTotal(engine, pivotTableId)).toBe(35);
    expect(getGrandTotal(engine, secondPivotTableId)).toBe(35);
  });
});

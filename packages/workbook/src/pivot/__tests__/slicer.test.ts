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

describe("Pivot slicer workbook lifecycle", () => {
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
    const first = engine.createPivotSlicerSheetObject(sheetId, {
      anchor: { cell: { row: 8, col: 4 } },
      fieldId: regionFieldId,
      pivotTableId,
    });
    if (!first) throw new Error("Expected slicer creation to succeed.");
    expect(engine.setPivotSlicerSelection(first.id, ["string:4:West"]))
      .not.toBeNull();
    expect(getGrandTotal(engine, pivotTableId)).toBe(5);
    expect(engine.removeSheetObject(first.id)).toBe(true);
    expect(engine.getPivotTable(pivotTableId)?.definition.filters).toEqual([]);
    expect(getGrandTotal(engine, pivotTableId)).toBe(35);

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
    const slicer = engine.createPivotSlicerSheetObject(sheetId, {
      anchor: { cell: { row: 8, col: 4 } },
      fieldId: regionFieldId,
      pivotTableId,
    });
    if (!slicer) throw new Error("Expected slicer creation to succeed.");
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
        pivotTableIds: [pivotTableId],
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
});

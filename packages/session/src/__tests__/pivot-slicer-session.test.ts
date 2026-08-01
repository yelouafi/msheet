import { describe, expect, it } from "vitest";
import {
  createPivotRangeSource,
  SpreadsheetEngine,
} from "@msheet/workbook";
import { SpreadsheetSession } from "../SpreadsheetSession";

function createFixture() {
  const engine = new SpreadsheetEngine({
    cols: 12,
    persistence: null,
    rows: 30,
  });
  const session = new SpreadsheetSession(engine);
  const sheetId = session.getState().activeSheetId;
  [
    ["Region", "Product", "Sales"],
    ["East", "Apples", "10"],
    ["East", "Pears", "20"],
    ["West", "Apples", "5"],
  ].forEach((values, row) => {
    values.forEach((value, col) => engine.setCellInput(sheetId, row, col, value));
  });
  const sourceId = "session-slicer-source";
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
      rowFieldIds: [`${sourceId}:field:2`],
      columnFieldIds: [],
      filters: [],
      measures: [{
        id: "sales-sum",
        sourceFieldId: `${sourceId}:field:3`,
        caption: "Sum of Sales",
        summarizeBy: "sum",
      }],
    },
  });
  if (!created.ok) throw new Error("Expected PivotTable creation to succeed.");
  session.selection.setActiveCell({ row: 8, col: 0 });
  return {
    engine,
    pivotTableId: created.pivotTable.id,
    regionFieldId: `${sourceId}:field:1`,
    session,
  };
}

describe("Pivot slicer session", () => {
  it("exposes insert and selection command descriptors with undoable dispatch", () => {
    const { engine, pivotTableId, regionFieldId, session } = createFixture();
    const insert = session.sheetObjects.getPivotSlicerInsertReadModel();
    expect(insert).toMatchObject({
      pivotTableId,
      pivotTableName: "PivotTable1",
      fields: [
        { id: regionFieldId, name: "Region", kind: "text" },
        { name: "Product", kind: "text" },
        { name: "Sales", kind: "number" },
      ],
    });
    const createCommand = insert?.fields.find(
      (field) => field.id === regionFieldId,
    )?.command;
    expect(createCommand).toEqual({
      kind: "createPivotSlicer",
      pivotTableId,
      fieldId: regionFieldId,
    });
    expect(session.sheetObjects.dispatchCommand(createCommand)).toBe(true);

    const slicer = session.sheetObjects.getPivotSlicerReadModel();
    expect(slicer).toMatchObject({
      fieldId: regionFieldId,
      fieldName: "Region",
      isActive: false,
      connections: [{
        pivotTableId,
        pivotTableName: "PivotTable1",
      }],
      members: [
        { key: "string:4:East", label: "East", count: 2, isSelected: true },
        { key: "string:4:West", label: "West", count: 1, isSelected: true },
      ],
    });
    if (!slicer) throw new Error("Expected a selected slicer read model.");

    expect(session.sheetObjects.dispatchCommand({
      ...slicer.applyCommand,
      selectedMemberKeys: ["string:4:West"],
    })).toBe(true);
    expect(session.sheetObjects.getPivotSlicerReadModel()).toMatchObject({
      isActive: true,
      selectedMemberKeys: ["string:4:West"],
      members: [
        { key: "string:4:East", isSelected: false },
        { key: "string:4:West", isSelected: true },
      ],
    });
    expect(engine.getPivotTable(pivotTableId)?.definition.filters)
      .toEqual([expect.objectContaining({
        kind: "slicerItems",
        items: ["West"],
      })]);

    session.undo();
    expect(session.sheetObjects.getPivotSlicerReadModel()).toMatchObject({
      isActive: false,
    });
    expect(engine.getPivotTable(pivotTableId)?.definition.filters).toEqual([]);

    session.redo();
    expect(session.sheetObjects.getPivotSlicerReadModel()).toMatchObject({
      isActive: true,
      selectedMemberKeys: ["string:4:West"],
    });
  });
});

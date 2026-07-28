import { beforeEach, describe, expect, it } from "vitest";
import { numericToApproxNumber, isNumericValue } from "@msheet/core/numeric";
import { SpreadsheetEngine } from "@msheet/workbook";
import { SpreadsheetSession } from "../SpreadsheetSession";

function createHarness(rows = 20, cols = 10) {
  const engine = new SpreadsheetEngine({
    persistence: null,
    rows,
    cols,
  });
  const session = new SpreadsheetSession(engine);
  return { engine, session };
}

function setSalesSource(
  engine: SpreadsheetEngine,
  sheetId: string,
): void {
  const rows = [
    ["Region", "Units", "Sales"],
    ["East", "2", "20"],
    ["West", "3", "30"],
  ];
  rows.forEach((row, rowIndex) => {
    row.forEach((value, colIndex) => {
      engine.setCellInput(sheetId, rowIndex, colIndex, value);
    });
  });
}

function cellValue(
  engine: SpreadsheetEngine,
  sheetId: string,
  row: number,
  col: number,
) {
  const value = engine.getCellData(sheetId, row, col)?.value ?? null;
  return isNumericValue(value) ? numericToApproxNumber(value) : value;
}

describe("PivotTableSessionFacet", () => {
  let engine: SpreadsheetEngine;
  let session: SpreadsheetSession;
  let sourceSheetId: string;

  beforeEach(() => {
    ({ engine, session } = createHarness());
    sourceSheetId = session.getState().activeSheetId;
    setSalesSource(engine, sourceSheetId);
    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 2 });
  });

  it("creates a range-backed PivotTable on a new sheet with session-owned heuristics", () => {
    expect(session.pivotTables.getInsertReadModel()).toEqual({
      canCreate: true,
      destination: "newSheet",
      source: {
        kind: "range",
        label: "=Sheet1!$A$1:$C$3",
      },
      fields: [
        {
          id: "pivot-source-1:field:1",
          name: "Region",
          isNumeric: false,
          defaultAreas: ["rows"],
        },
        {
          id: "pivot-source-1:field:2",
          name: "Units",
          isNumeric: true,
          defaultAreas: ["values"],
        },
        {
          id: "pivot-source-1:field:3",
          name: "Sales",
          isNumeric: true,
          defaultAreas: ["values"],
        },
      ],
    });

    const result = session.pivotTables.dispatchCreateCommand({
      kind: "createPivotTableFromSelection",
      destination: "newSheet",
    });

    expect(result.ok).toBe(true);
    if (!result.ok) return;
    const destinationSheetId = result.pivotTable.sheetId;
    expect(destinationSheetId).not.toBe(sourceSheetId);
    expect(session.getState()).toMatchObject({
      activeSheetId: destinationSheetId,
      selection: {
        activeCell: { row: 0, col: 0 },
      },
    });
    expect(cellValue(engine, destinationSheetId, 0, 0)).toBe("Region");
    expect(cellValue(engine, destinationSheetId, 0, 1)).toBe("Sum of Units");
    expect(cellValue(engine, destinationSheetId, 0, 2)).toBe("Sum of Sales");
    expect(cellValue(engine, destinationSheetId, 1, 0)).toBe("East");
    expect(cellValue(engine, destinationSheetId, 1, 1)).toBe(2);
    expect(cellValue(engine, destinationSheetId, 1, 2)).toBe(20);
    expect(cellValue(engine, destinationSheetId, 3, 1)).toBe(5);
    expect(cellValue(engine, destinationSheetId, 3, 2)).toBe(50);

    expect(session.pivotTables.getActivePivotTableId()).toBe(result.pivotTable.id);
    expect(session.pivotTables.getFieldListReadModel()).toMatchObject({
      pivotTableId: result.pivotTable.id,
      name: "PivotTable1",
      sourceLabel: "=Sheet1!$A$1:$C$3",
      fields: [
        { name: "Region", isNumeric: false },
        { name: "Units", isNumeric: true },
        { name: "Sales", isNumeric: true },
      ],
      areas: {
        filters: [],
        columns: [],
        rows: [
          {
            fieldId: "pivot-source-1:field:1",
            label: "Region",
            kind: "field",
          },
        ],
        values: [
          {
            fieldId: "pivot-source-1:field:2",
            label: "Sum of Units",
            kind: "measure",
            aggregation: "sum",
          },
          {
            fieldId: "pivot-source-1:field:3",
            label: "Sum of Sales",
            kind: "measure",
            aggregation: "sum",
          },
        ],
      },
      selectedCell: {
        role: "rowFieldHeader",
        fieldId: "pivot-source-1:field:1",
      },
    });

    session.selection.setActiveCell({ row: 1, col: 2 });
    expect(session.pivotTables.getFieldListReadModel()?.selectedCell).toEqual({
      role: "value",
      measureId: "pivot-source-1:measure:2",
    });
  });

  it("uses the containing table as the durable source", () => {
    const table = engine.createTableFromRange(sourceSheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 2, col: 2 },
    }, { hasHeaders: true });
    expect(table).not.toBeNull();

    expect(session.pivotTables.getInsertReadModel()).toMatchObject({
      canCreate: true,
      source: {
        kind: "table",
        label: table!.name,
      },
      fields: [
        { id: table!.columns[0]!.id, name: "Region" },
        { id: table!.columns[1]!.id, name: "Units" },
        { id: table!.columns[2]!.id, name: "Sales" },
      ],
    });

    const result = session.pivotTables.createFromSelection();
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.source).toEqual({
      id: "pivot-source-1",
      kind: "table",
      revision: 1,
      tableId: table!.id,
    });
  });

  it("records creation as one undoable document change", () => {
    const result = session.pivotTables.createFromSelection();
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    const destinationSheetId = result.pivotTable.sheetId;

    expect(session.getState().undoStack).toHaveLength(1);
    session.undo();
    expect(engine.getPivotTables()).toEqual({});
    expect(engine.getPivotSources()).toEqual({});
    expect(engine.getState().sheetOrder).toEqual([sourceSheetId]);

    session.redo();
    expect(engine.getPivotTable(result.pivotTable.id)).toMatchObject({
      sheetId: destinationSheetId,
      sourceId: result.source.id,
    });
    expect(engine.getPivotSource(result.source.id)).toEqual(result.source);
    expect(engine.getState().sheetOrder).toContain(destinationSheetId);
  });

  it("cleans up the source and destination sheet when placement fails", () => {
    ({ engine, session } = createHarness(3, 3));
    sourceSheetId = session.getState().activeSheetId;
    setSalesSource(engine, sourceSheetId);
    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 2 });

    const result = session.pivotTables.createFromSelection();

    expect(result).toMatchObject({
      ok: false,
      code: "creationFailed",
      error: { code: "destinationOutOfBounds" },
    });
    expect(engine.getPivotSources()).toEqual({});
    expect(engine.getPivotTables()).toEqual({});
    expect(engine.getState().sheetOrder).toEqual([sourceSheetId]);
    expect(session.getState().undoStack).toHaveLength(0);
  });

  it("reports invalid and empty authoring selections without mutating the workbook", () => {
    session.selection.addRange({ row: 4, col: 4 });
    expect(session.pivotTables.getInsertReadModel()).toEqual({
      canCreate: false,
      destination: "newSheet",
      source: null,
      fields: [],
      errorCode: "invalidSelection",
    });

    const { engine: emptyEngine, session: emptySession } = createHarness();
    expect(emptySession.pivotTables.createFromSelection()).toEqual({
      ok: false,
      code: "emptySource",
    });
    expect(emptyEngine.getPivotSources()).toEqual({});
    expect(emptyEngine.getPivotTables()).toEqual({});
  });

  it("returns cloned generated-cell semantics from the workbook boundary", () => {
    const result = session.pivotTables.createFromSelection();
    expect(result.ok).toBe(true);
    if (!result.ok) return;

    const first = engine.getPivotGeneratedCell(result.pivotTable.sheetId, 0, 0);
    expect(first).toMatchObject({
      pivotTableId: result.pivotTable.id,
      cell: {
        role: "rowFieldHeader",
        fieldId: "pivot-source-1:field:1",
      },
      region: {
        anchor: { row: 0, col: 0 },
      },
    });
    first!.region.anchor.row = 99;
    first!.cell.offset.row = 99;

    expect(engine.getPivotGeneratedCell(result.pivotTable.sheetId, 0, 0)).toMatchObject({
      cell: { offset: { row: 0, col: 0 } },
      region: { anchor: { row: 0, col: 0 } },
    });
  });
});

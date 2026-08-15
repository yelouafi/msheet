import { describe, expect, it, vi } from "vitest";
import { SpreadsheetEngine } from "@msheet/workbook";
import { SpreadsheetSession } from "../SpreadsheetSession";
import { unwrapCellValue } from "./helpers/cell-values";

function setup(rows = 20, cols = 10) {
  const engine = new SpreadsheetEngine({ persistence: null, rows, cols });
  const session = new SpreadsheetSession(engine);
  const sheetId = session.getState().activeSheetId;
  return { engine, session, sheetId };
}

function value(
  engine: SpreadsheetEngine,
  sheetId: string,
  row: number,
  col: number,
) {
  return unwrapCellValue(engine.getCellData(sheetId, row, col)?.value ?? null);
}

describe("SpreadsheetSession Remove Duplicates", () => {
  it("derives a range dialog model and removes duplicate rows in one history step", () => {
    const { engine, session, sheetId } = setup();
    engine.setCellInput(sheetId, 0, 0, "Product");
    engine.setCellInput(sheetId, 0, 1, "Qty");
    engine.setCellInput(sheetId, 0, 2, "Total");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    engine.setCellInput(sheetId, 1, 1, "2");
    engine.setCellInput(sheetId, 1, 2, "=B2*10");
    engine.setCellInput(sheetId, 2, 0, "Coffee");
    engine.setCellInput(sheetId, 2, 1, "3");
    engine.setCellInput(sheetId, 2, 2, "=B3*10");
    engine.setCellInput(sheetId, 3, 0, "tea");
    engine.setCellInput(sheetId, 3, 1, "2");
    engine.setCellInput(sheetId, 3, 2, "=B4*100");
    engine.setCellInput(sheetId, 4, 0, "Mint");
    engine.setCellInput(sheetId, 4, 1, "4");
    engine.setCellInput(sheetId, 4, 2, "=B5*2");
    engine.setCellInput(sheetId, 4, 4, "outside");
    session.selection.setRange({ row: 0, col: 0 }, { row: 4, col: 2 });

    expect(session.removeDuplicates.getReadModel()).toEqual({
      enabled: true,
      errorCode: null,
      sourceRangeLabel: "A1:C5",
    });
    const model = session.removeDuplicates.getDialogReadModel();
    expect(model).toMatchObject({
      canApply: true,
      columns: [
        { columnIndex: 0, columnLabel: "A", name: "Product" },
        { columnIndex: 1, columnLabel: "B", name: "Qty" },
        { columnIndex: 2, columnLabel: "C", name: "Total" },
      ],
      errorCode: null,
      hasHeadersLocked: false,
      input: { columnIndexes: [0, 1, 2], hasHeaders: true },
      sourceKind: "range",
    });

    const selectedColumns = session.removeDuplicates.getDialogReadModel({
      columnIndexes: [0, 1],
      hasHeaders: true,
    });
    const historyLengthBefore = session.getState().undoStack.length;
    expect(session.removeDuplicates.execute(selectedColumns.command!)).toMatchObject({
      ok: true,
      range: { start: { row: 0, col: 0 }, end: { row: 3, col: 2 } },
      removedRowCount: 1,
      uniqueRowCount: 3,
    });
    expect(session.getState().undoStack).toHaveLength(historyLengthBefore + 1);
    expect(session.getState().selection.ranges[0]).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 3, col: 2 },
    });
    expect(engine.getCellData(sheetId, 3, 0)?.input).toBe("Mint");
    expect(engine.getCellData(sheetId, 3, 2)?.input).toBe("=B4*2");
    expect(value(engine, sheetId, 3, 2)).toBe(8);
    expect(engine.getCellData(sheetId, 4, 0)).toBeUndefined();
    expect(engine.getCellData(sheetId, 4, 4)?.input).toBe("outside");

    session.undo();
    expect(engine.getCellData(sheetId, 3, 0)?.input).toBe("tea");
    expect(engine.getCellData(sheetId, 4, 0)?.input).toBe("Mint");
    session.redo();
    expect(engine.getCellData(sheetId, 3, 0)?.input).toBe("Mint");
  });

  it("supports headerless ranges and selected comparison columns", () => {
    const { engine, session, sheetId } = setup();
    engine.setCellInput(sheetId, 0, 0, "Tea");
    engine.setCellInput(sheetId, 0, 1, "2");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    engine.setCellInput(sheetId, 1, 1, "9");
    engine.setCellInput(sheetId, 2, 0, "Coffee");
    engine.setCellInput(sheetId, 2, 1, "3");
    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 1 });

    const model = session.removeDuplicates.getDialogReadModel({
      columnIndexes: [0],
      hasHeaders: false,
    });
    expect(model.columns).toEqual([
      { columnIndex: 0, columnLabel: "A", name: null },
      { columnIndex: 1, columnLabel: "B", name: null },
    ]);
    expect(session.removeDuplicates.dispatch(model.command!)).toMatchObject({
      ok: true,
      removedRowCount: 1,
      uniqueRowCount: 2,
    });
    expect(engine.getCellData(sheetId, 0, 1)?.input).toBe("2");
    expect(engine.getCellData(sheetId, 1, 0)?.input).toBe("Coffee");
    expect(engine.getCellData(sheetId, 1, 1)?.input).toBe("3");
  });

  it("routes an active table through the durable table command", () => {
    const { engine, session, sheetId } = setup();
    engine.setCellInput(sheetId, 0, 0, "Product");
    engine.setCellInput(sheetId, 0, 1, "Qty");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    engine.setCellInput(sheetId, 1, 1, "2");
    engine.setCellInput(sheetId, 2, 0, "Tea");
    engine.setCellInput(sheetId, 2, 1, "2");
    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 1 });
    const table = session.tables.createFromSelection({ name: "SalesData" });
    session.selection.setActiveCell({ row: 1, col: 0 });

    const model = session.removeDuplicates.getDialogReadModel();
    expect(model).toMatchObject({
      hasHeadersLocked: true,
      input: { columnIndexes: [0, 1], hasHeaders: true },
      sourceKind: "table",
    });
    expect(session.removeDuplicates.execute(model.command!)).toMatchObject({
      ok: true,
      removedRowCount: 1,
      uniqueRowCount: 1,
    });
    expect(engine.getTable(table!.id)?.range.end.row).toBe(1);
  });

  it("rechecks the current table size before executing a stale command", () => {
    const { engine, session, sheetId } = setup(501, 200);
    engine.setCellInput(sheetId, 0, 0, "duplicate");
    engine.setCellInput(sheetId, 1, 0, "duplicate");
    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 500, col: 199 },
    }, { hasHeaders: false });
    expect(table).not.toBeNull();
    session.selection.setActiveCell({ row: 0, col: 0 });
    expect(session.removeDuplicates.getReadModel()).toMatchObject({
      enabled: false,
      errorCode: "sourceTooLarge",
    });

    const historyLengthBefore = session.getState().undoStack.length;
    expect(session.removeDuplicates.execute({
      kind: "removeDuplicates",
      columnIndexes: [0],
      hasHeaders: false,
      source: { kind: "table", tableId: table!.id },
    })).toEqual({
      code: "sourceTooLarge",
      ok: false,
      removedRowCount: 0,
      uniqueRowCount: 0,
    });
    expect(session.getState().undoStack).toHaveLength(historyLengthBefore);
    expect(engine.getTable(table!.id)?.range.end).toEqual({ row: 500, col: 199 });
    expect(engine.getCellData(sheetId, 1, 0)?.input).toBe("duplicate");
  });

  it("expands a single active cell to its current region and rejects unsafe sources", () => {
    const { engine, session, sheetId } = setup();
    engine.setCellInput(sheetId, 0, 0, "Name");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    engine.setCellInput(sheetId, 2, 0, "Tea");
    session.selection.setActiveCell({ row: 1, col: 0 });
    const boundedCurrentRegion = vi.spyOn(engine, "getCurrentRegionWithinCellLimit");
    const unboundedCurrentRegion = vi.spyOn(engine, "getCurrentRegion");
    expect(session.removeDuplicates.getReadModel().sourceRangeLabel).toBe("A1:A3");
    expect(boundedCurrentRegion).toHaveBeenCalledWith(
      sheetId,
      { row: 1, col: 0 },
      100_000,
    );
    expect(unboundedCurrentRegion).not.toHaveBeenCalled();

    expect(engine.mergeRange(sheetId, {
      topLeft: { row: 1, col: 0 },
      bottomRight: { row: 1, col: 1 },
    }).ok).toBe(true);
    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 1 });
    expect(session.removeDuplicates.getReadModel()).toMatchObject({
      enabled: false,
      errorCode: "structuredRange",
    });

    engine.splitRange(sheetId, {
      topLeft: { row: 1, col: 0 },
      bottomRight: { row: 1, col: 1 },
    });
    session.selection.addRange({ row: 5, col: 5 });
    expect(session.removeDuplicates.getReadModel()).toMatchObject({
      enabled: false,
      errorCode: "invalidSelection",
    });
  });

  it("bounds source work and disables apply when no comparison column is selected", () => {
    const large = setup(501, 200);
    large.session.selection.setRange({ row: 0, col: 0 }, { row: 500, col: 199 });
    expect(large.session.removeDuplicates.getReadModel()).toMatchObject({
      enabled: false,
      errorCode: "sourceTooLarge",
    });

    const regular = setup();
    regular.engine.setCellInput(regular.sheetId, 0, 0, "Header");
    regular.engine.setCellInput(regular.sheetId, 1, 0, "Tea");
    regular.session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 0 });
    expect(regular.session.removeDuplicates.getDialogReadModel({
      columnIndexes: [],
    })).toMatchObject({
      canApply: false,
      command: null,
      errorCode: "noColumns",
    });
    expect(regular.session.removeDuplicates.getDialogReadModel({
      columnIndexes: [0],
      hasHeaders: true,
    }).errorCode).toBeNull();
    regular.session.selection.setActiveCell({ row: 0, col: 0 });
    regular.engine.setCellInput(regular.sheetId, 1, 0, "");
    expect(regular.session.removeDuplicates.getDialogReadModel({
      columnIndexes: [0],
      hasHeaders: true,
    })).toMatchObject({
      canApply: false,
      errorCode: "noDataRows",
    });
  });
});

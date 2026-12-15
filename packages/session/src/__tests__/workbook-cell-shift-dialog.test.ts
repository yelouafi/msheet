import {CalculationLimitError} from "@msheet/workbook-runtime";
import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookCellShiftDialogReadModel} from "../workbook-cell-shift-dialog";

it("selects shape-based defaults after preparation and describes the effective disjoint target", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  session.select("sheet-1", {activeCell: {row: 1, col: 1}, ranges: [{start: {row: 1, col: 1}, end: {row: 1, col: 3}}]});
  const before = getWorkbookCellShiftDialogReadModel(session.snapshot(), "insert");
  expect(before.options.map(option => option.id)).toEqual(["right", "down", "entireRow", "entireColumn"]);
  expect(before.preparation.status).toBe("unchecked");
  expect(before.defaultOptionId).toBe("entireRow");
  await session.requestCellShiftAvailability();
  expect(getWorkbookCellShiftDialogReadModel(session.snapshot(), "insert")).toMatchObject({rangeLabel: "B2:D2", defaultOptionId: "down"});
  expect(getWorkbookCellShiftDialogReadModel(session.snapshot(), "delete").defaultOptionId).toBe("up");
  session.select("sheet-1", {activeCell: {row: 5, col: 4}, ranges: [{start: {row: 1, col: 1}, end: {row: 1, col: 3}}, {start: {row: 5, col: 4}, end: {row: 5, col: 4}}]});
  await session.requestCellShiftAvailability();
  expect(getWorkbookCellShiftDialogReadModel(session.snapshot(), "delete")).toMatchObject({rangeLabel: "E6", defaultOptionId: "left"});
  session.beginEdit("draft");
  expect(getWorkbookCellShiftDialogReadModel(session.snapshot(), "insert").options).toHaveLength(4);
  expect(getWorkbookCellShiftDialogReadModel(session.snapshot(), "insert").options.every(option => !option.enabled)).toBe(true);
  expect(before.preparation.status).toBe("unchecked"); session.dispose();
});

it("dispatches whole-axis and cell-shift choices with exact undo", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.pasteText("Keep\tMove"); session.selectCell("sheet-1", {row: 0, col: 0});
  const before = session.snapshot().workbook.document();
  const insert = getWorkbookCellShiftDialogReadModel(session.snapshot(), "insert").options.find(option => option.id === "entireRow")!;
  expect(insert.enabled).toBe(true); expect((await session.execute(insert.command)).status).toBe("committed");
  expect(session.snapshot().workbook.cell("sheet-1", {row: 1, col: 1})?.input).toBe("Move");
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
  await session.requestCellShiftAvailability();
  const remove = getWorkbookCellShiftDialogReadModel(session.snapshot(), "delete").options.find(option => option.id === "left")!;
  expect(remove.enabled).toBe(true); expect((await session.execute(remove.command)).status).toBe("committed");
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("Move");
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before); session.dispose();
});

it("keeps all cell-dialog options disabled inside a generated PivotTable and restores them outside", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  try {
    await session.pasteText("Region\tSales\nEast\t20\nWest\t30");
    expect((await session.execute({kind: "pivot.createOnNewSheet", name: "Report", sheetName: "Report",
      source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["region", "sales"], refreshPolicy: "manual"},
      definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
    const report = session.snapshot().workbook.pivotReports()[0], before = session.snapshot().workbook.document(), history = session.snapshot().history;
    for (const range of [{start: {row: 1, col: 1}, end: {row: 1, col: 1}}, {start: {row: 2, col: 2}, end: {row: 0, col: 0}}]) {
      session.select(report.sheetId, {activeCell: range.start, ranges: [range]});
      for (const mode of ["insert", "delete"] as const) {
        const model = getWorkbookCellShiftDialogReadModel(session.snapshot(), mode);
        expect(model.options).toHaveLength(4);
        expect(model.enabled).toBe(false); expect(model.options.every(option => !option.enabled)).toBe(true);
        expect(model.preparation.canCheck).toBe(false);
      }
      await session.requestCellShiftAvailability();
      expect(getWorkbookCellShiftDialogReadModel(session.snapshot(), "insert").enabled).toBe(false);
    }
    session.goTo("E10"); await session.requestCellShiftAvailability();
    for (const mode of ["insert", "delete"] as const) {
      expect(getWorkbookCellShiftDialogReadModel(session.snapshot(), mode).options).toHaveLength(4);
      expect(getWorkbookCellShiftDialogReadModel(session.snapshot(), mode).options.every(option => option.enabled)).toBe(true);
    }
    // Disjoint operations use the active cell, not another selected report area.
    session.select(report.sheetId, {activeCell: {row: 9, col: 4}, ranges: [{start: {row: 0, col: 0}, end: {row: 1, col: 1}}, {start: {row: 9, col: 4}, end: {row: 9, col: 4}}]});
    await session.requestCellShiftAvailability(); expect(getWorkbookCellShiftDialogReadModel(session.snapshot(), "delete").enabled).toBe(true);
    expect(session.snapshot().workbook.document()).toEqual(before); expect(session.snapshot().history).toEqual(history);
  } finally {session.dispose();}
});

it("disables cell-dialog choices if report-range inspection exhausts its read budget", () => {
  const session = createWorkbookSession({}, () => {});
  try {
    const snapshot = session.snapshot(), limited = {...snapshot, workbook: {...snapshot.workbook,
      pivotReports: () => {throw new CalculationLimitError("maxMaterializedCells");}}};
    for (const mode of ["insert", "delete"] as const) {
      const model = getWorkbookCellShiftDialogReadModel(limited, mode);
      expect(model.enabled).toBe(false); expect(model.preparation.canCheck).toBe(false);
      expect(model.options).toHaveLength(4);
      expect(model.options.every(option => !option.enabled)).toBe(true);
    }
    expect(session.snapshot()).toBe(snapshot);
  } finally {session.dispose();}
});

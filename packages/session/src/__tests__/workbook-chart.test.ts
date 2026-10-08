import {expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookChartReadModel} from "../workbook-chart";
const sheetId = "sheet-1";
async function fixture() {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.pasteText("Month\tRevenue\nJan\t10\nFeb\t20");
  await session.execute({kind: "cells.format", sheetId, writes: [{row: 1, col: 1, format: {displayFormat: "0.00"}}]});
  await session.execute({kind: "chart.create", definition: {sheetId, name: "Revenue", zIndex: 1,
    anchor: {cell: {row: 1, col: 3}, offsetX: 5, offsetY: 7, width: 300, height: 200},
    chart: {source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, orientation: "columns"}}}});
  return session;
}
it("captures chart samples and their value format from one version", async () => {
  const session = await fixture(), before = session.snapshot(), read = getWorkbookChartReadModel(before, "object-1")!;
  expect(read.data?.series[0].points.map(point => point.y.numericValue)).toEqual([10, 20]);
  expect(read.valueDisplayFormat).toBe("0.00"); expect(getWorkbookChartReadModel(before, "object-1")).toBe(read);
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "30"}]});
  expect(getWorkbookChartReadModel(session.snapshot(), "object-1")?.data?.series[0].points[0].y.numericValue).toBe(30);
  expect(read.data?.series[0].points[0].y.numericValue).toBe(10);
  expect(getWorkbookChartReadModel(before, "missing")).toBeNull(); session.dispose();
});
it("keeps object selection transient and clears it for cell navigation, editing, deletion and sheet changes", async () => {
  const session = await fixture(), before = session.snapshot();
  expect(session.selectSheetObject("object-1")).toBe(true);
  expect(session.snapshot().selectedSheetObjectId).toBe("object-1");
  expect(session.snapshot().history).toEqual(before.history); expect(session.snapshot().workbook).toBe(before.workbook);
  session.select(sheetId, before.selection); expect(session.snapshot().selectedSheetObjectId).toBeNull();
  session.selectSheetObject("object-1"); session.beginEdit("draft"); expect(session.snapshot().selectedSheetObjectId).toBeNull();
  expect(session.selectSheetObject("object-1")).toBe(false); session.cancelEdit();
  session.selectSheetObject("object-1"); await session.execute({kind: "chart.delete", objectIds: ["object-1"]});
  expect(session.snapshot().selectedSheetObjectId).toBeNull(); await session.undo();
  session.selectSheetObject("object-1"); await session.createSheet("Other");
  expect(session.snapshot().selectedSheetObjectId).toBeNull(); expect(session.selectSheetObject("object-1")).toBe(false);
  session.dispose();
});
it("exposes deletion availability from object protection", async () => {
  const session = await fixture(), command = getWorkbookChartReadModel(session.snapshot(), "object-1")!.deleteCommand!;
  await session.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, editObjects: false}}});
  expect(getWorkbookChartReadModel(session.snapshot(), "object-1")?.deleteCommand).toBeNull();
  expect((await session.execute(command)).status).toBe("rejected");
  expect(session.snapshot().workbook.object("object-1")).toBeDefined(); session.dispose();
});
it("keeps a chart resource failure visible and preserves deletion as a recovery command", async () => {
  const session = createWorkbookSession({rows: 1000, cols: 10, calculationLimits: {maxCellReads: 50}}, () => {});
  expect((await session.execute({kind: "chart.create", definition: {sheetId, name: "Large source", zIndex: 1,
    anchor: {cell: {row: 0, col: 3}, offsetX: 0, offsetY: 0, width: 300, height: 200},
    chart: {source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 999, col: 1}}, orientation: "columns"}}}})).status).toBe("committed");
  const before = session.snapshot(), model = getWorkbookChartReadModel(before, "object-1")!;
  expect(model.readError).toBeTruthy(); expect(model.data).toBeNull(); expect(session.snapshot()).toBe(before);
  expect((await session.execute(model.deleteCommand!)).status).toBe("committed");
  expect(session.snapshot().workbook.object("object-1")).toBeUndefined(); session.dispose();
});

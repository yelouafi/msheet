import {expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookChartEditorReadModel} from "../workbook-chart-editor-read-model";
const sheetId = "sheet-1", objectId = "object-1";
async function fixture() {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.pasteText("Month\tSales\tCosts\nJan\t10\t5\nFeb\t20\t8");
  await session.execute({kind: "chart.create", definition: {sheetId, name: "Fallback title", zIndex: 0,
    anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200}, chart: {
      source: {kind: "range", sheetId, orientation: "columns", range: {start: {row: 0, col: 0}, end: {row: 2, col: 2}}}}}});
  expect(session.selectSheetObject(objectId)).toBe(true);
  return session;
}
it("composes owned editor data and executable type choices from the selected chart", async () => {
  const session = await fixture(), snapshot = session.snapshot(), before = snapshot.workbook.document();
  const model = getWorkbookChartEditorReadModel(snapshot)!;
  expect(model).toMatchObject({objectId, sheetId, enabled: true, readErrors: [], isPivotChart: false, categoryCount: 2, seriesCount: 2,
    presentation: {type: "column", title: "Fallback title", showLegend: true, showTitle: true, dataLabels: false}});
  expect(model.series.items.map(item => item.name)).toEqual(["Sales", "Costs"]);
  expect(getWorkbookChartEditorReadModel(snapshot, objectId)).toBe(model);
  expect(Object.isFrozen(model.presentation.axes)).toBe(true); expect(session.snapshot()).toBe(snapshot);
  const pie = model.chartTypes.find(choice => choice.type === "pie")!;
  expect((await session.execute(pie.command!)).status).toBe("committed");
  const after = getWorkbookChartEditorReadModel(session.snapshot())!;
  expect(after.presentation.type).toBe("pie"); expect(after.categories.items.map(item => item.name)).toEqual(["Jan", "Feb"]);
  expect(after.series.items).toHaveLength(2); expect(model.presentation.type).toBe("column");
  expect(await session.execute(pie.command!)).toMatchObject({status: "rejected", code: "staleRevision"});
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before); session.dispose();
});
it("retains explicit chart ownership during reference navigation and disables protected editing", async () => {
  const session = await fixture();
  await session.execute({kind: "sheet.create", name: "Other"}); session.activateSheet("sheet-2");
  expect(getWorkbookChartEditorReadModel(session.snapshot())).toBeNull();
  expect(getWorkbookChartEditorReadModel(session.snapshot(), objectId)).toMatchObject({sheetId, enabled: true});
  session.beginEdit("draft");
  expect(getWorkbookChartEditorReadModel(session.snapshot(), objectId)!.chartTypes).toHaveLength(8);
  expect(getWorkbookChartEditorReadModel(session.snapshot(), objectId)!.chartTypes.every(choice => choice.command === null)).toBe(true);
  session.cancelEdit();
  await session.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, editObjects: false}}});
  const protectedModel = getWorkbookChartEditorReadModel(session.snapshot(), objectId)!;
  expect(protectedModel).toMatchObject({enabled: false, source: {enabled: false}, series: {enabled: false}, sources: {enabled: false}});
  expect(protectedModel.chartTypes).toHaveLength(8);
  expect(protectedModel.chartTypes.every(choice => choice.command === null)).toBe(true);
  expect(getWorkbookChartEditorReadModel(session.snapshot(), "missing")).toBeNull(); session.dispose();
});
it("retains presentation controls when chart data exceeds read limits", async () => {
  const session = createWorkbookSession({rows: 1000, cols: 10, calculationLimits: {maxCellReads: 50}}, () => {});
  await session.execute({kind: "chart.create", definition: {sheetId, name: "Large", zIndex: 0,
    anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200}, chart: {type: "pie",
      source: {kind: "range", sheetId, orientation: "columns", range: {start: {row: 0, col: 0}, end: {row: 999, col: 2}}}}}});
  session.selectSheetObject(objectId);
  const snapshot = session.snapshot(), model = getWorkbookChartEditorReadModel(snapshot)!;
  expect(model.enabled).toBe(true); expect(model.readErrors).toHaveLength(1);
  expect(model.categoryCount).toBeNull(); expect(model.seriesCount).toBeNull();
  expect(model.series.enabled).toBe(false); expect(model.categories.enabled).toBe(false); expect(model.source.enabled).toBe(true);
  expect(model.presentation.title).toBe("Large"); expect(session.snapshot()).toBe(snapshot); session.dispose();
});

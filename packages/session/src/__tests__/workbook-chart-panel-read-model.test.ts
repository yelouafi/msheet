import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookChartPanelReadModel} from "../workbook-chart-panel-read-model";
const sheetId = "sheet-1", objectId = "object-1";
const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
async function fixture(bubble = false, locale?: string) {
  const session = createWorkbookSession({rows: 20, cols: 10, ...(locale ? {settings: {locale}} : {})}, () => {});
  await session.pasteText(bubble ? "1\t10\t100\n2\t20\t200\n3\t30\t300" : "Month\tSales\tCosts\nJan\t10\t5\nFeb\t20\t8\nMar\t30\t9");
  await session.execute({kind: "chart.create", definition: {sheetId, name: "Chart", zIndex: 0,
    anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200}, chart: {type: bubble ? "bubble" : "pie",
      source: {kind: "range", sheetId, orientation: "columns", ...(bubble ? {range: range(0, 0, 2, 2)} : {areas: [range(0, 0, 1, 2), range(3, 0, 3, 2)]})}}}});
  session.selectSheetObject(objectId); return session;
}
it("adapts complete immutable series and split references without a legacy engine or fabricated ranges", async () => {
  const session = await fixture(), snapshot = session.snapshot(), model = getWorkbookChartPanelReadModel(snapshot)!;
  expect(model).toMatchObject({chartType: "pie", sourceRange: null, sourceRangeText: "A1:C2,A4:C4", categoryCount: 2, seriesCount: 2,
    categoryItems: [{name: "Jan"}, {name: "Mar"}], sourceSheetId: sheetId, activeSheetId: sheetId, objectName: "Chart", sheetName: "Sheet1"});
  expect(model.series.map(series => [series.index, series.name, series.valuesRangeText, series.nameRangeText])).toEqual([
    [0, "Sales", "B2,B4", "B1"], [1, "Costs", "C2,C4", "C1"]]);
  expect(Object.isFrozen(model.customColors)).toBe(true);
  expect(getWorkbookChartPanelReadModel(snapshot, objectId)).toBe(model); expect(session.snapshot()).toBe(snapshot);
  await session.execute({kind: "session.setChartSeriesName", objectId, sheetId, expectedRevision: snapshot.workbook.revision, seriesIndex: 1,
    input: {kind: "text", text: "Manual"}});
  expect(getWorkbookChartPanelReadModel(session.snapshot())!.series[1]).toMatchObject({name: "Manual", nameMode: "text", nameOverride: "Manual"});
  expect(model.series[1].name).toBe("Costs"); session.dispose();
});
it("retains Bubble's durable index while exposing all role fields in one displayed row", async () => {
  const session = await fixture(true), model = getWorkbookChartPanelReadModel(session.snapshot())!;
  expect(model.series).toHaveLength(1);
  expect(model.series[0]).toMatchObject({index: 1, valuesRangeText: "B1:B3", xValuesRangeText: "A1:A3", bubbleSizeRangeText: "C1:C3"});
  expect(model.categoryCount).toBe(3); expect(model.seriesCount).toBe(1); session.dispose();
});
it("keeps category and named-source worksheet identities distinct from editor ownership", async () => {
  const session = await fixture(); await session.createSheet("Other");
  await session.execute({kind: "session.setChartCategorySource", objectId, sheetId, expectedRevision: session.snapshot().workbook.revision,
    source: {sheetId: "sheet-2", areas: [range(0, 0), range(2, 0)]}});
  await session.execute({kind: "name.setFormula", name: "AcrossSheets", sheetId, baseCell: {row: 0, col: 0},
    refersTo: "=('Sheet1'!$A$1:$B$2,'Other'!$A$1:$B$1)"});
  const model = getWorkbookChartPanelReadModel(session.snapshot(), objectId)!;
  expect(model).toMatchObject({activeSheetId: sheetId, categorySheetId: "sheet-2", categoryRange: null, categoryRangeText: "A1,A3"});
  expect(model.namedRangeSourceOptions[0]).toMatchObject({name: "AcrossSheets", sheetNames: ["Sheet1", "Other"]});
  expect(getWorkbookChartPanelReadModel(session.snapshot())).toBeNull(); session.dispose();
});
it("labels data-label number formats in the workbook's locale, like the pivot measure format", async () => {
  const english = await fixture(), french = await fixture(false, "fr-FR");
  expect(getWorkbookChartPanelReadModel(english.snapshot())!.numberFormatSettings).toMatchObject({currencySymbol: "$", decimalSeparator: ".", thousandsSeparator: ","});
  expect(getWorkbookChartPanelReadModel(french.snapshot())!.numberFormatSettings).toMatchObject({locale: "fr-FR", currencySymbol: "€", decimalSeparator: ","});
  english.dispose(); french.dispose();
});

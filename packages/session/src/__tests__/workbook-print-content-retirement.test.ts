import {afterEach, beforeEach, expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Print content must not load the legacy engine");});
vi.mock("../SpreadsheetSession", () => {throw Error("Print content must use the current session");});
import type {WorkbookCommand} from "@msheet/workbook-runtime";
import {createWorkbookSession, createWorkbookPivotInsertion, getWorkbookPrintReadModel, type WorkbookSession} from "../runtime";
let session: WorkbookSession;
const sheetId = "sheet-1";
const execute = async (command: WorkbookCommand) => expect((await session.execute(command)).status).toBe("committed");
const read = () => {const before = session.snapshot(); const model = getWorkbookPrintReadModel(before).sheets[0]; expect(session.snapshot()).toBe(before); return model;};
beforeEach(async () => {
  session = createWorkbookSession({rows: 30, cols: 12}, error => {throw error;});
  await execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Heading"}, {row: 3, col: 2, input: "25"}]});
});
afterEach(() => session.dispose());
it("omits hidden content from printing", async () => {
  await execute({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 3, hidden: true}]});
  expect(read().cells).toEqual([expect.objectContaining({row: 0, col: 0, text: "Heading"})]);
});
it("prints merge geometry, borders and resolved conditional cell formats", async () => {
  await execute({kind: "conditionalFormat.create", sheetId, definition: {
    ranges: [{start: {row: 3, col: 2}, end: {row: 3, col: 2}}],
    condition: {type: "cellValue", operator: "greaterThan", value: 20}, format: {bgColor: "#fef3c7", textColor: "#92400e", bold: true},
  }});
  await execute({kind: "cells.merge", sheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, mode: "all", coveredContent: "reject"});
  session.select(sheetId, {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 1, col: 1}}]});
  expect((await session.applyBorderPreset("outer")).status).toBe("committed");
  const sheet = read();
  expect(sheet.merges).toEqual({"0,0": {start: {row: 0, col: 0}, end: {row: 1, col: 1}}});
  expect(Object.keys(sheet.borderEdges).length).toBeGreaterThan(0);
  expect(sheet.cells).toContainEqual(expect.objectContaining({row: 3, col: 2, text: "25", format: expect.objectContaining({bgColor: "#fef3c7", textColor: "#92400e", bold: true})}));
});
it("prints color-scale fills and positive and negative data-bar facts", async () => {
  await execute({kind: "cells.write", sheetId, writes: [{row: 4, col: 2, input: "-10"}, {row: 5, col: 0, input: "50"}]});
  await execute({kind: "conditionalFormat.create", sheetId, definition: {ranges: [{start: {row: 3, col: 2}, end: {row: 4, col: 2}}],
    condition: {type: "dataBar", color: "#2563eb", negativeColor: "#dc2626", axisColor: "#111827", showValue: false}, format: {}}});
  await execute({kind: "conditionalFormat.create", sheetId, definition: {ranges: [{start: {row: 5, col: 0}, end: {row: 5, col: 0}}],
    condition: {type: "colorScale", minColor: "#fee2e2", maxColor: "#dcfce7"}, format: {}}});
  const {cells} = read();
  expect(cells).toContainEqual(expect.objectContaining({row: 5, col: 0, format: expect.objectContaining({bgColor: "#dcfce7"})}));
  expect(cells).toContainEqual(expect.objectContaining({row: 3, col: 2, text: "25", format: expect.objectContaining({dataBar: {
    color: "#2563eb", ratio: 1, axisRatio: 2 / 7, axisColor: "#111827", direction: "positive", showValue: false,
  }})}));
  expect(cells).toContainEqual(expect.objectContaining({row: 4, col: 2, text: "-10", format: expect.objectContaining({dataBar: expect.objectContaining({color: "#dc2626", direction: "negative"})})}));
});
it("includes durable tables in the automatic printable range", async () => {
  await execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "Amount"}, {row: 5, col: 0, input: "Tail"}]});
  await execute({kind: "table.create", sheetId, name: "PrintTable", start: {row: 0, col: 0}, end: {row: 5, col: 1}});
  const table = Object.values(session.snapshot().workbook.tables)[0], sheet = read();
  expect(sheet.regions).toEqual([{topLeft: {row: 0, col: 0}, bottomRight: {row: 5, col: 2}}]);
  expect(sheet.tables).toEqual([expect.objectContaining({id: table.id, name: "PrintTable", range: {start: {row: 0, col: 0}, end: {row: 5, col: 1}}})]);
});
it("materializes generated PivotTable cells and semantic styles for printing", async () => {
  await session.pasteText("Region\tUnits\tSales\nEast\t2\t20\nWest\t3\t30");
  session.select(sheetId, {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 2}}]});
  const insertion = createWorkbookPivotInsertion(session);
  try {expect((await insertion.submit({name: "Report", initialFieldPlacement: "automatic", destination: {kind: "newSheet", name: "Report"}})).status).toBe("committed");}
  finally {insertion.dispose();}
  const reportSheetId = session.snapshot().activeSheetId;
  const report = session.snapshot().workbook.pivotReports()[0], sheet = read();
  expect(sheet.sheetId).toBe(reportSheetId);
  expect(sheet.regions).toEqual([{topLeft: report.range!.start, bottomRight: report.range!.end}]);
  expect(sheet.cells).toContainEqual(expect.objectContaining({row: 0, col: 1, text: "Sum of Units", pivotTableStyle: expect.objectContaining({role: "measureHeader", styleId: "lightGreen"})}));
  expect(sheet.cells).toContainEqual(expect.objectContaining({row: 1, col: 0, text: "East", pivotTableStyle: expect.objectContaining({role: "rowMember"})}));
});
it("includes anchored charts and resolved chart samples in automatic print content", async () => {
  await session.pasteText("Month\tSales\nJan\t10\nFeb\t20");
  await execute({kind: "chart.create", definition: {sheetId, name: "Chart 1", zIndex: 1,
    anchor: {cell: {row: 8, col: 5}, offsetX: 0, offsetY: 0, width: 320, height: 200},
    chart: {type: "column", title: "Monthly Sales", source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, orientation: "columns"}}}});
  const chart = session.snapshot().workbook.objects(sheetId)[0], sheet = read();
  expect(sheet.regions).toEqual([{topLeft: {row: 0, col: 0}, bottomRight: {row: 8, col: 5}}]);
  expect(sheet.sheetObjects).toMatchObject([{object: {id: chart.id, name: "Chart 1", anchor: {cell: {row: 8, col: 5}}},
    chartData: {categories: [{index: 0, text: "Jan"}, {index: 1, text: "Feb"}], series: [{name: "Sales", points: [{index: 0, y: {numericValue: 10}}, {index: 1, y: {numericValue: 20}}]}]}}]);
});

it("composes collapsed row groups into the print read model", async () => {
  await execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "hidden detail"}, {row: 4, col: 0, input: "visible summary"}]});
  await execute({kind: "outline.create", sheetId, axis: "row", start: 1, end: 3, collapsed: true});
  const sheet = read();
  expect(sheet.hiddenRows).toMatchObject({1: true, 2: true, 3: true});
  expect(sheet.cells.map(cell => cell.text)).toContain("visible summary");
  expect(sheet.cells.map(cell => cell.text)).not.toContain("hidden detail");
});

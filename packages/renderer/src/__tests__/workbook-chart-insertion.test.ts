import {expect, it} from "vitest";
import {createWorkbookSession} from "@msheet/session";
import {createWorkbookChartInsertionViewModel} from "../workbook-chart-insertion";
import {createWorkbookGridFrame} from "../workbook-grid-frame";
it("places insertion beside the source and avoids existing objects in durable worksheet units", async () => {
  const session = createWorkbookSession({rows: 100, cols: 30}, () => {});
  await session.pasteText("Month\tSales\nJan\t10\nFeb\t20");
  const first = createWorkbookChartInsertionViewModel(session.snapshot());
  expect(first.command?.definition.anchor).toEqual({cell: {row: 0, col: 2}, offsetX: 16, offsetY: 12, width: 520, height: 340});
  await session.execute(first.command!);
  const next = createWorkbookChartInsertionViewModel(session.snapshot());
  await session.execute(next.command!);
  const objects = createWorkbookGridFrame(session.snapshot(), {width: 1500, height: 1200, scrollLeft: 0, scrollTop: 0}).charts.objects;
  expect(objects).toHaveLength(2); expect(objects[1].rect.top).toBeGreaterThanOrEqual(objects[0].rect.top + objects[0].rect.height);
  expect(objects[1].selected).toBe(true); session.dispose();
});

it("creates a managed PivotChart beside its report using semantic samples", async () => {
  const session = createWorkbookSession({rows: 100, cols: 30}, () => {}), sheetId = "sheet-1";
  await session.pasteText("Month\tSales\nJan\t10\nFeb\t20");
  await session.execute({kind: "pivot.create", name: "Revenue", sheetId, anchor: {row: 5, col: 5},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["month", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["month"], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}});
  const model = createWorkbookChartInsertionViewModel(session.snapshot(), "pivot-1");
  expect(model.command?.definition.chart).toMatchObject({pivotChart: true, source: {kind: "pivotTableResult", pivotTableId: "pivot-1"}});
  expect(model.command?.definition.anchor.cell).toEqual({row: 5, col: 7});
  expect(model.command?.definition.anchor).toMatchObject({width: 520, height: 340});
  await session.execute(model.command!);
  const chart = createWorkbookGridFrame(session.snapshot(), {width: 1600, height: 1200, scrollLeft: 0, scrollTop: 0}).charts.objects[0];
  expect(chart.chartViewModel?.series[0].values).toEqual([10, 20]);
  expect(chart.selected).toBe(true);
  expect(chart.pivotFields?.fields.map(field => field.label)).toEqual(["Month", "Sales"]);
  const snapshot = session.snapshot(), failed = {...snapshot, workbook: {...snapshot.workbook, pivotEditor: () => {throw new Error("Field read limit");}}};
  const failedChart = createWorkbookGridFrame(failed, {width: 1600, height: 1200, scrollLeft: 0, scrollTop: 0}).charts.objects[0];
  expect(failedChart.chartViewModel?.series[0].values).toEqual([10, 20]);
  expect(failedChart.pivotFieldsError).toBe("Field read limit");
  session.dispose();
});

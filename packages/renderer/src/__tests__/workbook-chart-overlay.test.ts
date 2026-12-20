import {expect, it, vi} from "vitest";
vi.mock("@msheet/session", () => {throw Error("Must use current session entry");});
import {createWorkbookSession} from "@msheet/session/runtime";
import {createWorkbookGridFrame} from "../workbook-grid-frame";
const sheetId = "sheet-1", viewport = {width: 800, height: 450, scrollLeft: 0, scrollTop: 0};
it("formats chart labels from source cells and axis ticks from the explicit axis format", async () => {
  const session = createWorkbookSession({rows: 10, cols: 8}, error => {throw error;});
  try {
    expect(await session.pasteText("Month\tRevenue\nJan\t1200\nFeb\t2400")).toMatchObject({status: "committed"});
    expect(await session.execute({kind: "cells.format", sheetId, writes: [1, 2].map(row => ({row, col: 1, format: {displayFormat: "#,##0.00"}}))})).toMatchObject({status: "committed"});
    expect((await session.execute({kind: "chart.create", definition: {sheetId, name: "Revenue", zIndex: 1,
      anchor: {cell: {row: 0, col: 3}, offsetX: 0, offsetY: 0, width: 320, height: 180},
      chart: {type: "column", axes: {primaryValue: {numberFormat: "$0"}},
        source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, orientation: "columns"}},
    }})).status).toBe("committed");
    const model = createWorkbookGridFrame(session.snapshot(), viewport).charts.objects[0].chartViewModel!;
    expect(model).toMatchObject({kind: "column", status: "ready", columnGroups: [{bars: [{value: 1200, dataLabelText: "1,200.00"}]}, {bars: [{value: 2400, dataLabelText: "2,400.00"}]}]});
    expect(model.valueAxis.ticks.map(tick => tick.label)).toContain("$0");
  } finally {session.dispose();}
});

it("places, zooms and culls chart objects before resolving samples, retaining old frames", async () => {
  const session = createWorkbookSession({rows: 100, cols: 30}, () => {});
  await session.pasteText("Month\tSales\nJan\t10\nFeb\t20");
  await session.execute({kind: "chart.create", definition: {sheetId, name: "Revenue", zIndex: 2,
    anchor: {cell: {row: 1, col: 3}, offsetX: 5, offsetY: 7, width: 300, height: 200},
    chart: {source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, orientation: "columns"}}}});
  const snapshot = session.snapshot(), chartData = vi.fn(snapshot.workbook.chartData);
  const observed = {...snapshot, workbook: {...snapshot.workbook, chartData}};
  expect(createWorkbookGridFrame(observed, {...viewport, scrollTop: 1000}).charts.objects).toHaveLength(0);
  expect(chartData).not.toHaveBeenCalled();
  const firstFrame = createWorkbookGridFrame(observed, viewport);
  expect(firstFrame.charts.objects).toHaveLength(1);
  const first = firstFrame.charts.objects[0];
  expect(first.rect).toEqual({left: 305, top: 31, width: 300, height: 200});
  expect(first.chartViewModel?.series[0].values).toEqual([10, 20]);
  expect(first.chartViewModel?.valueAxis.ticks.map(tick => tick.label)).toContain("0");
  expect(first.chartViewModel?.valueAxis.ticks.every(tick => Number.isFinite(Number(tick.label)))).toBe(true);
  expect(createWorkbookGridFrame(observed, viewport).charts.objects[0].chartViewModel?.series[0].values).toEqual([10, 20]);
  await session.execute({kind: "sheet.setZoom", sheetId, zoom: 200});
  const zoomedFrame = createWorkbookGridFrame(session.snapshot(), viewport);
  expect(zoomedFrame.charts.objects).toHaveLength(1);
  const zoomed = zoomedFrame.charts.objects[0];
  expect(zoomed.chartViewModel?.series).toHaveLength(1);
  expect(zoomed.chartViewModel?.series[0].values).toEqual([10, 20]);
  expect(zoomed.rect).toEqual({left: 610, top: 62, width: 600, height: 400}); expect(chartData).toHaveBeenCalledTimes(1);
  await session.execute({kind: "sheet.setZoom", sheetId: "sheet-1", zoom: 100});
  await session.execute({kind: "sheet.setFreeze", sheetId, rows: 2, cols: 4});
  const frozen = createWorkbookGridFrame(session.snapshot(), {...viewport, scrollLeft: 90, scrollTop: 80}).charts.objects[0];
  expect(frozen.rect).toEqual(first.rect);
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "99"}]});
  expect(createWorkbookGridFrame(session.snapshot(), viewport).charts.objects[0].chartViewModel?.series[0].values).toEqual([99, 20]);
  expect(first.chartViewModel?.series[0].values).toEqual([10, 20]);
  session.dispose();
});

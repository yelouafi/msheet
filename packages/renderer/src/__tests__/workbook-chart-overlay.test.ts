import {expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session";
import {createWorkbookGridFrame} from "../workbook-grid-frame";
const sheetId = "sheet-1", viewport = {width: 800, height: 450, scrollLeft: 0, scrollTop: 0};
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
  const first = createWorkbookGridFrame(observed, viewport).charts.objects[0];
  expect(first.rect).toEqual({left: 305, top: 31, width: 300, height: 200});
  expect(first.chartViewModel?.series[0].values).toEqual([10, 20]);
  expect(first.chartViewModel?.valueAxis.ticks.map(tick => tick.label)).toContain("0");
  expect(first.chartViewModel?.valueAxis.ticks.every(tick => Number.isFinite(Number(tick.label)))).toBe(true);
  const zoomed = createWorkbookGridFrame(observed, viewport, {zoom: 2}).charts.objects[0];
  expect(zoomed.rect).toEqual({left: 610, top: 62, width: 600, height: 400}); expect(chartData).toHaveBeenCalledTimes(1);
  await session.execute({kind: "sheet.setFreeze", sheetId, rows: 2, cols: 4});
  const frozen = createWorkbookGridFrame(session.snapshot(), {...viewport, scrollLeft: 90, scrollTop: 80}).charts.objects[0];
  expect(frozen.rect).toEqual(first.rect);
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "99"}]});
  expect(createWorkbookGridFrame(session.snapshot(), viewport).charts.objects[0].chartViewModel?.series[0].values).toEqual([99, 20]);
  expect(first.chartViewModel?.series[0].values).toEqual([10, 20]);
  session.dispose();
});

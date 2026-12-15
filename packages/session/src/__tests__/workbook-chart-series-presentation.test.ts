import {expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {createWorkbookSession} from "../workbook-session";
import type {WorkbookChartSeriesPresentationPatch} from "../workbook-chart-series-presentation";
const sheetId = "sheet-1", objectId = "object-1";
async function fixture(type: "pie" | "bubble" | "column" = "column") {
  const session = createWorkbookSession({rows: 30, cols: 20}, () => {});
  await session.pasteText(type === "bubble" ? "1\t10\t100\n2\t20\t200" : "Month\tSales\tCosts\nJan\t10\t5\nFeb\t20\t8");
  await session.execute({kind: "chart.create", definition: {sheetId, name: "Chart", zIndex: 4,
    anchor: {cell: {row: 0, col: 5}, offsetX: 5, offsetY: 8, width: 500, height: 300},
    chart: {type, title: "Keep", source: {kind: "range", sheetId, orientation: "columns",
      range: {start: {row: 0, col: 0}, end: {row: type === "bubble" ? 1 : 2, col: 2}}}}}});
  return session;
}
function command(session: ReturnType<typeof createWorkbookSession>, index: number, patch: WorkbookChartSeriesPresentationPatch) {
  return {kind: "session.patchChartSeriesPresentation" as const, sheetId, objectId, expectedRevision: session.snapshot().workbook.revision,
    target: {kind: "series" as const, index}, patch};
}
it("edits a hidden/unrepresented series without dropping siblings or source membership and restores exact history", async () => {
  const session = await fixture("pie");
  await session.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "column", writes: [{index: 2, hidden: true}]});
  const before = session.snapshot().workbook.document();
  const patch = {name: "Costs later", color: "#123456", style: {line: {width: 3}}};
  const pending = session.execute(command(session, 1, patch)); patch.style.line.width = 99;
  expect((await pending).status).toBe("committed");
  const object = session.snapshot().workbook.object(objectId)!;
  expect(object).toMatchObject({anchor: before.sheetObjects[objectId].anchor, name: "Chart", zIndex: 4,
    chart: {title: "Keep", series: [{sourceLine: {sheetId, range: {start: {row: 1, col: 1}, end: {row: 2, col: 1}}}}, {sourceLine: {sheetId, range: {start: {row: 1, col: 2}, end: {row: 2, col: 2}}}, name: "Costs later", color: "#123456", style: {line: {width: 3}}}]}});
  expect(object.kind === "chart" && object.chart?.source).toEqual(before.sheetObjects[objectId].kind === "chart" && before.sheetObjects[objectId].chart?.source);
  expect(session.snapshot().workbook.chartData(objectId)?.series).toHaveLength(1);
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before); session.dispose();
});
it("preserves implicit Bubble X/Y/size alignment while editing its Y presentation", async () => {
  const session = await fixture("bubble"), before = session.snapshot().workbook.chartData(objectId)!;
  expect((await session.execute(command(session, 1, {name: "Bubble", color: "#abcdef"}))).status).toBe("committed");
  const after = session.snapshot().workbook.chartData(objectId)!;
  expect(after.series).toHaveLength(1); expect(after.series[0]).toMatchObject({name: "Bubble", color: "#abcdef"});
  expect(after.series[0].points).toEqual(before.series[0].points);
  expect(session.snapshot().workbook.chartSeriesDefinitions(objectId)?.implicitBubblePresentationIndex).toBe(1);
  const version = session.snapshot().workbook;
  expect((await session.execute(command(session, 0, {name: "Not the logical series"}))).status).toBe("rejected");
  expect(session.snapshot().workbook).toBe(version); session.dispose();
});
it("normalizes combo axes, resets overrides, and rejects invalid/stale/protected edits atomically", async () => {
  const session = await fixture();
  expect((await session.execute(command(session, 0, {chartType: "scatter"}))).status).toBe("committed");
  expect(session.snapshot().workbook.chartSeriesDefinitions(objectId)?.series[0]).toMatchObject({chartType: "scatter", axisGroup: "secondary"});
  await session.execute(command(session, 0, {chartType: null, axisGroup: null}));
  expect(session.snapshot().workbook.chartSeriesDefinitions(objectId)?.series[0]).toEqual({sourceLine: {sheetId, range: {start: {row: 1, col: 1}, end: {row: 2, col: 1}}}});
  for (const patch of [{sourceIndex: 99}, {color: "not-color"}, {chartType: "bubble"}]) {
    const before = session.snapshot().workbook;
    expect((await session.execute(command(session, 0, patch as WorkbookChartSeriesPresentationPatch))).status).toBe("rejected");
    expect(session.snapshot().workbook).toBe(before);
  }
  const stale = command(session, 0, {name: "Stale"}); await session.execute(command(session, 1, {name: "Fresh"}));
  expect(await session.execute(stale)).toMatchObject({status: "rejected", code: "staleRevision"});
  const edit = command(session, 0, {name: "Editing"}); session.beginEdit("draft");
  expect(await session.execute(edit)).toMatchObject({status: "rejected", code: "editing"}); session.cancelEdit();
  await session.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, editObjects: false}}});
  const before = session.snapshot().workbook;
  expect((await session.execute(command(session, 0, {name: "Protected"}))).status).toBe("rejected");
  expect(session.snapshot().workbook).toBe(before); session.dispose();
});
it("binds PivotChart presentation to semantic series identity through report movement", async () => {
  const session = await fixture();
  await session.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 0, col: 8},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 2}}, fieldIds: ["month", "sales", "costs"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["month"], columnFieldIds: [], filters: [], measures: [{id: "sales", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"},
      {id: "costs", sourceFieldId: "costs", caption: "Costs", summarizeBy: "sum"}]}});
  await session.execute({kind: "chart.create", definition: {sheetId, name: "Pivot", zIndex: 5,
    anchor: {cell: {row: 5, col: 0}, offsetX: 0, offsetY: 0, width: 500, height: 300},
    chart: {pivotChart: true, source: {kind: "pivotTableResult", pivotTableId: "pivot-1", orientation: "columns"}}}});
  const key = session.snapshot().workbook.chartData("object-2")!.series[1].semanticKey!;
  const input = {...command(session, 0, {name: "Cost forecast", color: "#abcdef"}), objectId: "object-2", target: {kind: "pivot" as const, semanticKey: key}};
  const before = session.snapshot().workbook.document();
  expect((await session.execute(input)).status).toBe("committed");
  expect(session.snapshot().workbook.chartData("object-2")!.series.find(series => series.semanticKey === key)).toMatchObject({name: "Cost forecast", color: "#abcdef"});
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
  await session.execute({...input, expectedRevision: session.snapshot().workbook.revision});
  await session.execute({kind: "pivot.setPlacements", updates: [{pivotId: "pivot-1", sheetId, anchor: {row: 10, col: 8}}]});
  expect(session.snapshot().workbook.chartData("object-2")!.series.find(series => series.semanticKey === key)).toMatchObject({name: "Cost forecast", color: "#abcdef"});
  const version = session.snapshot().workbook;
  expect((await session.execute({kind: "session.removeChartSeries", sheetId, objectId: "object-2", expectedRevision: version.revision, seriesIndex: 0})).status).toBe("rejected");
  expect((await session.execute({...input, expectedRevision: version.revision, target: {kind: "pivot", semanticKey: "missing"}})).status).toBe("rejected");
  expect(session.snapshot().workbook).toBe(version); session.dispose();
});

it("merges independent style patches against current fields and clears only explicit resets", async () => {
  const session = await fixture();
  await session.execute(command(session, 0, {style: {fill: {color: "#ff8800", transparency: 0.35}, line: {width: 4}, marker: {fill: {color: "#abcdef"}, size: 12}}}));
  const before = session.snapshot().workbook.document();
  await session.execute(command(session, 0, {stylePatch: {line: {color: "#123456"}, marker: {line: {color: "#111111"}}}}));
  expect(session.snapshot().workbook.object(objectId)?.chart?.series?.[0]?.style).toEqual({
    fill: {color: "#ff8800", transparency: 0.35}, line: {width: 4, color: "#123456"},
    marker: {fill: {color: "#abcdef"}, size: 12, line: {color: "#111111"}},
  });
  const patched = session.snapshot().workbook.document();
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
  await session.redo(); expect(session.snapshot().workbook.document()).toEqual(patched);
  await session.execute(command(session, 0, {stylePatch: {fill: {color: undefined}}}));
  expect(session.snapshot().workbook.object(objectId)?.chart?.series?.[0]?.style?.fill).toEqual({transparency: 0.35});
  for (const stylePatch of [{unknown: 1}, {marker: {size: -1}}, {line: []}, null]) {
    const current = session.snapshot().workbook;
    expect((await session.execute(command(session, 0, {stylePatch} as unknown as WorkbookChartSeriesPresentationPatch))).status).toBe("rejected");
    expect(session.snapshot().workbook).toBe(current);
  }
  session.dispose();
});

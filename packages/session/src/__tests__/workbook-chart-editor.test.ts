import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {createWorkbookChartEditor} from "../workbook-chart-editor";
const sheetId = "sheet-1", objectId = "object-1";
async function fixture(bubble = false) {
  const session = createWorkbookSession({rows: 20, cols: 12}, () => {});
  await session.pasteText(bubble ? "1\t10\t100\n2\t20\t200" : "Month\tSales\tCosts\nJan\t10\t5\nFeb\t20\t8");
  await session.execute({kind: "chart.create", definition: {sheetId, name: "Chart", zIndex: 0,
    anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200}, chart: {type: bubble ? "bubble" : "column",
      source: {kind: "range", sheetId, orientation: "columns", range: {start: {row: 0, col: 0}, end: {row: bubble ? 1 : 2, col: 2}}}}}});
  return session;
}
it("binds presentation controls to revision-checked commands while retaining stable ports", async () => {
  const session = await fixture(), editor = createWorkbookChartEditor(session, objectId), commands = editor.commands;
  const before = session.snapshot().workbook.document(); editor.read();
  expect(await commands.setTitle(objectId, "Forecast")).toBe(true); editor.read();
  expect(await commands.updateLegend(objectId, {position: "bottom"})).toBe(true); editor.read();
  expect(await commands.updateAxis(objectId, "primaryValue", {minimum: 0, maximum: 100})).toBe(true); editor.read();
  expect(await commands.updateDisplayOptions(objectId, {showTitle: false, dataLabels: true})).toBe(true); editor.read();
  expect(await commands.updateDataLabels(objectId, {showValue: true})).toBe(true); editor.read();
  expect(await commands.updateDataOptions(objectId, {includeHiddenRows: false})).toBe(true); editor.read();
  expect(await commands.updateStyle(objectId, {palette: ["#123456"]})).toBe(true);
  expect(session.snapshot().workbook.object(objectId)).toMatchObject({chart: {title: "Forecast", showTitle: false, dataLabels: true,
    legend: {position: "bottom"}, axes: {primaryValue: {minimum: 0, maximum: 100}}, dataLabelOptions: {showValue: true},
    dataOptions: {includeHiddenRows: false}, style: {palette: ["#123456"]}, source: before.sheetObjects[objectId].chart?.source}});
  editor.read(); expect(editor.commands).toBe(commands); const references = editor.referenceCommands;
  editor.referenceCommands.highlight({objectId}); editor.read(); expect(editor.referenceCommands).toBe(references);
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 10, col: 0, input: "Change"}]});
  await expect(commands.setTitle(objectId, "Stale")).rejects.toThrow();
  expect(await commands.setTitle("wrong", "Wrong")).toBe(false);
  editor.dispose(); expect(session.snapshot().chartReference).toBeNull(); expect(await commands.setTitle(objectId, "Disposed")).toBe(false);
  session.dispose();
});
it("maps displayed Bubble series controls to the retained Y slot", async () => {
  const session = await fixture(true), editor = createWorkbookChartEditor(session, objectId); editor.read();
  expect(await editor.commands.setSeriesColor(objectId, 0, "#abcdef")).toBe(true); editor.read();
  expect(await editor.commands.setSeriesName(objectId, 0, {kind: "text", text: "Samples"})).toBe(true); editor.read();
  expect(await editor.commands.setSeriesStyle(objectId, 0, {line: {width: 2}})).toBe(true); editor.read();
  expect(session.snapshot().workbook.object(objectId)).toMatchObject({chart: {series: [{sourceIndex: 0},
    {sourceIndex: 1, name: "Samples", color: "#abcdef", style: {line: {width: 2}}}, {sourceIndex: 2}]}});
  expect(await editor.referenceCommands.submit({objectId, sheetId, text: "B1:B2", target: {kind: "values", seriesPosition: 0}})).toBe(true);
  expect(session.snapshot().workbook.chartData(objectId)!.series[0].points.map(point => point.x?.numericValue)).toEqual([1, 2]);
  editor.dispose(); session.dispose();
});
it("restores the active cell and the selected chart when a reference pick that visited another sheet ends", async () => {
  const session = await fixture();
  session.select(sheetId, {activeCell: {row: 2, col: 2}, ranges: [{start: {row: 0, col: 0}, end: {row: 3, col: 3}}]});
  session.selectSheetObject(objectId);
  const editor = createWorkbookChartEditor(session, objectId);
  expect(session.beginReferencePick({targetId: "chart-source", mode: "range", allowMultiple: true, sheetPolicy: "any", ownerSheetId: sheetId})).toBe(true);
  editor.read(); await session.createSheet("Other"); editor.read();
  expect(session.snapshot().activeSheetId).toBe("sheet-2");
  expect(editor.read()?.activeSheetId).toBe(sheetId);
  expect(session.cancelReferencePick()).toBe(true);
  expect(session.snapshot()).toMatchObject({activeSheetId: sheetId, selectedSheetObjectId: objectId, referencePick: null,
    selection: {activeCell: {row: 2, col: 2}, ranges: [{start: {row: 0, col: 0}, end: {row: 3, col: 3}}]}});
  session.selectSheetObject(null);
  expect(editor.commands.close()).toBe(true);
  editor.dispose();
  expect(editor.commands.close()).toBe(false); session.dispose();
});

it("serializes rapid independent style controls without losing fields and preserves exact history", async () => {
  const session = await fixture(), editor = createWorkbookChartEditor(session, objectId);
  editor.read(); const before = session.snapshot().workbook.document();
  const changes = [
    editor.commands.patchSeriesStyle(objectId, 0, {fill: {color: "#ff8800"}}),
    editor.commands.patchSeriesStyle(objectId, 0, {fill: {transparency: 0.35}}),
    editor.commands.patchSeriesStyle(objectId, 0, {line: {width: 4}}),
    editor.commands.patchSeriesStyle(objectId, 0, {line: {color: "#123456"}}),
  ];
  expect(await Promise.all(changes)).toEqual([true, true, true, true]);
  expect(session.snapshot().workbook.object(objectId)?.chart?.series?.[0]?.style).toEqual({fill: {color: "#ff8800", transparency: 0.35}, line: {width: 4, color: "#123456"}});
  const after = session.snapshot().workbook.document();
  for (let i = 0; i < 4; i++) await session.undo();
  expect(session.snapshot().workbook.document()).toEqual(before);
  for (let i = 0; i < 4; i++) await session.redo();
  expect(session.snapshot().workbook.document()).toEqual(after); editor.dispose(); session.dispose();
});

it("does not rebase queued editor changes across an external edit", async () => {
  const session = await fixture(), editor = createWorkbookChartEditor(session, objectId);
  let release!: () => void, measured!: () => void;
  const started = new Promise<void>(resolve => {measured = resolve;}), held = new Promise<void>(resolve => {release = resolve;});
  let firstMeasurement = true;
  session.attachRowHeightResolver(async () => {
    if (firstMeasurement) {firstMeasurement = false; measured(); await held;}
    return {updates: [], automaticRows: []};
  });
  editor.read();
  const first = editor.commands.patchSeriesStyle(objectId, 0, {fill: {color: "#ff8800"}});
  await started;
  const external = session.execute({kind: "cells.write", sheetId, writes: [{row: 10, col: 0, input: "external"}]});
  const next = editor.commands.patchSeriesStyle(objectId, 0, {line: {width: 4}});
  const rejected = expect(next).rejects.toThrow("workbook changed"); release();
  expect(await first).toBe(true); expect((await external).status).toBe("committed"); await rejected;
  expect(session.snapshot().workbook.object(objectId)?.chart?.series?.[0]?.style).toEqual({fill: {color: "#ff8800"}});
  editor.dispose(); session.dispose();
});

it("does not redirect a captured series style after an earlier queued series reorder", async () => {
  const session = await fixture(), editor = createWorkbookChartEditor(session, objectId); editor.read();
  const moved = editor.commands.moveSeries(objectId, 0, 1);
  const styled = editor.commands.patchSeriesStyle(objectId, 0, {fill: {color: "#abcdef"}});
  const rejected = expect(styled).rejects.toThrow("workbook changed");
  expect(await moved).toBe(true); await rejected;
  expect(session.snapshot().workbook.object(objectId)?.chart?.series).toEqual([{sourceLine: {sheetId, range: {start: {row: 1, col: 2}, end: {row: 2, col: 2}}}, color: "#34a853"}, {sourceLine: {sheetId, range: {start: {row: 1, col: 1}, end: {row: 2, col: 1}}}, color: "#4285f4"}]);
  editor.dispose(); session.dispose();
});

it("does not publish a captured chart draft when disposed before queued dispatch", async () => {
  const session = await fixture(), editor = createWorkbookChartEditor(session, objectId);
  try {
    editor.read();
    const before = session.snapshot();
    const pending = editor.commands.setTitle(objectId, "Canceled draft");
    editor.dispose();
    expect(await pending).toBe(false);
    expect(session.snapshot().workbook).toBe(before.workbook);
    expect(session.snapshot().history).toEqual({undoDepth: 2, redoDepth: 0});
    expect(session.snapshot().workbook.object(objectId)?.chart?.title).toBeUndefined();
    expect(session.snapshot().workbook.objects(sheetId)).toHaveLength(1);
  } finally {editor.dispose(); session.dispose();}
});

it("keeps sequential awaited presentation drafts on the displayed chart revision", async () => {
  const session = await fixture(), editor = createWorkbookChartEditor(session, objectId);
  try {
    editor.read();
    expect(await editor.commands.setSeriesColor(objectId, 0, "#111111")).toBe(true);
    expect(await editor.commands.setSeriesColor(objectId, 1, "#222222")).toBe(true);
    const series = session.snapshot().workbook.object(objectId)?.chart?.series;
    expect(series).toHaveLength(2);
    expect(series?.map(item => item.color)).toEqual(["#111111", "#222222"]);
    expect(session.snapshot().history).toEqual({undoDepth: 4, redoDepth: 0});
  } finally {editor.dispose(); session.dispose();}
});

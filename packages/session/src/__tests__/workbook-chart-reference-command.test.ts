import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {prepareWorkbookChartReferenceCommand, type WorkbookChartReferenceDraft} from "../workbook-chart-reference-command";
const sheetId = "sheet-1", objectId = "object-1";
const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
async function fixture(bubble = false) {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.pasteText(bubble ? "1\t10\t100\n2\t20\t200\n3\t30\t300" : "Month\tSales\nJan\t10\nFeb\t20\nMar\t30");
  await session.execute({kind: "chart.create", definition: {sheetId, name: "Chart", zIndex: 0,
    anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200}, chart: {type: bubble ? "bubble" : "column",
      source: {kind: "range", sheetId, orientation: "columns", range: bubble ? range(0, 0, 2, 2) : range(0, 0, 3, 1)}}}});
  return session;
}
function prepare(session: ReturnType<typeof createWorkbookSession>, target: WorkbookChartReferenceDraft["target"], text: string) {
  return prepareWorkbookChartReferenceCommand(session.snapshot(), {objectId, sheetId, target, text});
}
it("captures exact source areas and a revision-bound command without publishing", async () => {
  const session = await fixture(), before = session.snapshot(), document = before.workbook.document();
  const draft: WorkbookChartReferenceDraft = {objectId, sheetId, target: {kind: "source"}, text: "A1:B2,A4:B4"};
  const prepared = prepareWorkbookChartReferenceCommand(before, draft);
  expect(prepared).toMatchObject({ok: true, command: {kind: "session.setChartSource", expectedRevision: before.workbook.revision,
    source: {kind: "range", sheetId, orientation: "columns", areas: [range(0, 0, 1, 1), range(3, 0, 3, 1)]}}});
  expect(session.snapshot()).toBe(before);
  if (!prepared.ok) throw Error("Expected command");
  expect((await session.execute(prepared.command)).status).toBe("committed");
  expect(session.snapshot().workbook.chartData(objectId)!.series[0].points.map(point => point.y.numericValue)).toEqual([10, 30]);
  expect(await session.execute(prepared.command)).toMatchObject({status: "rejected", code: "staleRevision"});
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(document); session.dispose();
});
it("maps the displayed Bubble position to its durable Y slot and retains auxiliary roles", async () => {
  const session = await fixture(true), before = session.snapshot().workbook.document();
  const command = prepare(session, {kind: "values", seriesPosition: 0}, "B1,B3");
  expect(command).toMatchObject({ok: true, command: {kind: "session.setChartSeriesRange", seriesIndex: 1,
    source: {sheetId, areas: [range(0, 1), range(2, 1)]}}});
  if (!command.ok) throw Error("Expected command");
  expect((await session.execute(command.command)).status).toBe("committed");
  expect(session.snapshot().workbook.object(objectId)).toMatchObject({chart: {series: [{
    valuesSource: {sheetId, areas: [range(0, 1), range(2, 1)]}, xValuesSource: {sheetId, range: range(0, 0, 2, 0)},
    bubbleSizeSource: {sheetId, range: range(0, 2, 2, 2)}}]}});
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before); session.dispose();
});
it("rejects invalid cell/vector drafts, supports explicit resets and guards editing", async () => {
  const session = await fixture();
  expect(prepare(session, {kind: "nameCell", seriesPosition: 0}, "A1:B2")).toEqual({ok: false, code: "expectedCell"});
  expect(prepare(session, {kind: "values", seriesPosition: 0}, "A1:B2")).toEqual({ok: false, code: "expectedVector"});
  expect(prepare(session, {kind: "values", seriesPosition: 99}, "A1")).toEqual({ok: false, code: "unavailable"});
  expect(prepare(session, {kind: "category"}, "")).toMatchObject({ok: true, command: {kind: "session.setChartCategorySource", source: null}});
  expect(prepare(session, {kind: "xValues", seriesPosition: 0}, "")).toMatchObject({ok: true, command: {kind: "session.setChartSeriesRange", source: null}});
  const command = prepare(session, {kind: "nameCell", seriesPosition: 0}, "A2");
  expect(command).toMatchObject({ok: true, command: {kind: "session.setChartSeriesName", input: {kind: "cell", source: {sheetId, cell: {row: 1, col: 0}}}}});
  if (!command.ok) throw Error("Expected command");
  session.beginEdit("draft");
  expect(prepare(session, {kind: "source"}, "A1:B2")).toEqual({ok: false, code: "unavailable"});
  expect(await session.execute(command.command)).toMatchObject({status: "rejected", code: "editing"}); session.dispose();
});
it("adds an explicit series while retaining only supported draft options", async () => {
  const session = await fixture();
  const extraOptions = {name: "Added", color: "#abcdef", objectId: "wrong", source: null};
  const prepared = prepareWorkbookChartReferenceCommand(session.snapshot(), {objectId, sheetId, target: {kind: "values", seriesPosition: "new"},
    text: "B2,B4", newSeries: extraOptions});
  expect(prepared).toMatchObject({ok: true, command: {kind: "session.addChartSeries", objectId, name: "Added", color: "#abcdef",
    source: {sheetId, areas: [range(1, 1), range(3, 1)]}}});
  if (!prepared.ok) throw Error("Expected command");
  expect((await session.execute(prepared.command)).status).toBe("committed"); session.dispose();
});
it("clears existing Bubble Y through a blank draft while retaining other roles and exact history", async () => {
  const session = await fixture(true);
  try {
    const before = session.snapshot().workbook.document();
    const prepared = prepare(session, {kind: "values", seriesPosition: 0}, "  ");
    expect(prepared).toMatchObject({ok: true, command: {kind: "session.setChartSeriesRange", seriesIndex: 1, role: "values", source: null}});
    if (!prepared.ok) throw Error("Expected clear command");
    expect(await session.execute(prepared.command)).toMatchObject({status: "committed"});
    const series = session.snapshot().workbook.object(objectId)?.chart?.series;
    expect(series).toHaveLength(1);
    expect(series?.[0]?.valuesSource).toBeUndefined();
    expect(series?.[0]?.sourceIndex).toBeUndefined();
    expect(series?.[0]).toMatchObject({xValuesSource: {sheetId, range: range(0, 0, 2, 0)}, bubbleSizeSource: {sheetId, range: range(0, 2, 2, 2)}});
    const after = session.snapshot().workbook.document();
    expect(prepare(session, {kind: "values", seriesPosition: "new"}, "")).toMatchObject({ok: false});
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
  } finally {session.dispose();}
});
it("rejects blank ordinary Y drafts and direct clears without publishing history", async () => {
  const session = await fixture();
  try {
    const before = session.snapshot();
    expect(prepare(session, {kind: "values", seriesPosition: 0}, "")).toMatchObject({ok: false});
    expect(await session.execute({kind: "session.setChartSeriesRange", objectId, sheetId, expectedRevision: before.workbook.revision, seriesIndex: 0, role: "values", source: null})).toMatchObject({status: "rejected"});
    expect(session.snapshot()).toBe(before);
  } finally {session.dispose();}
});

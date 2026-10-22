import {describe, expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {createWorkbookChartEditor} from "../workbook-chart-editor";
import {getWorkbookChartSeriesReadModel} from "../workbook-chart-series-read-model";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";

// Live chart panel fields commit whenever their text differs (docs/ui-shell.md, "Apply semantics"); the session decides
// that an unchanged value is a no-op. Every editor command wrapper a panel control commits through must add no history
// entry and change nothing when it repeats the current value.
const sheetId = "sheet-1", objectId = "object-1";
type Editor = ReturnType<typeof createWorkbookChartEditor>;
type Commands = Editor["commands"];

async function fixture(type: "column" | "pie" = "column") {
  const session = createWorkbookSession({rows: 20, cols: 12}, () => {});
  await session.pasteText("Month\tSales\tCosts\tUnits\nJan\t10\t5\t1\nFeb\t20\t8\t2\nName\tLabel");
  await session.execute({kind: "chart.create", definition: {sheetId, name: "Chart", zIndex: 0,
    anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200}, chart: {type,
      source: {kind: "range", sheetId, orientation: "columns", range: {start: {row: 0, col: 0}, end: {row: 2, col: type === "pie" ? 1 : 2}}}}}});
  const editor = createWorkbookChartEditor(session, objectId);
  editor.read();
  return {session, editor};
}

const cases: readonly [name: string, run: (commands: Commands) => boolean | Promise<boolean>][] = [
  ["setTitle", c => c.setTitle(objectId, "Forecast")],
  ["setLegendVisible", c => c.setLegendVisible(objectId, false)],
  ["updateLegend", c => c.updateLegend(objectId, {position: "bottom", overlay: true})],
  ["updateAxis value", c => c.updateAxis(objectId, "primaryValue", {minimum: 0, maximum: 40, numberFormat: "0.0", crossesAt: 5})],
  ["updateAxis category", c => c.updateAxis(objectId, "primaryCategory", {labelRotation: 45, reverse: true})],
  ["updateAxis secondary category", c => c.updateAxis(objectId, "secondaryCategory", {position: "top"})],
  ["updateStyle", c => c.updateStyle(objectId, {palette: ["#264653", "#2a9d8f"]})],
  ["updateDataLabels", c => c.updateDataLabels(objectId, {separator: "; ", numberFormat: "0%", position: "center", showSeriesName: true})],
  ["updateDataOptions", c => c.updateDataOptions(objectId, {blankCellMode: "zero", includeHiddenRows: false})],
  ["updateDisplayOptions", c => c.updateDisplayOptions(objectId, {showGridlines: false, dataLabels: true})],
  ["setType", c => c.setType(objectId, "line")],
  ["setSourceOrientation", c => c.setSourceOrientation(objectId, "rows")],
  ["setSourceRange", c => c.setSourceRange(objectId, {start: {row: 0, col: 0}, end: {row: 2, col: 1}})],
  ["setCategorySource", c => c.setCategorySource(objectId, {sheetId, range: {start: {row: 1, col: 0}, end: {row: 2, col: 0}}})],
  ["setSeriesColor", c => c.setSeriesColor(objectId, 0, "#ff8800")],
  ["patchSeriesStyle", c => c.patchSeriesStyle(objectId, 0, {line: {width: 3}, fill: {transparency: 0.25}})],
  ["setSeriesStyle", c => c.setSeriesStyle(objectId, 0, {marker: {size: 6}})],
  ["setSeriesType", c => c.setSeriesType(objectId, 0, "line")],
  ["setSeriesAxisGroup", c => c.setSeriesAxisGroup(objectId, 1, "secondary")],
  ["setSeriesName text", c => c.setSeriesName(objectId, 0, {kind: "text", text: "Revenue"})],
  ["setSeriesName cell", c => c.setSeriesName(objectId, 0, {kind: "cell", source: {sheetId, cell: {row: 3, col: 1}}})],
  ["setSeriesRange", c => c.setSeriesRange(objectId, 0, "xValues", {sheetId, range: {start: {row: 1, col: 2}, end: {row: 2, col: 2}}})],
  ["rememberCustomColor", c => c.rememberCustomColor("#123456")],
];

it.each(cases)("%s repeated with the current value adds no history entry", async (_name, run) => {
  const {session, editor} = await fixture();
  expect(await run(editor.commands)).toBe(true);
  editor.read();
  const before = session.snapshot();
  await run(editor.commands);
  const after = session.snapshot();
  expect(after.history.undoDepth).toBe(before.history.undoDepth);
  expect(after.workbook.document()).toEqual(before.workbook.document());
  editor.dispose(); session.dispose();
});

// A fresh range chart has implicit series (no `series` array): the automatic values are its current state.
it.each([
  ["setSeriesName automatic", (c: Commands) => c.setSeriesName(objectId, 0, {kind: "automatic"})],
  ["setCategorySource automatic", (c: Commands) => c.setCategorySource(objectId, undefined)],
  ["setSeriesType inherited", (c: Commands) => c.setSeriesType(objectId, 0, undefined)],
] as const)("%s on a fresh chart adds no history entry", async (_name, run) => {
  const {session, editor} = await fixture();
  const before = session.snapshot();
  await run(editor.commands);
  expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth);
  expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  editor.dispose(); session.dispose();
});

it("a pie slice color and a source reference repeated with the current value add no history entry", async () => {
  const {session, editor} = await fixture("pie");
  expect(await editor.commands.setCategoryColor(objectId, 1, "#00aa00")).toBe(true);
  editor.read();
  const before = session.snapshot();
  await editor.commands.setCategoryColor(objectId, 1, "#00aa00");
  editor.read();
  await editor.referenceCommands.submit({objectId, sheetId, text: "A1:B3", target: {kind: "source"}});
  expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth);
  expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  editor.dispose(); session.dispose();
});

it("resolves an equivalent source reference as unchanged and rejects an unusable one", async () => {
  const {session, editor} = await fixture();
  const before = session.snapshot();
  expect(await editor.referenceCommands.submit({objectId, sheetId, text: "$A$1:$C$3", target: {kind: "source"}})).toBe(false);
  await expect(editor.referenceCommands.submit({objectId, sheetId, text: "A1,,A4", target: {kind: "source"}})).rejects.toThrow("Invalid chart reference");
  expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth);
  expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  editor.dispose(); session.dispose();
});

it("an automatic series name repeated after reverting to automatic adds no history entry", async () => {
  const {session, editor} = await fixture();
  expect(await editor.commands.setSeriesName(objectId, 0, {kind: "text", text: "Revenue"})).toBe(true); editor.read();
  expect(await editor.commands.setSeriesName(objectId, 0, {kind: "automatic"})).toBe(true); editor.read();
  const before = session.snapshot();
  expect(await editor.commands.setSeriesName(objectId, 0, {kind: "automatic"})).toBe(false);
  expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth);
  expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  editor.dispose(); session.dispose();
});

// Materializing implicit series is a side effect of a real edit, never the edit itself.
const seriesOf = (session: Session) => session.snapshot().workbook.object(objectId)?.chart?.series;
type Session = ReturnType<typeof createWorkbookSession>;
const noOps: readonly [name: string, run: (editor: Editor, session: Session) => boolean | Promise<boolean>][] = [
  ["automatic name", editor => editor.commands.setSeriesName(objectId, 0, {kind: "automatic"})],
  ["inherited series type", editor => editor.commands.setSeriesType(objectId, 0, undefined)],
  ["reset series presentation", async (_editor, session) => {
    const command = getWorkbookChartSeriesReadModel(session.snapshot(), objectId)!.items[0].resetPresentationCommand!;
    return (await session.execute(command)).status === "committed";
  }],
];

describe.each(noOps)("no-op %s on a fresh chart", (_name, noOp) => {
  async function noOpFixture() {
    const {session, editor} = await fixture();
    const original = session.snapshot();
    expect(await noOp(editor, session)).toBe(false);
    editor.read();
    return {session, editor, original};
  }

  it("keeps the series implicit and the history unchanged", async () => {
    const {session, editor, original} = await noOpFixture();
    expect(seriesOf(session)).toBeUndefined();
    expect(session.snapshot().history.undoDepth).toBe(original.history.undoDepth);
    expect(session.snapshot().workbook.document()).toEqual(original.workbook.document());
    editor.dispose(); session.dispose();
  });

  it("leaves series colors following a later palette change", async () => {
    const {session, editor} = await noOpFixture();
    expect(await editor.commands.updateStyle(objectId, {palette: ["#111111", "#222222", "#333333"]})).toBe(true);
    expect(getWorkbookChartSeriesReadModel(session.snapshot(), objectId)!.items.map(item => item.color)).toEqual(["#111111", "#222222"]);
    editor.dispose(); session.dispose();
  });

  it("lets a column inserted inside the source add a series, which a real rename prevents", async () => {
    const {session, editor} = await noOpFixture();
    const insert = {kind: "sheet.spliceAxis", sheetId, axis: "column", operation: "insert", index: 2, count: 1} as const;
    expect((await session.execute(insert)).status).toBe("committed");
    expect(getWorkbookChartSeriesReadModel(session.snapshot(), objectId)!.items.map(item => item.name)).toEqual(["Sales", "Series 2", "Costs"]);
    editor.dispose(); session.dispose();
    const renamed = await fixture();
    expect(await renamed.editor.commands.setSeriesName(objectId, 0, {kind: "text", text: "Revenue"})).toBe(true);
    expect((await renamed.session.execute(insert)).status).toBe("committed");
    expect(getWorkbookChartSeriesReadModel(renamed.session.snapshot(), objectId)!.items.map(item => item.name)).toEqual(["Revenue", "Costs"]);
    renamed.editor.dispose(); renamed.session.dispose();
  });

  it("is skipped by undo: a real edit after it undoes back to the original document", async () => {
    const {session, editor, original} = await noOpFixture();
    expect(await editor.commands.setTitle(objectId, "Forecast")).toBe(true);
    expect(session.snapshot().history.undoDepth).toBe(original.history.undoDepth + 1);
    await session.undo();
    expect(session.snapshot().history.undoDepth).toBe(original.history.undoDepth);
    expect(session.snapshot().workbook.document()).toEqual(original.workbook.document());
    editor.dispose(); session.dispose();
  });

  it("saves and reloads natively without series", async () => {
    const {session, editor} = await noOpFixture();
    const adapter = new RuntimeMsheetFormatAdapter({});
    const saved = await adapter.export(session.snapshot().workbook.document());
    const reloaded = await adapter.import(saved.bytes);
    expect(reloaded.document.sheetObjects[objectId]?.chart?.series).toBeUndefined();
    expect(reloaded.document.sheetObjects[objectId]?.chart?.source).toEqual({kind: "range", sheetId, orientation: "columns",
      range: {start: {row: 0, col: 0}, end: {row: 2, col: 2}}});
    editor.dispose(); session.dispose();
  });
});

it.each([
  ["name", (c: Commands) => c.setSeriesName(objectId, 0, {kind: "text", text: "Revenue"}),
    [{sourceLine: {sheetId, range: {start: {row: 1, col: 1}, end: {row: 2, col: 1}}}, color: "#4285f4", name: "Revenue"}, {sourceLine: {sheetId, range: {start: {row: 1, col: 2}, end: {row: 2, col: 2}}}, color: "#34a853"}]],
  ["type", (c: Commands) => c.setSeriesType(objectId, 0, "line"), [{sourceLine: {sheetId, range: {start: {row: 1, col: 1}, end: {row: 2, col: 1}}}, chartType: "line"}, {sourceLine: {sheetId, range: {start: {row: 1, col: 2}, end: {row: 2, col: 2}}}}]],
  ["color", (c: Commands) => c.setSeriesColor(objectId, 0, "#ff8800"), [{sourceLine: {sheetId, range: {start: {row: 1, col: 1}, end: {row: 2, col: 1}}}, color: "#ff8800"}, {sourceLine: {sheetId, range: {start: {row: 1, col: 2}, end: {row: 2, col: 2}}}}]],
] as const)("a real series %s change materializes explicit series in one undoable step", async (_name, run, expected) => {
  const {session, editor} = await fixture();
  const original = session.snapshot();
  expect(await run(editor.commands)).toBe(true);
  expect(seriesOf(session)).toEqual(expected);
  expect(session.snapshot().history.undoDepth).toBe(original.history.undoDepth + 1);
  await session.undo();
  expect(seriesOf(session)).toBeUndefined();
  expect(session.snapshot().workbook.document()).toEqual(original.workbook.document());
  editor.dispose(); session.dispose();
});

it("a clear-only reset of a Pivot series without a presentation entry adds no entry and no history", async () => {
  const {session, editor} = await fixture();
  await session.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 0, col: 8},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 2}}, fieldIds: ["month", "sales", "costs"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["month"], columnFieldIds: [], filters: [], measures: [
      {id: "sales", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"},
      {id: "costs", sourceFieldId: "costs", caption: "Costs", summarizeBy: "sum"}]}});
  expect((await session.execute({kind: "chart.update", objectId, definition: {sheetId, name: "Pivot", zIndex: 0,
    anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200},
    chart: {pivotChart: true, source: {kind: "pivotTableResult", pivotTableId: "pivot-1", orientation: "columns"}}}})).status).toBe("committed");
  const before = session.snapshot(), model = getWorkbookChartSeriesReadModel(before, objectId)!;
  expect(model.items).toHaveLength(2);
  expect((await session.execute(model.items[1].resetPresentationCommand!)).status).toBe("unchanged");
  editor.read();
  expect(await editor.commands.setSeriesType(objectId, 0, undefined)).toBe(false);
  expect(seriesOf(session)).toBeUndefined();
  expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth);
  expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  editor.dispose(); session.dispose();
});

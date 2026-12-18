import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession, getWorkbookCellTextReadModel, loadWorkbookSession, type WorkbookSession} from "@msheet/session/runtime";
import type {CellFormat, CellTextRun} from "@msheet/core/types";
import {createWorkbookRowHeightResolver, type WorkbookTextMeasurementViewModel} from "../workbook-row-height-resolver";
import {createWorkbookHeaderAutoFitResolver} from "../workbook-header-auto-fit";
import {createWorkbookGridWindowInput} from "../workbook-grid-window";
import {buildWorkbookCanvasCells} from "../workbook-canvas-cell-source";
import {getCanvasCellPaintedTextLayout} from "../sheet-canvas-cell-paint";
import {createSheetCanvasPaintCaches} from "../sheet-canvas";
import {CanvasRasterFake} from "./canvas-raster-fake";

const sheetId = "sheet-1", point = {row: 0, col: 0}, range = {start: point, end: point};
const sessions: WorkbookSession[] = [];
afterEach(() => {for (const session of sessions.splice(0)) session.dispose();});
async function fixture(runs: readonly CellTextRun[], format?: CellFormat) {
  const seed = createWorkbookSession({rows: 20, cols: 4}, () => {});
  const text = runs.map(run => run.text).join("");
  await seed.execute({kind: "cells.write", sheetId, writes: [{...point, input: text}]});
  const document = JSON.parse(JSON.stringify(seed.snapshot().workbook.document())); seed.dispose();
  document.sheets[sheetId].cells = [{...point, data: {content: {kind: "literal", input: text, value: text, source: {kind: "text"}, runs}, ...(format ? {format} : {})}}];
  const loaded = loadWorkbookSession(document, {resultAgreement: "strict"}, error => {throw error;});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  sessions.push(loaded.session); return loaded.session;
}
const noMeasure = () => {throw Error("Non-wrapped rich height needs no host");};
it("grows a default-format rich cell after a session copy and shrinks through Clear Formats and undo", async () => {
  const session = await fixture([{text: "a", font: {fontSize: 20}}, {text: "b"}]);
  session.attachRowHeightResolver(createWorkbookRowHeightResolver({measureText: noMeasure, yieldExecution: async () => {}}));
  expect((await session.execute({kind: "range.copy", sourceSheetId: sheetId, sourceRange: range, targetSheetId: sheetId, targetStart: {row: 1, col: 0}})).status).toBe("committed");
  expect(session.snapshot().workbook.sheet(sheetId).rowHeights).toEqual({0: 35, 1: 35});
  expect(session.snapshot().workbook.document().results.automaticRows).toEqual([
    {sheetId, row: 0, baseSize: null, size: 35}, {sheetId, row: 1, baseSize: null, size: 35},
  ]);
  expect((await session.execute({kind: "cells.clearFormatting", sheetId, ranges: [range]})).status).toBe("committed");
  expect(session.snapshot().workbook.cell(sheetId, point)?.richText).toBeUndefined();
  expect(session.snapshot().workbook.sheet(sheetId).rowHeights).toEqual({1: 35});
  expect(session.snapshot().workbook.document().results.automaticRows).toEqual([{sheetId, row: 1, baseSize: null, size: 35}]);
  await session.undo(); expect(session.snapshot().workbook.sheet(sheetId).rowHeights).toEqual({0: 35, 1: 35});
  await session.undo(); expect(session.snapshot().workbook.sheet(sheetId).rowHeights).toEqual({0: 35});
  expect(session.snapshot().workbook.document().results.automaticRows).toEqual([{sheetId, row: 0, baseSize: null, size: 35}]);
});
it("sums explicit rich line maxima exactly like canvas, including an empty line", async () => {
  const session = await fixture([{text: "a", font: {fontSize: 20}}, {text: "B\n\n", font: {fontSize: 10}}, {text: "C", font: {fontSize: 18}}]);
  session.attachRowHeightResolver(createWorkbookRowHeightResolver({measureText: noMeasure, yieldExecution: async () => {}}));
  await session.refreshRowHeights().result;
  const snapshot = session.snapshot(), {layout} = createWorkbookGridWindowInput(snapshot);
  const cells = buildWorkbookCanvasCells(snapshot, layout, {rowStart: 0, rowEnd: 0, colStart: 0, colEnd: 0}, {});
  expect(cells).toHaveLength(1);
  const lines = getCanvasCellPaintedTextLayout(new CanvasRasterFake(11), createSheetCanvasPaintCaches(), cells[0]).lines;
  expect(lines).toHaveLength(3);
  const heights = lines.map(line => {if (!("lineHeight" in line)) throw Error("Expected rich line metrics"); return line.lineHeight;});
  expect(heights).toEqual([31, 20, 28]);
  expect(snapshot.workbook.sheet(sheetId).rowHeights).toEqual({0: 83});
  expect(snapshot.workbook.sheet(sheetId).rowHeights[0]).toBe(24 - 20 + heights.reduce((sum, height) => sum + height, 0));
  const fit = createWorkbookHeaderAutoFitResolver({measureText: noMeasure, yieldExecution: async () => {}});
  expect(await fit({workbook: snapshot.workbook, sheetId, axis: "row", bands: [{start: 0, end: 0}], isCanceled: () => false}))
    .toEqual([{index: 0, size: 83}]);
});
it.each([
  {name: "superscript nominal size", runs: [{text: "x", font: {vertAlign: "superscript" as const}}], format: undefined, heights: {}},
  {name: "20px superscript nominal line box", runs: [{text: "x", font: {fontSize: 20, vertAlign: "superscript" as const}}], format: undefined, heights: {0: 35}},
  {name: "all runs smaller than the 20px cell", runs: [{text: "x", font: {fontSize: 15}}], format: {fontSize: 20}, heights: {0: 27}},
])("uses $name", async ({runs, format, heights}) => {
  const session = await fixture(runs, format);
  session.attachRowHeightResolver(createWorkbookRowHeightResolver({measureText: noMeasure, yieldExecution: async () => {}}));
  await session.refreshRowHeights().result;
  expect(session.snapshot().workbook.sheet(sheetId).rowHeights).toEqual(heights);
});
it("neutralises the header measurement parent strut when wrapped runs are smaller than the cell font", async () => {
  const session = await fixture([{text: "x", font: {fontSize: 15}}], {fontSize: 20, wrapStyle: "wrap"});
  const measured: WorkbookTextMeasurementViewModel[] = [];
  const fit = createWorkbookHeaderAutoFitResolver({measureText: model => {measured.push(model); return {width: 20, height: 27};}, yieldExecution: async () => {}});
  expect(await fit({workbook: session.snapshot().workbook, sheetId, axis: "row", bands: [{start: 0, end: 0}], isCanceled: () => false}))
    .toEqual([{index: 0, size: 27}]);
  expect(measured).toHaveLength(1);
  expect(measured[0].style.lineHeight).toBe("31px");
  expect(measured[0].contentStyle.lineHeight).toBe("0");
  expect(measured[0].segments).toEqual([{text: "x", style: {
    fontFamily: 'ui-sans-serif, system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif',
    fontWeight: "400", fontStyle: "normal", fontSize: "15px", lineHeight: "23px", verticalAlign: "top",
  }}]);
});
it("sizes only display runs through a literal text format and undo/redo while retaining stored runs", async () => {
  const session = await fixture([{text: "large", font: {fontSize: 20}}]);
  session.attachRowHeightResolver(createWorkbookRowHeightResolver({measureText: noMeasure, yieldExecution: async () => {}}));
  await session.refreshRowHeights().result;
  const assertState = (grown: boolean) => {
    const workbook = session.snapshot().workbook;
    expect(workbook.sheet(sheetId).rowHeights).toEqual(grown ? {0: 35} : {});
    expect(workbook.document().results.automaticRows).toEqual(grown ? [{sheetId, row: 0, baseSize: null, size: 35}] : undefined);
    expect(workbook.document().sheets[sheetId].cells).toHaveLength(1);
    expect(workbook.document().sheets[sheetId].cells[0].data.content).toMatchObject({runs: [{text: "large", font: {fontSize: 20}}]});
    const cell = workbook.cell(sheetId, point)!;
    expect(cell.richText).toEqual([{text: "large", font: {fontSize: 20}}]);
    const display = getWorkbookCellTextReadModel(workbook, sheetId, point).display;
    expect(display.text).toBe(grown ? "large" : "N/A");
    expect(display.runs).toEqual(grown ? [{text: "large", font: {fontSize: 20}}] : undefined);
  };
  assertState(true);
  expect((await session.formatSelection({displayFormat: '0;0;0;"N/A"'})).status).toBe("committed");
  assertState(false);
  await session.undo(); assertState(true);
  await session.redo(); assertState(false);
});
it("publishes literal wrapped DOM segments without a parent strut and preserves plain host calls", async () => {
  const session = await fixture([{text: "a", font: {fontSize: 18, fontFamily: "Georgia", bold: true, italic: true, textColor: "#ff0000", underline: true}},
    {text: "b", font: {vertAlign: "superscript"}}], {wrapStyle: "wrap"});
  const measureText = vi.fn((_model: WorkbookTextMeasurementViewModel) => ({height: 72}));
  session.attachRowHeightResolver(createWorkbookRowHeightResolver({measureText, yieldExecution: async () => {}}));
  await session.refreshRowHeights().result;
  const model = measureText.mock.calls.at(-1)![0];
  expect(model.text).toBe("ab"); expect(model.availableTextWidth).toBe(92);
  expect(model.contentStyle.lineHeight).toBe("0");
  expect(model.segments).toEqual([
    {text: "a", style: {fontFamily: "Georgia", fontWeight: "700", fontStyle: "italic", fontSize: "18px", lineHeight: "28px", verticalAlign: "top"}},
    {text: "b", style: {fontFamily: 'ui-sans-serif, system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif', fontWeight: "400", fontStyle: "normal", fontSize: "8.666666666666666px", lineHeight: "20px", verticalAlign: "top"}},
  ]);
  expect(model.segments?.map(segment => segment.text).join("")).toBe("ab");
  expect(session.snapshot().workbook.sheet(sheetId).rowHeights).toEqual({0: 72});
  await session.execute({kind: "cells.write", sheetId, writes: [{...point, input: "plain"}]});
  const plain = measureText.mock.calls.at(-1)![0];
  expect(plain).toEqual({text: "plain", availableTextWidth: 92, wrapStyle: "wrap",
    style: {position: "fixed", left: "-99999px", top: "0", visibility: "hidden", pointerEvents: "none", display: "inline-flex", boxSizing: "content-box", width: "92px", height: "auto", minWidth: "0", minHeight: "0", maxHeight: "none", overflow: "visible",
      fontFamily: "Georgia", fontSize: "18px", fontWeight: "700", fontStyle: "italic", lineHeight: "28px", paddingLeft: "4px", paddingRight: "4px", paddingTop: "2px", paddingBottom: "2px"},
    contentStyle: {width: "100%", whiteSpace: "pre-wrap", overflowWrap: "anywhere", lineHeight: "28px"}});
});
it("auto-fits non-wrapped rich rows without a host and wrapped rows and columns with segments", async () => {
  const session = await fixture([{text: "a", font: {fontSize: 20}}, {text: "b"}]);
  const measured: WorkbookTextMeasurementViewModel[] = [];
  const resolver = createWorkbookHeaderAutoFitResolver({measureText: model => {measured.push(model); return {width: model.segments ? 150.2 : 80, height: 64};}, yieldExecution: async () => {}});
  await session.autoFitHeader("row", 0, resolver);
  expect(session.snapshot().workbook.sheet(sheetId).rowHeights).toEqual({0: 35}); expect(measured).toEqual([]);
  await session.autoFitHeader("column", 0, resolver);
  expect(session.snapshot().workbook.sheet(sheetId).columnWidths).toEqual({0: 151});
  expect(measured).toHaveLength(1); expect(measured[0].segments).toHaveLength(2);
  expect(measured[0].segments?.map(segment => [segment.text, segment.style.fontSize, segment.style.lineHeight, segment.style.fontWeight])).toEqual([["a", "20px", "31px", "400"], ["b", "13px", "20px", "400"]]);
  expect(measured[0].contentStyle).toEqual({width: "max-content", whiteSpace: "pre", overflowWrap: "normal", lineHeight: "0"});
  await session.formatSelection({wrapStyle: "wrap"});
  await session.autoFitHeader("row", 0, resolver);
  expect(session.snapshot().workbook.sheet(sheetId).rowHeights).toEqual({0: 64});
  expect(measured).toHaveLength(2); expect(measured[1].segments).toHaveLength(2); expect(measured[1].wrapStyle).toBe("wrap");
  await session.execute({kind: "cells.clearFormatting", sheetId, ranges: [range]});
  await session.autoFitHeader("column", 0, resolver);
  expect(session.snapshot().workbook.sheet(sheetId).columnWidths).toEqual({0: 80});
});

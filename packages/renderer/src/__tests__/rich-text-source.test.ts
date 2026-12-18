import {afterEach, expect, it} from "vitest";
import {createWorkbookSession, loadWorkbookSession, getWorkbookEditorReadModel, type WorkbookSession} from "@msheet/session/runtime";
import type {CellTextRun} from "@msheet/core/types";
import {buildWorkbookCanvasCells} from "../workbook-canvas-cell-source";
import {createWorkbookGridWindowInput} from "../workbook-grid-window";
import {createCanvasCellModel, createCanvasCellModelSource} from "../sheet-canvas-cell-model";
import {createGridCellEditorTextStyle} from "../cell-editor-overlay-view-model";
import {drawCellText} from "../sheet-canvas-cell-paint";
import {createSheetCanvasPaintCaches} from "../sheet-canvas";
import {CanvasRasterFake} from "./canvas-raster-fake";

const sheetId = "sheet-1", point = {row: 0, col: 0};
const sessions: WorkbookSession[] = [];
afterEach(() => {for (const session of sessions.splice(0)) session.dispose();});
async function fixture(runs: readonly CellTextRun[], configure?: (seed: WorkbookSession) => Promise<void>) {
  const seed = createWorkbookSession({rows: 8, cols: 8}, () => {});
  await seed.execute({kind: "cells.write", sheetId, writes: [{...point, input: "Hello"}]});
  await seed.formatSelection({fontFamily: "Arial", fontSize: 11});
  await configure?.(seed);
  const document = JSON.parse(JSON.stringify(seed.snapshot().workbook.document())); seed.dispose();
  document.sheets[sheetId].cells[0].data.content.runs = runs;
  const loaded = loadWorkbookSession(document, {resultAgreement: "strict"}, () => {});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  sessions.push(loaded.session); return loaded.session;
}
function cells(session: WorkbookSession, options = {}) {
  const snapshot = session.snapshot(), {layout} = createWorkbookGridWindowInput(snapshot);
  return buildWorkbookCanvasCells(snapshot, layout, {rowStart: 0, rowEnd: 0, colStart: 0, colEnd: 0}, options);
}
function paint(model: ReturnType<typeof cells>[number]) {
  const ctx = new CanvasRasterFake(11), cache = createSheetCanvasPaintCaches();
  drawCellText(ctx, cache.textLayout, cache.fontMetrics, cache.textWidths, model, 0, 0); return ctx;
}
it("run colour beats CF, hyperlink and number-format colour while unset bold inherits CF", async () => {
  const session = await fixture([{text: "He", font: {textColor: "#123456", underline: false}}, {text: "llo"}], async seed => {
    await seed.formatSelection({displayFormat: '0;0;0;[Red]@'});
    await seed.execute({kind: "cells.annotate", sheetId, writes: [{...point, hyperlink: {kind: "external", target: "https://example.test"}}]});
    await seed.execute({kind: "conditionalFormat.create", sheetId, definition: {ranges: [{start: point, end: point}],
      condition: {type: "formula", formula: "=TRUE"}, format: {bold: true, textColor: "#00ff00"}}});
  });
  const result = cells(session); expect(result).toHaveLength(1);
  expect(result[0].textColor).toBe("#ff0000");
  expect(result[0].textRuns).toEqual([
    {text: "He", fontFamily: "Arial", fontWeight: 700, fontStyle: "normal", nominalSize: 11, font: '700 11px Arial', fontSize: 11, lineHeight: 17, baselineShift: 0, textColor: "#123456", underline: false, strikethrough: false},
    {text: "llo", fontFamily: "Arial", fontWeight: 700, fontStyle: "normal", nominalSize: 11, font: '700 11px Arial', fontSize: 11, lineHeight: 17, baselineShift: 0, textColor: "#ff0000", underline: true, strikethrough: false},
  ]);
  const ctx = paint(result[0]); expect(ctx.textPaints).toHaveLength(2);
  expect(ctx.textPaints.map(record => [record.text, record.font, record.color])).toEqual([
    ["He", '700 11px Arial', "#123456"],
    ["llo", '700 11px Arial', "#ff0000"],
  ]);
  expect(ctx.paints.filter(rect => rect.height === 1).map(rect => rect.color)).toEqual(["#ff0000"]);
});
it("theme run colour paints the resolved theme hex over hyperlink blue", async () => {
  const session = await fixture([{text: "Hello", font: {textColor: {kind: "theme", slot: "accent1"}, underline: false}}], async seed => {
    await seed.execute({kind: "cells.annotate", sheetId, writes: [{...point, hyperlink: {kind: "external", target: "https://example.test"}}]});
  });
  const result = cells(session); expect(result).toHaveLength(1);
  expect(result[0].textColor).toBe("#0563c1");
  const ctx = paint(result[0]); expect(ctx.textPaints).toHaveLength(1); expect(ctx.textPaints[0].color).toBe("#4472c4");
  expect(ctx.paints.filter(rect => rect.height === 1)).toEqual([]);
});
it("run false beats forced bold and run colour beats table header colour", async () => {
  const session = await fixture([{text: "He", font: {bold: false, textColor: "#123456"}}, {text: "llo"}], async seed => {
    await seed.execute({kind: "table.create", sheetId, name: "Rich", start: point, end: {row: 1, col: 0}});
  });
  const result = cells(session); expect(result).toHaveLength(1);
  expect(result[0].textRuns?.map(run => [run.font, run.textColor])).toEqual([
    ['400 11px Arial', "#123456"],
    ['700 11px Arial', "#ffffff"],
  ]);
  expect(paint(result[0]).textPaints.map(record => [record.text, record.font, record.color])).toEqual([
    ["He", '400 11px Arial', "#123456"],
    ["llo", '700 11px Arial', "#ffffff"],
  ]);
  await session.execute({kind: "table.setStyle", tableId: "table-1", options: {showHeaderRow: false}});
  expect(cells(session)[0].textRuns).toBeUndefined(); expect(paint(cells(session)[0]).textPaints).toEqual([]);
});
it("respects run false in a pivot total style", () => {
  const source = createCanvasCellModelSource({bounds: {topLeft: point, bottomRight: point},
    cell: {input: "Total", value: "Total", format: {bold: true, fontSize: 11, fontFamily: "Arial"}},
    displayText: "Total", textRuns: [{text: "Total", font: {bold: false}}],
    isActive: false, isEditing: false, isSelected: false, rect: {left: 0, top: 0, width: 100, height: 24},
    textAlign: "left", textClipRect: {left: 0, width: 100}, textColorOverride: null,
    pivotTableStyle: {role: "grandTotalLabel", styleId: "mediumGreen", bodyRowIndex: 1, dataColumnIndex: 0,
      bandedRows: false, bandedColumns: false, showRowHeaders: true, showColumnHeaders: true}});
  const model = createCanvasCellModel(source);
  expect(model.font).toBe("700 11px Arial");
  expect(paint(model).textPaints.map(record => [record.text, record.font])).toEqual([["Total", "400 11px Arial"]]);
});
it("drops segments structurally for editing and data-bar or icon-set hidden text", async () => {
  const session = await fixture([{text: "Hello", font: {bold: true}}]);
  session.beginEdit(); expect(cells(session)[0].textRuns).toBeUndefined(); expect(paint(cells(session)[0]).textPaints).toEqual([]);
  session.cancelEdit(); const rich = cells(session)[0]; expect(rich.textRuns).toHaveLength(1);
  const source = createCanvasCellModelSource({bounds: rich.bounds, cell: {input: "Hello", value: "Hello"},
    displayText: "Hello", textRuns: [{text: "Hello", font: {bold: true}}], isActive: false, isEditing: false, isSelected: false,
    rect: rich.rect, textAlign: "left", textClipRect: rich.textClipRect, textColorOverride: null});
  const bar = createCanvasCellModel({...source, dataBar: {axisColor: "#000000", axisRatio: 0, color: "#00ff00", direction: "positive", ratio: 0.5, showValue: false}});
  const icon = createCanvasCellModel({...source, iconSet: {iconSet: "3Arrows", iconIndex: 0, showValue: false}});
  expect(bar.textRuns).toBeUndefined(); expect(paint(bar).textPaints).toEqual([]);
  expect(icon.textRuns).toBeUndefined(); expect(paint(icon).textPaints).toEqual([]);
});
it("the rich editor presents plain input using the cell font", async () => {
  const session = await fixture([{text: "He", font: {bold: true, fontSize: 22}}, {text: "llo"}], async seed => {
    await seed.formatSelection({fontFamily: "Arial", fontSize: 11, italic: true});
  });
  session.beginEdit(); const editor = getWorkbookEditorReadModel(session.snapshot())!;
  expect(editor.edit.input).toBe("Hello"); expect(editor.formulaAssist.refTextSegments).toEqual([{text: "Hello"}]);
  expect(createGridCellEditorTextStyle({cell: editor.cell.cell, cellHeight: 24, contentHeight: 20, verticalAlign: "middle"})).toMatchObject({
    fontFamily: "Arial", fontSize: "11px", fontStyle: "italic", fontWeight: "400", lineHeight: "17px"});
});

it("inherits Arial after session drops a blank run family and normalises run size", async () => {
  const session = await fixture([{text: "Hello", font: {fontFamily: " ", fontSize: 11.5}}]);
  const result = cells(session);
  expect(result).toHaveLength(1);
  expect(result[0].textRuns).toHaveLength(1);
  expect(result[0].textRuns![0].font).toBe("400 12px Arial");
  expect(paint(result[0]).textPaints.map(record => [record.text, record.font])).toEqual([["Hello", "400 12px Arial"]]);
});
it("forces a regular-weight pivot total bold only when the run leaves bold unset", () => {
  const source = createCanvasCellModelSource({bounds: {topLeft: point, bottomRight: point},
    cell: {input: "Total", value: "Total", format: {bold: false, fontSize: 11, fontFamily: "Arial"}},
    displayText: "Total", textRuns: [{text: "To"}, {text: "tal", font: {bold: false}}],
    isActive: false, isEditing: false, isSelected: false, rect: {left: 0, top: 0, width: 100, height: 24},
    textAlign: "left", textClipRect: {left: 0, width: 100}, textColorOverride: null,
    pivotTableStyle: {role: "grandTotalLabel", styleId: "mediumGreen", bodyRowIndex: 1, dataColumnIndex: 0,
      bandedRows: false, bandedColumns: false, showRowHeaders: true, showColumnHeaders: true}});
  const model = createCanvasCellModel(source);
  expect(model.font).toBe("700 11px Arial");
  expect(model.textRuns).toHaveLength(2);
  expect(paint(model).textPaints.map(record => [record.text, record.font])).toEqual([["To", "700 11px Arial"], ["tal", "400 11px Arial"]]);
});

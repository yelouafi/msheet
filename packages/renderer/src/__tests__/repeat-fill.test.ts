import {getRepeatFillLayout} from "../repeat-fill-layout";
import {expect, it} from "vitest";
import {createWorkbookSession, getWorkbookPrintReadModel} from "@msheet/session";
import {createWorkbookGridWindowInput} from "../workbook-grid-window";
import {buildWorkbookCanvasCells} from "../workbook-canvas-cell-source";
import {drawCellText, getCanvasCellPaintedTextLayout, getCanvasOverflowHiddenGridBoundaries} from "../sheet-canvas-cell-paint";
import {createSpreadsheetPrintPreviewViewModel} from "../print-preview-view-model";
import type {CanvasCell} from "../sheet-canvas-types";
import {CanvasRasterFake} from "./canvas-raster-fake";

const sheetId = "sheet-1";
const accounting = String.raw`_-* #,##0.00\ _F_-;\-* #,##0.00\ _F_-;_-* "-"??\ _F_-;_-@_-`;
const caches = () => ({fontMetrics: new Map(), textLayout: new Map(), textWidths: new Map()});
function cell(overrides: Partial<CanvasCell> = {}): CanvasCell {
  return {backgroundColor: null, backgroundPaintLayer: "under-grid", bounds: {topLeft: {row: 0, col: 0}, bottomRight: {row: 0, col: 0}},
    displayValue: "1235", fill: {char: "-", index: 0}, isNumeric: true, font: "13px Arial", fontSize: 13,
    lineHeight: 16, rect: {left: 0, top: 0, width: 100, height: 24}, strikethrough: false, textAlign: "right",
    textClipRect: {left: 0, width: 200}, textColor: "#000", underline: false, verticalAlign: "middle", wrapStyle: "overflow", ...overrides};
}
function paint(model: CanvasCell, raster = new CanvasRasterFake(13)) {
  raster.width = 400; raster.height = 48; raster.clearRect(0, 0, 400, 48);
  const cache = caches();
  drawCellText(raster, cache.textLayout, cache.fontMetrics, cache.textWidths, model, 0, 0);
  return raster;
}

it("paints accounting minus at the left and amount at the right, with decorations spanning both", () => {
  const model = cell({displayValue: "-1,234.50   ", fill: {char: " ", index: 1}, rect: {left: 0, top: 0, width: 200, height: 24}, underline: true, strikethrough: true});
  const raster = paint(model);
  expect(raster.texts).toEqual([{text: "-", x: 4, align: "left"}, {text: "            ", x: 12, align: "left"}, {text: "1,234.50   ", x: 108, align: "left"}]);
  expect(raster.paints.filter(paint => paint.height === 1).map(({left, width}) => ({left, width})))
    .toEqual([{left: 4, width: 192}, {left: 4, width: 192}]);
  expect(raster.pixels[12 * 400 + 195]).toBe("#000");
  expect(raster.pixels[12 * 400 + 200]).toBe("");
});

it.each(["left", "center", "right"] as const)("fills a dash run and ignores %s alignment", textAlign => {
  expect(paint(cell({textAlign})).texts).toEqual([{text: "-------", x: 8, align: "left"}, {text: "1235", x: 64, align: "left"}]);
});

it("fills wrapped single-line text, leaves sub-character slack before the fill and allows zero repeats", () => {
  const model = cell({wrapStyle: "wrap"});
  expect(paint(model).texts).toEqual([{text: "-------", x: 8, align: "left"}, {text: "1235", x: 64, align: "left"}]);
  const exact = cell({rect: {left: 0, top: 0, width: 40, height: 24}});
  const layout = getCanvasCellPaintedTextLayout(new CanvasRasterFake(13), caches(), exact);
  expect(layout.lines).toHaveLength(1);
  expect(layout.lines[0].fillLayout).toEqual({before: "", repeat: "", after: "1235", beforeLeft: 4, fillLeft: 4, afterLeft: 4, right: 36, repeatCount: 0});
  expect(paint(exact).texts).toEqual([{text: "1235", x: 4, align: "left"}]);
});

it.each([
  [{displayValue: "123456789012345", isNumeric: true}, [{text: "123456789012345", x: 4, align: "left"}]],
  [{displayValue: "a\nb", wrapStyle: "wrap" as const}, [{text: "a", x: 96, align: "right"}, {text: "b", x: 96, align: "right"}]],
  [{fill: {char: "-", index: 20}}, [{text: "1235", x: 96, align: "right"}]],
  [{displayValue: "", fill: {char: "-", index: 1}}, []],
] as const)("paints too-wide, multiline or invalid-index content exactly as before: %j", (overrides, expected) => {
  const model = cell(overrides);
  expect(paint(model).texts).toEqual(expected);
  expect(paint(model).texts).toEqual(paint({...model, fill: undefined}).texts);
  expect(getCanvasCellPaintedTextLayout(new CanvasRasterFake(13), caches(), model).lines.map(line => line.fillLayout))
    .toEqual(model.displayValue === "a\nb" ? [undefined, undefined] : [undefined]);
});

it("respects indent, icon slot and centre-across text area", () => {
  const iconSet = {iconSet: "3Arrows" as const, iconIndex: 0 as const, reverseOrder: false, showValue: true};
  expect(paint(cell({indentLevel: 1, textAlign: "center"})).texts)
    .toEqual([{text: "------", x: 16, align: "left"}, {text: "1235", x: 64, align: "left"}]);
  expect(paint(cell({iconSet})).texts).toEqual([{text: "-----", x: 24, align: "left"}, {text: "1235", x: 64, align: "left"}]);
  expect(paint(cell({textLayoutRect: {left: 0, top: 0, width: 300, height: 24}, centerAcrossRun: {left: 0, width: 300}, textAlign: "center"})).texts)
    .toEqual([{text: "--------------------------------", x: 8, align: "left"}, {text: "1235", x: 264, align: "left"}]);
});

it.each([0, Number.POSITIVE_INFINITY, Number.NaN])("does not divide or repeat on invalid fill measurement %s", width => {
  class ZeroWidthRaster extends CanvasRasterFake {
    override measureText(text: string) {return {...super.measureText(text), ...(text === "\u200b" ? {width} : {})};}
  }
  expect(paint(cell({fill: {char: "\u200b", index: 0}}), new ZeroWidthRaster(13)).texts)
    .toEqual([{text: "1235", x: 64, align: "left"}]);
});

it("threads canvas fill through real session reads and clears it for formula display and editing", async () => {
  const session = createWorkbookSession({rows: 2, cols: 3, settings: {locale: "en-US"}}, error => {throw error;});
  try {
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "=1235"}]},
      {kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {displayFormat: "*-0"}}]},
    ]})).status).toBe("committed");
    const snapshot = session.snapshot(), {layout} = createWorkbookGridWindowInput(snapshot);
    const window = {rowStart: 0, rowEnd: 0, colStart: 0, colEnd: 2};
    const cells = buildWorkbookCanvasCells(snapshot, layout, window);
    expect(cells).toHaveLength(3);
    expect(cells[0].fill).toEqual({char: "-", index: 0});
    expect(paint(cells[0]).texts).toEqual([{text: "-------", x: 8, align: "left"}, {text: "1235", x: 64, align: "left"}]);
    expect(getCanvasOverflowHiddenGridBoundaries(new CanvasRasterFake(13), caches(), layout, cells).size).toBe(0);
    expect(getCanvasOverflowHiddenGridBoundaries(new CanvasRasterFake(13), caches(), layout, cells.map(c => ({...c, fill: undefined}))).size).toBe(0);
    const formulas = buildWorkbookCanvasCells(snapshot, layout, window, {showFormulas: true});
    expect(formulas).toHaveLength(3); expect(formulas[0]).toMatchObject({displayValue: "=1235"}); expect(formulas[0].fill).toBeUndefined();
    await session.selectCell(sheetId, {row: 0, col: 0}); session.beginEdit();
    const edited = buildWorkbookCanvasCells(session.snapshot(), layout, window);
    expect(edited).toHaveLength(3); expect(edited[0].displayValue).toBe(""); expect(edited[0].fill).toBeUndefined();
  } finally {session.dispose();}
});

it.each(["merge", "centerAcrossSelection"] as const)("fills the whole %s width from real session geometry", async mode => {
  const session = createWorkbookSession({rows: 2, cols: 3}, error => {throw error;});
  try {
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "1235"}]});
    await session.execute({kind: "cells.format", sheetId, writes: (mode === "merge" ? [0] : [0, 1, 2]).map(col => ({row: 0, col, format: {displayFormat: "*-0", ...(mode === "centerAcrossSelection" ? {align: mode} : {})}}))});
    if (mode === "merge") expect((await session.execute({kind: "cells.merge", sheetId, range: {start: {row: 0, col: 0}, end: {row: 0, col: 2}}, mode: "all", coveredContent: "reject"})).status).toBe("committed");
    const {layout} = createWorkbookGridWindowInput(session.snapshot());
    const cells = buildWorkbookCanvasCells(session.snapshot(), layout, {rowStart: 0, rowEnd: 0, colStart: 0, colEnd: 2});
    expect(cells).toHaveLength(mode === "merge" ? 1 : 3);
    expect(paint(cells[0]).texts).toEqual([{text: "--------------------------------", x: 8, align: "left"}, {text: "1235", x: 264, align: "left"}]);
    const print = createSpreadsheetPrintPreviewViewModel(getWorkbookPrintReadModel(session.snapshot()), {measureTextWidthPx: text => text.length * 8});
    expect(print.pages).toHaveLength(1);
    const page = print.pages[0];
    const texts = mode === "merge" ? page.cells.flatMap(c => c.mergedText ? [c.mergedText] : []) : page.texts;
    expect(texts).toHaveLength(1);
    expect(texts[0].fillLayout).toMatchObject({before: "", repeat: "--------------------------------", after: "1235", repeatCount: 32});
  } finally {session.dispose();}
});

it.each([
  [accounting, "-1234.5", 200, {}, "-", "            ", "1,234.50   ", 4, 12, 108, 196],
  ["*-0", "1235", 100, {}, "", "-------", "1235", 4, 8, 64, 96],
  ["*-0", "1235", 100, {align: "center"}, "", "-------", "1235", 4, 8, 64, 96],
  ["*-0", "1235", 100, {wrapStyle: "wrap"}, "", "-------", "1235", 4, 8, 64, 96],
  ["*-0", "1235", 100, {indent: 1}, "", "------", "1235", 16, 16, 64, 96],
  ["*-0", "1235", 40, {}, "", "", "1235", 4, 4, 4, 36],
  ["0*-", "1235", 100, {}, "1235", "-------", "", 4, 36, 96, 96],
  ['"x"*.0', "1235", 100, {}, "x", "......", "1235", 4, 16, 64, 96],
  ["@*.", "abc", 100, {}, "abc", "........", "", 4, 28, 96, 96],
] as const)("matches print and canvas segments for %s / %s at width %s", async (displayFormat, input, width, format, before, repeat, after, beforeLeft, fillLeft, afterLeft, right) => {
  const session = createWorkbookSession({rows: 2, cols: 2, settings: {locale: "en-US"}}, error => {throw error;});
  try {
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input}]},
      {kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {displayFormat, ...format}}]},
      {kind: "sheet.setDimensions", sheetId, axis: "column", writes: [{index: 0, size: width}]},
    ]})).status).toBe("committed");
    const snapshot = session.snapshot(), {layout} = createWorkbookGridWindowInput(snapshot);
    const canvas = buildWorkbookCanvasCells(snapshot, layout, {rowStart: 0, rowEnd: 0, colStart: 0, colEnd: 0});
    expect(canvas).toHaveLength(1);
    const canvasLines = getCanvasCellPaintedTextLayout(new CanvasRasterFake(13), caches(), canvas[0]).lines;
    expect(canvasLines).toHaveLength(1);
    expect(canvasLines[0].fillLayout).toMatchObject({before, repeat, after, beforeLeft, fillLeft, afterLeft, right});
    const print = createSpreadsheetPrintPreviewViewModel(getWorkbookPrintReadModel(snapshot), {measureTextWidthPx: text => text.length * 8});
    expect(print.pages).toHaveLength(1); expect(print.pages[0].texts).toHaveLength(1);
    const printed = print.pages[0].texts[0], fill = printed.fillLayout;
    expect(fill).toMatchObject({before, repeat, after});
    const origin = print.pages[0].columns[0].leftMm;
    expect((fill!.beforeLeft - origin) / (25.4 / 96)).toBeCloseTo(beforeLeft, 8);
    expect((fill!.fillLeft - origin) / (25.4 / 96)).toBeCloseTo(fillLeft, 8);
    expect((fill!.afterLeft - origin) / (25.4 / 96)).toBeCloseTo(afterLeft, 8);
    expect((fill!.right - origin) / (25.4 / 96)).toBeCloseTo(right, 8);
  } finally {session.dispose();}
});

it.each([
  ["*-0", "123456789012345", "123456789012345"], ["@*.", "a\nb", "a\nb"],
] as const)("print preserves ordinary layout for non-filling content %s / %s", async (displayFormat, input, text) => {
  const session = createWorkbookSession({rows: 2, cols: 2}, error => {throw error;});
  try {
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input}]},
      {kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {displayFormat, wrapStyle: "wrap"}}]},
    ]})).status).toBe("committed");
    const print = createSpreadsheetPrintPreviewViewModel(getWorkbookPrintReadModel(session.snapshot()), {measureTextWidthPx: text => text.length * 8});
    expect(print.pages).toHaveLength(1); expect(print.pages[0].texts).toHaveLength(1);
    expect(print.pages[0].texts[0].text).toBe(text); expect(print.pages[0].texts[0].fillLayout).toBeUndefined();
  } finally {session.dispose();}
});

it("print respects the icon slot and leaves a zero-width fill empty", async () => {
  const session = createWorkbookSession({rows: 2, cols: 2}, error => {throw error;});
  try {
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "1235"}]});
    await session.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {displayFormat: "*-0"}}]});
    const read = getWorkbookPrintReadModel(session.snapshot());
    const withIcon = {...read, sheets: read.sheets.map(sheet => ({...sheet, cells: sheet.cells.map(cell => ({...cell,
      format: {...cell.format, iconSet: {iconSet: "3Arrows" as const, iconIndex: 0 as const, showValue: true}},
    }))}))};
    const iconPrint = createSpreadsheetPrintPreviewViewModel(withIcon, {measureTextWidthPx: text => text.length * 8});
    expect(iconPrint.pages).toHaveLength(1); expect(iconPrint.pages[0].texts).toHaveLength(1);
    const fill = iconPrint.pages[0].texts[0].fillLayout;
    expect(fill).toMatchObject({before: "", repeat: "-----", after: "1235", repeatCount: 5});
    expect((fill!.beforeLeft - iconPrint.pages[0].columns[0].leftMm) / (25.4 / 96)).toBeCloseTo(24, 8);
    const zeroWidth = {...read, sheets: read.sheets.map(sheet => ({...sheet, cells: sheet.cells.map(cell => ({...cell, fill: {char: "\u200b", index: 0}}))}))};
    const zeroPrint = createSpreadsheetPrintPreviewViewModel(zeroWidth, {measureTextWidthPx: text => text === "\u200b" ? 0 : text.length * 8});
    expect(zeroPrint.pages).toHaveLength(1); expect(zeroPrint.pages[0].texts).toHaveLength(1);
    expect(zeroPrint.pages[0].texts[0].fillLayout).toMatchObject({before: "", repeat: "", after: "1235", repeatCount: 0});
  } finally {session.dispose();}
});

it("paints fill-only literal sections even when fill-free text is empty", async () => {
  expect(paint(cell({displayValue: "", fill: {char: ".", index: 0}})).texts)
    .toEqual([{text: "...........", x: 4, align: "left"}]);
  const session = createWorkbookSession({rows: 2, cols: 2}, error => {throw error;});
  try {
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "5"}]});
    await session.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {displayFormat: "*."}}]});
    const print = createSpreadsheetPrintPreviewViewModel(getWorkbookPrintReadModel(session.snapshot()), {measureTextWidthPx: text => text.length * 8});
    expect(print.pages).toHaveLength(1); expect(print.pages[0].texts).toHaveLength(1);
    expect(print.pages[0].texts[0].fillLayout).toMatchObject({before: "", repeat: "...........", after: "", repeatCount: 11});
  } finally {session.dispose();}
});

it("drops print fill when a merged anchor is hidden, including a fill-only section", async () => {
  const session = createWorkbookSession({rows: 2, cols: 3}, error => {throw error;});
  try {
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "5"}]},
      {kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {displayFormat: "*."}}]},
      {kind: "cells.merge", sheetId, range: {start: {row: 0, col: 0}, end: {row: 0, col: 2}}, mode: "all", coveredContent: "reject"},
    ]})).status).toBe("committed");
    const read = getWorkbookPrintReadModel(session.snapshot());
    const hidden = {...read, sheets: read.sheets.map(sheet => ({...sheet, hiddenColumns: {...sheet.hiddenColumns, 0: true}}))};
    const print = createSpreadsheetPrintPreviewViewModel(hidden, {measureTextWidthPx: text => text.length * 8});
    expect(print.pages).toHaveLength(1);
    const merged = print.pages[0].cells.flatMap(cell => cell.mergedText ? [cell.mergedText] : []);
    expect(merged).toHaveLength(1); expect(merged[0].text).toBe(""); expect(merged[0].fill).toBeUndefined(); expect(merged[0].fillLayout).toBeUndefined();
  } finally {session.dispose();}
});


it("rejects overlapping split segments with kerning-aware measurements", () => {
  const measure = (text: string) => text === "AV" ? 17 : text.length * 9;
  expect(getRepeatFillLayout("AV", {char: ".", index: 1}, 0, 17, measure)).toBeUndefined();
  const fitting = getRepeatFillLayout("AV", {char: ".", index: 1}, 0, 18, measure);
  expect(fitting).toEqual({before: "A", repeat: "", after: "V", beforeLeft: 0, fillLeft: 9, afterLeft: 9, right: 18, repeatCount: 0});
  expect(fitting!.fillLeft + measure(fitting!.repeat)).toBeLessThanOrEqual(fitting!.afterLeft);
});

it.each([
  ["x1235", 1, 100, ".", "x", "......", "1235", 4, 16, 64, 96, 6],
  ["1235", 4, 100, "-", "1235", "-------", "", 4, 36, 96, 96, 7],
  ["x1235", 1, 50, "-", "x", "", "1235", 4, 14, 14, 46, 0],
] as const)("places remainder before a nonempty suffix and after trailing fill: %s / index %s / width %s", (text, index, width,
  char, before, repeat, after, beforeLeft, fillLeft, afterLeft, right, repeatCount) => {
  expect(getRepeatFillLayout(text, {char, index}, 4, width - 4, text => text.length * 8))
    .toEqual({before, repeat, after, beforeLeft, fillLeft, afterLeft, right, repeatCount});
});

it.each(["*-0", "0"])("keeps merged text on the anchor row page across a horizontal break: %s", async displayFormat => {
  const session = createWorkbookSession({rows: 3, cols: 3}, error => {throw error;});
  try {
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "1235"}]},
      {kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {displayFormat}}]},
      {kind: "cells.merge", sheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 2}}, mode: "all", coveredContent: "reject"},
    ]})).status).toBe("committed");
    const read = getWorkbookPrintReadModel(session.snapshot());
    const split = {...read, sheets: read.sheets.map(sheet => ({...sheet,
      settings: {...sheet.settings, manualRowBreaks: [1]}}))};
    const print = createSpreadsheetPrintPreviewViewModel(split, {measureTextWidthPx: text => text.length * 8});
    expect(print.pages).toHaveLength(2);
    const fragments = print.pages.map(page => {
      const merged = page.cells.filter(cell => cell.isMerged);
      expect(merged).toHaveLength(1);
      expect(merged[0].mergedText).toBeDefined();
      return merged[0].mergedText!;
    });
    expect(fragments[0].text).toBe("1235");
    if (displayFormat === "*-0") expect(fragments[0].fillLayout).toMatchObject({after: "1235", repeatCount: 32});
    else expect(fragments[0].fillLayout).toBeUndefined();
    expect(fragments[1].text).toBe("");
    expect(fragments[1].fill).toBeUndefined();
    expect(fragments[1].fillLayout).toBeUndefined();
  } finally {session.dispose();}
});

it.each([
  [50, 12, 18], [100, 12, 18], [200, 12, 18],
  [50, 18, 20], [100, 18, 20], [200, 18, 20],
  [50, 24, 24], [100, 24, 24], [200, 24, 24],
])("shares the canvas icon slot with print at %s percent and row height %s", async (percentage, height, left) => {
  const session = createWorkbookSession({rows: 2, cols: 2}, error => {throw error;});
  try {
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "1235"}]});
    await session.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {displayFormat: "*-0"}}]});
    expect((await session.execute({kind: "sheet.setDimensions", sheetId, axis: "row", writes: [{index: 0, size: height}]})).status).toBe("committed");
    const read = getWorkbookPrintReadModel(session.snapshot());
    const withIcon = {...read, sheets: read.sheets.map(sheet => ({...sheet,
      settings: {...sheet.settings, scaling: {kind: "percentage" as const, percentage}},
      cells: sheet.cells.map(cell => ({...cell, format: {...cell.format,
        iconSet: {iconSet: "3Arrows" as const, iconIndex: 0 as const, showValue: true}}})),
    }))};
    const print = createSpreadsheetPrintPreviewViewModel(withIcon, {measureTextWidthPx: (text, font) => text.length * 8 * font.sizePt / 9.75});
    expect(print.pages).toHaveLength(1);
    const page = print.pages[0];
    expect(page.texts).toHaveLength(1); expect(page.cells).toHaveLength(1);
    const icon = page.cells[0].iconSet!, fill = page.texts[0].fillLayout!;
    expect(fill).toBeDefined();
    expect(page.cells[0].leftMm + icon.offsetLeftMm + icon.sizeMm).toBeLessThanOrEqual(fill.beforeLeft);
    expect((fill.beforeLeft - page.cells[0].leftMm) / (25.4 / 96)).toBeCloseTo(left * percentage / 100, 8);
    const canvas = cell({rect: {left: 0, top: 0, width: 100, height},
      iconSet: {iconSet: "3Arrows", iconIndex: 0, showValue: true}});
    const lines = getCanvasCellPaintedTextLayout(new CanvasRasterFake(13), caches(), canvas).lines;
    expect(lines).toHaveLength(1);
    expect(lines[0].fillLayout?.beforeLeft).toBe(left);
  } finally {session.dispose();}
});

it("clips one merge-wide fill across a print break after 100 pixels", async () => {
  const session = createWorkbookSession({rows: 2, cols: 3}, error => {throw error;});
  try {
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "1235"}]},
      {kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {displayFormat: "*-0"}}]},
      {kind: "cells.merge", sheetId, range: {start: {row: 0, col: 0}, end: {row: 0, col: 2}}, mode: "all", coveredContent: "reject"},
    ]})).status).toBe("committed");
    const snapshot = session.snapshot(), {layout} = createWorkbookGridWindowInput(snapshot);
    const canvas = buildWorkbookCanvasCells(snapshot, layout, {rowStart: 0, rowEnd: 0, colStart: 0, colEnd: 2});
    expect(canvas).toHaveLength(1);
    const lines = getCanvasCellPaintedTextLayout(new CanvasRasterFake(13), caches(), canvas[0]).lines;
    expect(lines).toHaveLength(1);
    expect(lines[0].fillLayout).toMatchObject({repeat: "--------------------------------", afterLeft: 264, right: 296});
    const read = getWorkbookPrintReadModel(snapshot);
    const split = {...read, sheets: read.sheets.map(sheet => ({...sheet,
      settings: {...sheet.settings, manualColumnBreaks: [1]}}))};
    const print = createSpreadsheetPrintPreviewViewModel(split, {measureTextWidthPx: text => text.length * 8});
    expect(print.pages).toHaveLength(2);
    const slices = print.pages.map((page, index) => {
      const merged = page.cells.filter(cell => cell.isMerged);
      expect(merged).toHaveLength(1);
      const text = merged[0].mergedText!, fill = text.fillLayout!;
      expect(fill).toMatchObject({before: "", repeat: "--------------------------------", after: "1235", repeatCount: 32});
      const sheetOffset = index === 0 ? 0 : 100;
      const px = (mm: number) => mm / (25.4 / 96) + sheetOffset;
      expect(px(fill.afterLeft)).toBeCloseTo(264, 8);
      expect(px(fill.right)).toBeCloseTo(296, 8);
      const clipLeft = px(text.clipLeftMm), clipRight = px(text.clipLeftMm + text.clipWidthMm);
      return {
        repeatLeft: Math.max(px(fill.fillLeft), clipLeft),
        repeatRight: Math.min(px(fill.fillLeft) + 256, clipRight),
        numberLeft: Math.max(px(fill.afterLeft), clipLeft),
        numberRight: Math.min(px(fill.right), clipRight),
      };
    });
    expect(slices[0].repeatLeft).toBeCloseTo(8, 8); expect(slices[0].repeatRight).toBeCloseTo(100, 8);
    expect(slices[1].repeatLeft).toBeCloseTo(100, 8); expect(slices[1].repeatRight).toBeCloseTo(264, 8);
    expect(slices[0].numberRight).toBeLessThan(slices[0].numberLeft);
    expect(slices[1].numberLeft).toBeCloseTo(264, 8); expect(slices[1].numberRight).toBeCloseTo(296, 8);
  } finally {session.dispose();}
});

it("suppresses both internal gridlines for a fill-only centre-across owner", async () => {
  const session = createWorkbookSession({rows: 2, cols: 3}, error => {throw error;});
  try {
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "5"}]});
    await session.execute({kind: "cells.format", sheetId, writes: [0, 1, 2].map(col => ({row: 0, col,
      format: {displayFormat: "*.", align: "centerAcrossSelection"}}))});
    const snapshot = session.snapshot(), {layout} = createWorkbookGridWindowInput(snapshot);
    const cells = buildWorkbookCanvasCells(snapshot, layout, {rowStart: 0, rowEnd: 0, colStart: 0, colEnd: 2});
    expect(cells).toHaveLength(3); expect(cells[0].displayValue).toBe("");
    expect(paint(cells[0]).texts).toEqual([{text: "....................................", x: 4, align: "left"}]);
    const hidden = getCanvasOverflowHiddenGridBoundaries(new CanvasRasterFake(13), caches(), layout, cells);
    expect([...hidden].map(([row, boundaries]) => [row, [...boundaries]])).toEqual([[0, [100, 200]]]);
  } finally {session.dispose();}
});

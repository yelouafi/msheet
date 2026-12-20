import {expect, it} from "vitest";
import type {ResolvedCellTextRun} from "@msheet/session";
import {getTextWidth} from "../sheet-canvas-text";
import {buildGridLayoutMetrics} from "@msheet/grid-layout";
import {createCanvasCellModel, createCanvasCellModelSource} from "../sheet-canvas-cell-model";
import type {CanvasCellPaintData} from "../sheet-canvas-cell-style";
import {getCanvasCellPaintedTextLayout, drawCellText, getCanvasOverflowHiddenGridBoundaries} from "../sheet-canvas-cell-paint";
import {createSheetCanvasPaintCaches} from "../sheet-canvas";
import {CanvasRasterFake} from "./canvas-raster-fake";
import type {CanvasCell} from "../sheet-canvas-types";

const bounds = {topLeft: {row: 0, col: 0}, bottomRight: {row: 0, col: 0}};
function cell(runs?: readonly ResolvedCellTextRun[], options: Partial<CanvasCell> = {}, base: CanvasCellPaintData = {input: "Hello", value: "Hello", format: {fontFamily: "Arial", fontSize: 11}}, scale = 1) {
  const result = createCanvasCellModel(createCanvasCellModelSource({bounds, cell: base,
    displayText: runs?.map(run => run.text).join("") ?? "Hello", textRuns: runs,
    isActive: false, isEditing: false, isSelected: false, rect: {left: 0, top: 0, width: 100, height: 100},
    scale, textAlign: options.textAlign ?? "left", textClipRect: {left: 0, width: 400}, textColorOverride: "#111111"}));
  return {...result, ...options};
}
function layout(model: CanvasCell, caches = createSheetCanvasPaintCaches(), ctx = new CanvasRasterFake(11)) {
  return getCanvasCellPaintedTextLayout(ctx, caches, model);
}
function paint(model: CanvasCell, caches = createSheetCanvasPaintCaches(), ctx = new CanvasRasterFake(11)) {
  drawCellText(ctx, caches.textLayout, caches.fontMetrics, caches.textWidths, model, 0, 0); return ctx;
}
it("measures each run font and uses their summed width for alignment and paint", () => {
  const runs = [{text: "He", font: {bold: true}}, {text: "llo"}];
  for (const [textAlign, left] of [["left", 4], ["center", 26], ["right", 48]] as const) {
    const model = cell(runs, {textAlign}), result = layout(model);
    expect(result.lines).toHaveLength(1); expect(result.lines[0].width).toBe(48);
    expect(result.lines[0].unclippedLeft).toBe(left);
    expect(paint(model).textPaints).toEqual([
      {text: "He", x: left, y: 54, font: "700 11px Arial", color: "#111111", align: "left"},
      {text: "llo", x: left + 24, y: 54, font: "400 11px Arial", color: "#111111", align: "left"},
    ]);
  }
});
it("does not split a word at a run boundary and wraps across runs at whitespace", () => {
  const model = cell([{text: "A He", font: {bold: true}}, {text: "llo B"}], {wrapStyle: "wrap", rect: {left: 0, top: 0, width: 64, height: 100}});
  const result = layout(model);
  expect(result.lines.map(line => [line.text, line.width])).toEqual([["A ", 24], ["Hello ", 56], ["B", 8]]);
  expect(result.lines.map(line => line.baselineY)).toEqual([37, 54, 71]);
});
it("splits only overwide words by character and preserves CRLF and empty explicit lines", () => {
  const result = layout(cell([{text: "He", font: {bold: true}}, {text: "llo\r\n\r\nZ"}],
    {wrapStyle: "wrap", rect: {left: 0, top: 0, width: 32, height: 100}, verticalAlign: "top"}));
  expect(result.lines.map(line => [line.text, line.width, line.baselineY])).toEqual([["He", 24, 14.5], ["llo", 24, 31.5], ["", 0, 48.5], ["Z", 8, 65.5]]);
});
it("uses the tallest segment even when it is last, and sums line heights for vertical alignment", () => {
  const model = cell([{text: "a"}, {text: "B", font: {fontSize: 22}}, {text: "\nc"}], {verticalAlign: "bottom"});
  const result = layout(model);
  expect(result.lines.map(line => [line.text, line.width, line.baselineY])).toEqual([["aB", 24, 72], ["c", 8, 93.5]]);
});
it.each([1, 2])("keeps fractional superscript size and raises its baseline at scale %s", scale => {
  const model = cell([{text: "H"}, {text: "2", font: {vertAlign: "superscript"}}], {verticalAlign: "top"}, undefined, scale);
  expect(model.textRuns).toHaveLength(2);
  expect(model.textRuns![1].fontSize).toBeCloseTo(scale === 1 ? 7.333333333333333 : 14.666666666666666, 12);
  expect(model.textRuns![1].baselineShift).toBeCloseTo(scale === 1 ? 3.6666666666666665 : 7.333333333333333, 12);
  const records = paint(model).textPaints; expect(records).toHaveLength(2);
  expect(records[1].y - records[0].y).toBeCloseTo(scale === 1 ? -3.6666666666666665 : -7.333333333333333, 12);
});
it("lowers subscript while retaining the nominal line-height contribution", () => {
  const model = cell([{text: "x", font: {vertAlign: "subscript", fontSize: 22}}], {verticalAlign: "top"});
  expect(model.textRuns).toHaveLength(1);
  expect(model.textRuns![0]).toMatchObject({fontSize: 14.666666666666666, lineHeight: 34, baselineShift: -3.6666666666666665});
  expect(paint(model).textPaints[0].y).toBeCloseTo(24.333333333333332, 12);
});
it.each([
  {text: "Hello world\nZ", explicit: ["Hello world", "Z"], wrapped: ["Hello ", "world", "Z"], indented: ["Hello", " ", "world", "Z"]},
  {text: "  Hello world\nZ", explicit: ["  Hello world", "Z"], wrapped: ["  Hello", " world", "Z"], indented: ["  ", "Hello", " ", "world", "Z"]},
  {text: "Supercalifragilistic\nZ", explicit: ["Supercalifragilistic", "Z"], wrapped: ["Superca", "lifragi", "listic", "Z"], indented: ["Super", "calif", "ragil", "istic", "Z"]},
])("matches plain geometry for a fontless segment with $text", ({text, explicit, wrapped, indented}) => {
  for (const wrapStyle of ["overflow", "wrap", "clip"] as const) {
    for (const textAlign of ["left", "center", "right"] as const) {
      for (const indentLevel of [0, 1]) {
        const options = {wrapStyle, textAlign, indentLevel, rect: {left: 0, top: 0, width: 64, height: 100}, displayValue: text};
        const plain = cell(undefined, options), rich = cell([{text}], options);
        expect(layout(rich).lines.map(line => line.text)).toEqual(wrapStyle === "wrap" ? textAlign === "left" && indentLevel ? indented : wrapped : explicit);
        const summary = (model: CanvasCell) => layout(model).lines.map(line => [line.text, line.width, line.baselineY, line.left, line.right, line.unclippedLeft]);
        expect(summary(rich)).toEqual(summary(plain));
        const richPaints = paint(rich).textPaints, plainPaints = paint(plain).textPaints;
        expect(richPaints).toHaveLength(plainPaints.length);
        expect(richPaints.map(record => [record.text, record.x, record.y])).toEqual(layout(plain).lines.filter(line => line.text).map(line => [line.text, line.unclippedLeft, line.baselineY]));
      }
    }
  }
});
it.each([false, true])("separates rich and plain layouts in a shared cache, rich first = %s", richFirst => {
  const caches = createSheetCanvasPaintCaches(), ctx = new CanvasRasterFake(11);
  const plain = cell(undefined, {wrapStyle: "wrap", rect: {left: 0, top: 0, width: 50, height: 100}});
  const rich = cell([{text: "Hello", font: {bold: true}}], {wrapStyle: "wrap", rect: {left: 0, top: 0, width: 50, height: 100}});
  const results = (richFirst ? [rich, plain] : [plain, rich]).map(model => layout(model, caches, ctx).lines.map(line => [line.text, line.width]));
  expect(results).toEqual(richFirst ? [[["Hel", 36], ["lo", 24]], [["Hello", 40]]] : [[["Hello", 40]], [["Hel", 36], ["lo", 24]]]);
});
it("does not poison a later plain measurement after painting in the run font", () => {
  const caches = createSheetCanvasPaintCaches(), ctx = new CanvasRasterFake(11);
  paint(cell([{text: "Hello", font: {bold: true}}]), caches, ctx);
  const plain = cell(undefined, {font: "700 11px Arial"});
  expect(layout(plain, caches, ctx).lines.map(line => line.width)).toEqual([60]);
  expect(layout(cell(), caches, ctx).lines.map(line => line.width)).toEqual([40]);
});
it("suppresses the grid boundary under the rich width that the plain width does not reach", () => {
  const grid = buildGridLayoutMetrics({rows: 1, cols: 3, defaultColumnWidth: 100, defaultRowHeight: 100});
  const runs = [{text: "HelloHello", font: {bold: true}}];
  const rich = cell(runs), plain = {...rich, textRuns: undefined};
  expect([...getCanvasOverflowHiddenGridBoundaries(new CanvasRasterFake(11), createSheetCanvasPaintCaches(), grid, [rich])].map(([row, values]) => [row, [...values]])).toEqual([[0, [100]]]);
  expect([...getCanvasOverflowHiddenGridBoundaries(new CanvasRasterFake(11), createSheetCanvasPaintCaches(), grid, [plain])]).toEqual([]);
});
it("paints text, underline and strike in each segment's colour and metrics", () => {
  const ctx = paint(cell([{text: "He", font: {textColor: "#123456", underline: true, strikethrough: true}}, {text: "llo", font: {textColor: "#abcdef"}}]));
  expect(ctx.textPaints).toEqual([
    {text: "He", x: 4, y: 54, font: "400 11px Arial", color: "#123456", align: "left"},
    {text: "llo", x: 20, y: 54, font: "400 11px Arial", color: "#abcdef", align: "left"},
  ]);
  expect(ctx.paints).toEqual([
    {left: 4, top: 44, width: 16, height: 12, color: "#123456"},
    {left: 4, top: 50.5, width: 16, height: 1, color: "#123456"},
    {left: 4, top: 55.2, width: 16, height: 1, color: "#123456"},
    {left: 20, top: 44, width: 24, height: 12, color: "#abcdef"},
  ]);
});

it("aligns rich text over merged and centre-across rectangles with the same effective clip", () => {
  const runs = [{text: "He", font: {bold: true}}, {text: "llo"}];
  const merged = cell(runs, {bounds: {topLeft: {row: 0, col: 0}, bottomRight: {row: 0, col: 1}},
    rect: {left: 0, top: 0, width: 200, height: 100}, textAlign: "center", textClipRect: {left: 0, width: 200}});
  const across = cell(runs, {textAlign: "center", textLayoutRect: {left: 0, top: 0, width: 300, height: 100},
    centerAcrossRun: {left: 0, width: 300}, textClipRect: {left: 0, width: 300}});
  expect(layout(merged).clip).toEqual({left: 0, top: 0, width: 200, height: 100});
  expect(layout(across).clip).toEqual({left: 0, top: 0, width: 300, height: 100});
  expect(paint(merged).textPaints.map(record => [record.text, record.x])).toEqual([["He", 76], ["llo", 100]]);
  expect(paint(across).textPaints.map(record => [record.text, record.x])).toEqual([["He", 126], ["llo", 150]]);
});

// Disable width-cache hits so the work counter includes every candidate piece,
// rather than allowing repeated one-character strings to hide quadratic slicing.
class UncachedTextWidths extends Map<string, number> {
  override get(_key: string): number | undefined { return undefined; }
}
it.each(["AB", "A "])("wraps 8192 and 32768 alternating runs of %s with linear measured work", pattern => {
  const work: number[] = [];
  for (const [count, lineWidth] of [[8192, 40960], [32768, 163840]]) {
    class BoundedLayoutFake extends CanvasRasterFake {
      override measureText(text: string) {
        if (this.measurements >= count * 20) throw Error("Rich wrapping exceeded 20 measurements per character");
        return super.measureText(text);
      }
    }
    const ctx = new BoundedLayoutFake(11), caches = createSheetCanvasPaintCaches();
    caches.textWidths = new UncachedTextWidths();
    const runs = Array.from({length: count}, (_, i) => ({text: pattern[i % 2], font: {bold: i % 2 === 0}}));
    const result = layout(cell(runs, {wrapStyle: "wrap", verticalAlign: "top",
      rect: {left: 0, top: 0, width: lineWidth + 8, height: 100}}), caches, ctx);
    expect(result.lines).toHaveLength(2);
    expect(result.lines.map(line => [line.text, line.width, line.baselineY])).toEqual([
      [pattern.repeat(count / 4), lineWidth, 14.5], [pattern.repeat(count / 4), lineWidth, 31.5],
    ]);
    for (const line of result.lines) {
      expect(line.segments).toHaveLength(count / 2);
      expect(line.segments!.map(segment => [segment.text, segment.width, segment.x])).toEqual(
        Array.from({length: count / 2}, (_, i) => i % 2 ? [pattern[1], 8, (i - 1) * 10 + 12] : ["A", 12, i * 10]));
    }
    work.push(ctx.measurements);
  }
  expect(work).toHaveLength(2);
  expect(work[0]).toBeGreaterThan(0);
  expect(work[1] / work[0]).toBeLessThanOrEqual(6);
});
it.each(["wrap", "overflow"] as const)("uses base metrics and no paint for an empty explicit %s line inside a large run", wrapStyle => {
  const model = cell([{text: "A\n\n", font: {fontSize: 22}}, {text: "B"}], {verticalAlign: "top", wrapStyle});
  const result = layout(model);
  expect(result.lines).toHaveLength(3);
  expect(result.lines.map(line => [line.text, line.width, line.baselineY])).toEqual([
    ["A", 16, 27], ["", 0, 48.5], ["B", 8, 65.5],
  ]);
  expect(result.lines[1]).toMatchObject({lineHeight: 17, ascent: 10, descent: 2, segments: []});
  expect(paint(model).textPaints).toEqual([
    {text: "A", x: 4, y: 27, font: "400 22px Arial", color: "#111111", align: "left"},
    {text: "B", x: 4, y: 65.5, font: "400 11px Arial", color: "#111111", align: "left"},
  ]);
});
it.each([false, true])("separates two rich font weights in shared wrap caches, bold first = %s", boldFirst => {
  const caches = createSheetCanvasPaintCaches(), ctx = new CanvasRasterFake(11);
  const options = {wrapStyle: "wrap" as const, rect: {left: 0, top: 0, width: 50, height: 100}};
  const regular = cell([{text: "Hello", font: {bold: false}}], options);
  const bold = cell([{text: "Hello", font: {bold: true}}], options);
  const results = (boldFirst ? [bold, regular] : [regular, bold]).map(model => layout(model, caches, ctx).lines.map(line => [line.text, line.width]));
  expect(results).toHaveLength(2);
  expect(results).toEqual(boldFirst ? [[["Hel", 36], ["lo", 24]], [["Hello", 40]]] : [[["Hello", 40]], [["Hel", 36], ["lo", 24]]]);
});
it("paints different decorated sizes, families and italic with per-segment coordinates", () => {
  const ctx = paint(cell([
    {text: "A", font: {fontSize: 22, fontFamily: "Georgia", italic: true, textColor: "#123456", underline: true, strikethrough: true}},
    {text: "B", font: {fontSize: 11, fontFamily: "Arial", textColor: "#abcdef", underline: true, strikethrough: true}},
  ], {verticalAlign: "top"}));
  expect(ctx.textPaints).toEqual([
    {text: "A", x: 4, y: 27, font: "italic 400 22px Georgia", color: "#123456", align: "left"},
    {text: "B", x: 20, y: 27, font: "400 11px Arial", color: "#abcdef", align: "left"},
  ]);
  expect(ctx.paints).toEqual([
    {left: 4, top: 7, width: 16, height: 24, color: "#123456"},
    {left: 4, top: 20, width: 16, height: 1, color: "#123456"},
    {left: 4, top: 29.4, width: 16, height: 1, color: "#123456"},
    {left: 20, top: 17, width: 8, height: 12, color: "#abcdef"},
    {left: 20, top: 23.5, width: 8, height: 1, color: "#abcdef"},
    {left: 20, top: 28.2, width: 8, height: 1, color: "#abcdef"},
  ]);
});

it("retains a plain cached width and caches only whole runs while wrapping a large rich cell", () => {
  const caches = createSheetCanvasPaintCaches(), ctx = new CanvasRasterFake(11);
  expect(getTextWidth(ctx, caches.textWidths, "400 11px Arial", "sentinel")).toBe(64);
  expect([...caches.textWidths]).toEqual([["400 11px Arial:sentinel", 64]]);
  const runs = [{text: "many words ".repeat(2000), font: {bold: true}}, {text: "overwideword".repeat(2000)}];
  const result = layout(cell(runs, {wrapStyle: "wrap", rect: {left: 0, top: 0, width: 88, height: 100}}), caches, ctx);
  expect(result.lines).toHaveLength(6400);
  expect([...caches.textWidths]).toEqual([
    ["400 11px Arial:sentinel", 64],
    [`700 11px Arial:${"many words ".repeat(2000)}`, 264000],
    [`400 11px Arial:${"overwideword".repeat(2000)}`, 192000],
  ]);
});

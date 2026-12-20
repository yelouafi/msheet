import { describe, expect, it } from "vitest";
import { buildGridLayoutMetrics } from "@msheet/grid-layout";
import { createSheetCanvasPaintCaches, paintSheetCanvas } from "../sheet-canvas";
import { drawCellText, getCanvasCellPaintedTextLayout, getCanvasHiddenGridBoundaries } from "../sheet-canvas-cell-paint";
import type { CanvasCell } from "../sheet-canvas-types";
import { CanvasRasterFake } from "./canvas-raster-fake";

const layout = buildGridLayoutMetrics({cols: 4, rows: 2, defaultColumnWidth: 100, defaultRowHeight: 24});
const viewport = {width: 400, height: 48, scrollLeft: 0, scrollTop: 0};
function cell(col: number, overrides: Partial<CanvasCell> = {}): CanvasCell {
  return {
    bounds: {topLeft: {row: 0, col}, bottomRight: {row: 0, col}},
    rect: {left: col * 100, top: 0, width: 100, height: 24}, textClipRect: {left: 0, width: 400},
    displayValue: "", textAlign: "left", indentSide: "left", wrapStyle: "overflow", font: "400 12px sans-serif", fontSize: 12,
    lineHeight: 20, textColor: "#111", verticalAlign: "middle", underline: false, strikethrough: false,
    backgroundColor: null, backgroundPaintLayer: "under-grid", ...overrides,
  };
}
function paint(owner: CanvasCell, rowHeight = 24) {
  const canvas = new CanvasRasterFake();
  const cells = [0, 1, 2, 3].map(col => col === owner.bounds.topLeft.col ? owner
    : cell(col, {rect: {left: col * 100, top: 0, width: 100, height: rowHeight}}));
  paintSheetCanvas({canvas, caches: createSheetCanvasPaintCaches(), cells,
    layout: buildGridLayoutMetrics({cols: 4, rows: 2, defaultColumnWidth: 100, defaultRowHeight: rowHeight}),
    viewport: {...viewport, height: rowHeight * 2}, tables: []});
  return canvas;
}
function verticals(canvas: CanvasRasterFake) {
  return canvas.paints.filter(p => p.color === "#e5e7eb" && p.width === 1).map(p => p.left);
}

describe("overflow gridline segments", () => {
  it.each([
    {name: "Excel row 9 centred B", col: 1, text: "Alone in B9 wide text", align: "center" as const, expected: [300, 400]},
    {name: "Excel row 10 ending before B|C", col: 0, text: "Blocked by formula", align: "left" as const, expected: [200, 300, 400]},
    {name: "Excel row 13 overflowing left", col: 2, text: "Right aligned long text", align: "right" as const, expected: [100, 300, 400]},
    {name: "text ending exactly at a boundary", col: 0, text: "123456789012", align: "left" as const, expected: [100, 200, 300, 400]},
    {name: "centred text fitting a wide clip", col: 1, text: "Fits", align: "center" as const, expected: [100, 200, 300, 400]},
  ])("draws literal boundaries for $name", ({col, text, align, expected}) => {
    const canvas = paint(cell(col, {displayValue: text, textAlign: align}));
    expect(verticals(canvas)).toEqual(expected);
    expect(canvas.paints.filter(p => p.color === "#e5e7eb" && p.height === 1).map(p => p.top)).toEqual([24, 24, 24, 24]);
    expect(canvas.texts).toHaveLength(1);
  });

  it("keeps blocked right-aligned text at its right anchor with the end visible", () => {
    const blocked = paint(cell(0, {displayValue: "A long heading across cells", textClipRect: {left: 0, width: 200}}));
    expect(verticals(blocked)).toEqual([200, 300, 400]);
    const right = paint(cell(1, {displayValue: "A long heading across cells", textAlign: "right", textClipRect: {left: 100, width: 100}}));
    expect(verticals(right)).toEqual([100, 200, 300, 400]);
    expect(right.texts).toEqual([{text: "A long heading across cells", x: 196, align: "right"}]);
    expect(right.pixels).toHaveLength(19200);
    expect(right.pixels[6 * 400 + 101]).toBe("#111");
    expect(right.pixels[6 * 400 + 195]).toBe("#111");
    expect(right.pixels[6 * 400 + 196]).toBe("#fff");
    expect(right.pixels[6 * 400 + 204]).toBe("#fff");
  });

  it("keeps gridlines when a long second line is vertically clipped and leaves clip and wrap gridlines alone", () => {
    expect(verticals(paint(cell(1, {displayValue: "Fits\nAlone in B9 wide text", textAlign: "center"})))).toEqual([100, 200, 300, 400]);
    for (const wrapStyle of ["wrap", "clip"] as const) {
      expect(verticals(paint(cell(1, {displayValue: "Alone in B9 wide text", wrapStyle, textClipRect: {left: 100, width: 100}})))).toEqual([100, 200, 300, 400]);
    }
  });

  it("keeps all boundaries for an invisible third line in a fixed 24px top-aligned row", () => {
    const canvas = paint(cell(0, {displayValue: "Fits\n\nA very long invisible third line", verticalAlign: "top"}));
    expect(verticals(canvas)).toEqual([100, 200, 300, 400]);
    expect(canvas.pixels).toHaveLength(19200);
    expect(canvas.pixels.filter((color, index) => color === "#111" && index % 400 >= 100)).toHaveLength(0);
    expect(canvas.pixels[6 * 400 + 4]).toBe("#111");
  });

  it("unions visible multiline overflow including a long first line and short last line in a tall row", () => {
    const canvas = paint(cell(1, {displayValue: "Alone in B9 wide text\nFits", textAlign: "center",
      verticalAlign: "top", rect: {left: 100, top: 0, width: 100, height: 64}}), 64);
    expect(verticals(canvas)).toEqual([300, 400]);
    expect(canvas.texts).toHaveLength(2);
    expect(canvas.pixels).toHaveLength(51200);
    expect(canvas.pixels[6 * 400 + 99]).toBe("#111");
    expect(canvas.pixels[6 * 400 + 201]).toBe("#111");
    expect(canvas.pixels[26 * 400 + 99]).toBe("#fff");
  });

  it("suppresses boundaries when a long second line is only partly visible at the bottom clip", () => {
    const canvas = paint(cell(0, {displayValue: "Fits\nA very long visible second line", verticalAlign: "top",
      rect: {left: 0, top: 0, width: 100, height: 28}}), 28);
    expect(verticals(canvas)).toEqual([300, 400]);
    expect(canvas.pixels).toHaveLength(22400);
    expect(canvas.pixels[27 * 400 + 101]).toBe("#111");
    expect(canvas.pixels[28 * 400 + 101]).toBe("#e5e7eb");
    expect(canvas.pixels[29 * 400 + 101]).toBe("#fff");
  });
  it("sets each font before background measurement and shares anchors with text-only paint without remeasurement", () => {
    const canvas = new CanvasRasterFake(), caches = createSheetCanvasPaintCaches();
    const cells = [cell(0, {displayValue: "Regular", textClipRect: {left: 0, width: 100}}),
      cell(1, {displayValue: "Bold text", textAlign: "center", font: "700 12px sans-serif"}), cell(2), cell(3)];
    const paint = () => paintSheetCanvas({canvas, caches, cells, layout, viewport, tables: []});
    paint();
    expect(verticals(canvas)).toEqual([300, 400]); // bold width=108, span [96,204].
    expect(canvas.texts).toEqual([{text: "Regular", x: 4, align: "left"}, {text: "Bold text", x: 150, align: "center"}]);
    const textOnly = new CanvasRasterFake(), freshCaches = createSheetCanvasPaintCaches();
    for (const item of cells) drawCellText(textOnly, freshCaches.textLayout, freshCaches.fontMetrics, freshCaches.textWidths, item, 0, 0);
    expect(textOnly.texts).toEqual(canvas.texts);
    expect([...caches.textWidths.values()]).toEqual([108, 56]);
    expect([...freshCaches.textWidths.values()]).toEqual([56, 108]);
    const measured = canvas.measurements;
    expect(measured).toBe(4);
    paint();
    expect(canvas.measurements).toBe(4);
    expect(canvas.measurements).toBe(measured);
  });

  it("shares indent, icon-slot and clipped line extents with text drawing", () => {
    const ctx = new CanvasRasterFake(), caches = createSheetCanvasPaintCaches();
    const indented = cell(1, {displayValue: "Overflow text", indentLevel: 2});
    const withIcon = cell(1, {displayValue: "Overflow text", textAlign: "right",
      iconSet: {iconSet: "3Arrows", iconIndex: 1, showValue: true}});
    expect(getCanvasCellPaintedTextLayout(ctx, caches, indented)).toMatchObject({
      clip: {left: 0, width: 400}, lines: [{anchorX: 128, left: 128, right: 232, width: 104}],
    });
    expect(getCanvasCellPaintedTextLayout(ctx, caches, withIcon)).toMatchObject({
      clip: {left: 120, width: 280}, lines: [{anchorX: 196, left: 120, right: 196, unclippedLeft: 92}],
    });
  });

  it("compares strict unsnapped boundaries for per-row run spans", () => {
    const fractional = {...layout, columnBoundaries: [0, 100.25, 200.25, 300.25, 400]};
    const hidden = getCanvasHiddenGridBoundaries(fractional, new Map([
      [0, [{left: 100.2, right: 100.3}]],
      [1, [{left: 100.25, right: 200.25}]],
    ]));
    expect(hidden.size).toBe(1);
    expect([...hidden.entries()].map(([row, xs]) => [row, [...xs]])).toEqual([[0, [100.25]]]);
  });

});

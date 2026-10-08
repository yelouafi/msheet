import { describe, expect, it } from "vitest";
import type { GridLayoutMetrics } from "@msheet/grid-layout";
import {
  HEADER_THIN_STROKE_WIDTH,
  paintColumnHeaderCanvas,
  paintCornerHeaderCanvas,
  paintRowHeaderCanvas,
} from "../header-canvas";
import type {
  GridCanvasContext2D,
  GridCanvasSurface,
  GridCanvasTextAlign,
  GridCanvasTextBaseline,
  GridCanvasTextMetrics,
} from "../canvas";

type CanvasOperation =
  | { type: "clearRect"; height: number; width: number; x: number; y: number }
  | { type: "fillRect"; fillStyle: unknown; height: number; width: number; x: number; y: number }
  | { type: "fillText"; fillStyle: unknown; text: string; x: number; y: number }
  | { type: "setTransform"; a: number; d: number };

const chrome = {
  columnHeaderHeight: 24,
  rowHeaderWidth: 50,
};

const layout: GridLayoutMetrics = {
  columnBoundaries: [0, 100, 200, 300],
  height: 60,
  rowBoundaries: [0, 20, 40, 60],
  width: 300,
};

describe("header canvas renderer", () => {
  it("sizes the corner canvas and paints chrome strokes", () => {
    const { canvas, ctx } = createCanvasHarness();

    paintCornerHeaderCanvas({
      canvas,
      canvasHeight: chrome.columnHeaderHeight + HEADER_THIN_STROKE_WIDTH,
      canvasWidth: chrome.rowHeaderWidth + HEADER_THIN_STROKE_WIDTH,
      chrome,
      pixelRatio: 2,
    });

    expect(canvas.width).toBe(102);
    expect(canvas.height).toBe(50);
    expect(ctx.operations).toContainEqual({ type: "setTransform", a: 2, d: 2 });
    expect(ctx.operations).toContainEqual({
      type: "fillRect",
      fillStyle: "#f9fafb",
      height: 24,
      width: 50,
      x: 0,
      y: 0,
    });
  });

  it("paints selected column headers from renderer-owned inputs", () => {
    const { canvas, ctx } = createCanvasHarness();

    paintColumnHeaderCanvas({
      canvas,
      canvasHeight: chrome.columnHeaderHeight + HEADER_THIN_STROKE_WIDTH,
      canvasWidth: 301,
      chrome,
      layout,
      pixelRatio: 1,
      selection: {
        ranges: [{
          start: { col: 1, row: 0 },
          end: { col: 1, row: 2 },
        }],
      },
      surfaceWidth: 300,
      viewport: { scrollLeft: 0 },
      visibleWindow: {
        colEnd: 2,
        colStart: 0,
        rowEnd: 2,
        rowStart: 0,
      },
    });

    expect(ctx.operations).toContainEqual({
      type: "fillRect",
      fillStyle: "#dbeafe",
      height: 24,
      width: 100,
      x: 100,
      y: 0,
    });
    expect(ctx.operations).toContainEqual({
      type: "fillText",
      fillStyle: "#1d4ed8",
      text: "B",
      x: 150,
      y: 12,
    });
  });

  it("paints selected row headers with vertical scroll offsets", () => {
    const { canvas, ctx } = createCanvasHarness();

    paintRowHeaderCanvas({
      canvas,
      canvasHeight: 61,
      canvasWidth: chrome.rowHeaderWidth + HEADER_THIN_STROKE_WIDTH,
      chrome,
      layout,
      pixelRatio: 1,
      selection: {
        ranges: [{
          start: { col: 0, row: 2 },
          end: { col: 1, row: 2 },
        }],
      },
      surfaceHeight: 60,
      viewport: { scrollTop: 20 },
      visibleWindow: {
        colEnd: 2,
        colStart: 0,
        rowEnd: 2,
        rowStart: 1,
      },
    });

    expect(ctx.operations).toContainEqual({
      type: "fillRect",
      fillStyle: "#dbeafe",
      height: 20,
      width: 50,
      x: 0,
      y: 20,
    });
    expect(ctx.operations).toContainEqual({
      type: "fillText",
      fillStyle: "#1d4ed8",
      text: "3",
      x: 25,
      y: 30,
    });
  });

  it("reserves outline gutters and keeps header labels in the label bands", () => {
    const columnHarness = createCanvasHarness();
    const outlineChrome = {
      columnHeaderHeight: 60,
      columnOutlineGutterHeight: 36,
      rowHeaderWidth: 86,
      rowOutlineGutterWidth: 36,
    };
    paintColumnHeaderCanvas({
      canvas: columnHarness.canvas,
      canvasHeight: 61,
      canvasWidth: 301,
      chrome: outlineChrome,
      layout,
      selection: { ranges: [] },
      surfaceWidth: 300,
      viewport: { scrollLeft: 0 },
      visibleWindow: { colEnd: 2, colStart: 0, rowEnd: 2, rowStart: 0 },
    });
    expect(columnHarness.ctx.operations).toContainEqual({
      type: "fillText",
      fillStyle: "#4b5563",
      text: "A",
      x: 50,
      y: 48,
    });

    const rowHarness = createCanvasHarness();
    paintRowHeaderCanvas({
      canvas: rowHarness.canvas,
      canvasHeight: 61,
      canvasWidth: 87,
      chrome: outlineChrome,
      layout,
      selection: { ranges: [] },
      surfaceHeight: 60,
      viewport: { scrollTop: 0 },
      visibleWindow: { colEnd: 2, colStart: 0, rowEnd: 2, rowStart: 0 },
    });
    expect(rowHarness.ctx.operations).toContainEqual({
      type: "fillText",
      fillStyle: "#4b5563",
      text: "1",
      x: 61,
      y: 10,
    });
  });
});

function createCanvasHarness(): { canvas: GridCanvasSurface; ctx: FakeCanvasContext } {
  const ctx = new FakeCanvasContext();
  return {
    canvas: {
      height: 0,
      width: 0,
      getContext: () => ctx,
    },
    ctx,
  };
}

class FakeCanvasContext implements GridCanvasContext2D {
  fillStyle: unknown = "#000";
  font = "";
  lineWidth = 1;
  operations: CanvasOperation[] = [];
  strokeStyle: unknown = "#000";
  textAlign: GridCanvasTextAlign = "left";
  textBaseline: GridCanvasTextBaseline = "alphabetic";

  arc(): void {}

  beginPath(): void {}

  clearRect(x: number, y: number, width: number, height: number): void {
    this.operations.push({ type: "clearRect", height, width, x, y });
  }

  clip(): void {}

  closePath(): void {}

  fill(): void {}

  fillRect(x: number, y: number, width: number, height: number): void {
    this.operations.push({ type: "fillRect", fillStyle: this.fillStyle, height, width, x, y });
  }

  fillText(text: string, x: number, y: number): void {
    this.operations.push({ type: "fillText", fillStyle: this.fillStyle, text, x, y });
  }

  lineTo(): void {}

  measureText(text: string): GridCanvasTextMetrics {
    return { width: text.length * 8 };
  }

  moveTo(): void {}

  quadraticCurveTo(): void {}

  rect(): void {}

  restore(): void {}

  save(): void {}

  setLineDash(): void {}

  setTransform(a: number, _b: number, _c: number, d: number): void {
    this.operations.push({ type: "setTransform", a, d });
  }

  stroke(): void {}

  translate(): void {}
}

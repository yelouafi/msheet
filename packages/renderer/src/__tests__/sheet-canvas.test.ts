import { describe, expect, it } from "vitest";
import type { GridLayoutMetrics } from "@msheet/grid-layout";
import {
  createSheetCanvasPaintCaches,
  paintSheetCanvas,
  paintSheetCanvasCellBackgroundsContext,
} from "../sheet-canvas";
import { drawCellIconSet } from "../sheet-canvas-cell-paint";
import {
  TABLE_ACTIVE_BORDER,
  TABLE_HEADER_FILL,
  type CanvasCell,
  type CanvasTableRegion,
} from "../sheet-canvas-types";
import type {
  GridCanvasContext2D,
  GridCanvasSurface,
  GridCanvasTextAlign,
  GridCanvasTextBaseline,
  GridCanvasTextMetrics,
} from "../canvas";

type CanvasOperation =
  | { type: "clearRect"; height: number; width: number; x: number; y: number }
  | { type: "fill"; fillStyle: unknown; points: ReadonlyArray<readonly [number, number]> }
  | { type: "fillRect"; fillStyle: unknown; height: number; width: number; x: number; y: number }
  | { type: "fillText"; fillStyle: unknown; text: string; x: number; y: number }
  | { type: "rect"; height: number; width: number; x: number; y: number }
  | { type: "setTransform"; a: number; d: number };

const layout: GridLayoutMetrics = {
  columnBoundaries: [0, 100, 200],
  height: 40,
  rowBoundaries: [0, 20, 40],
  width: 200,
};

describe("sheet canvas renderer", () => {
  it("creates isolated paint caches", () => {
    const first = createSheetCanvasPaintCaches();
    const second = createSheetCanvasPaintCaches();

    expect(first).toEqual({
      fontMetrics: new Map(),
      textLayout: new Map(),
      textWidths: new Map(),
    });
    expect(first.fontMetrics).not.toBe(second.fontMetrics);
    expect(first.textLayout).not.toBe(second.textLayout);
    expect(first.textWidths).not.toBe(second.textWidths);
  });

  it("suppresses worksheet grid strokes without suppressing table borders", () => {
    const { canvas, ctx } = createCanvasHarness();
    const cell: CanvasCell = {
      backgroundColor: null,
      backgroundPaintLayer: "under-grid",
      bounds: {
        topLeft: { col: 0, row: 0 },
        bottomRight: { col: 0, row: 0 },
      },
      displayValue: "",
      font: "400 12px sans-serif",
      fontSize: 12,
      lineHeight: 20,
      rect: { height: 20, left: 0, top: 0, width: 100 },
      strikethrough: false,
      textAlign: "left",
      textClipRect: { left: 0, width: 100 },
      textColor: "#111",
      underline: false,
      verticalAlign: "middle",
      wrapStyle: "overflow",
    };

    paintSheetCanvas({
      caches: createSheetCanvasPaintCaches(),
      canvas,
      cells: [cell],
      layout,
      showGridlines: false,
      tables: [{
        active: true,
        bounds: cell.bounds,
        id: "table-1",
        name: "Table1",
        showTotals: false,
      }],
      viewport: { height: 40, scrollLeft: 0, scrollTop: 0, width: 200 },
    });

    expect(ctx.operations.some((operation) =>
      operation.type === "fillRect" && operation.fillStyle === "#e5e7eb"
    )).toBe(false);
    expect(ctx.operations.some((operation) =>
      operation.type === "fillRect" && operation.fillStyle === TABLE_ACTIVE_BORDER
    )).toBe(true);
  });

  it("restores the leading gridline halves erased by incremental cell clearing", () => {
    const { ctx } = createCanvasHarness();
    const cell: CanvasCell = {
      backgroundColor: null,
      backgroundPaintLayer: "under-grid",
      bounds: {
        topLeft: { col: 1, row: 1 },
        bottomRight: { col: 1, row: 1 },
      },
      displayValue: "",
      font: "400 12px sans-serif",
      fontSize: 12,
      lineHeight: 20,
      rect: { height: 20, left: 100, top: 20, width: 100 },
      strikethrough: false,
      textAlign: "left",
      textClipRect: { left: 100, width: 100 },
      textColor: "#111",
      underline: false,
      verticalAlign: "middle",
      wrapStyle: "overflow",
    };

    paintSheetCanvasCellBackgroundsContext(
      ctx,
      layout,
      [cell],
      { height: 40, scrollLeft: 0, scrollTop: 0, width: 200 },
      2,
    );

    expect(ctx.operations).toContainEqual({
      type: "fillRect",
      fillStyle: "#e5e7eb",
      height: 0.5,
      width: 100,
      x: 100,
      y: 20,
    });
    expect(ctx.operations).toContainEqual({
      type: "fillRect",
      fillStyle: "#e5e7eb",
      height: 20,
      width: 0.5,
      x: 100,
      y: 20,
    });
  });

  it("sizes the canvas and paints cells, data bars, text, and table borders", () => {
    const { canvas, ctx } = createCanvasHarness();
    const cells: CanvasCell[] = [
      {
        backgroundColor: TABLE_HEADER_FILL,
        backgroundPaintLayer: "under-grid",
        bounds: {
          topLeft: { col: 0, row: 0 },
          bottomRight: { col: 0, row: 0 },
        },
        displayValue: "Product",
        font: "400 12px sans-serif",
        fontSize: 12,
        lineHeight: 20,
        rect: { height: 20, left: 0, top: 0, width: 100 },
        strikethrough: false,
        textAlign: "left",
        textClipRect: { left: 0, width: 100 },
        textColor: "#fff",
        underline: false,
        verticalAlign: "middle",
        wrapStyle: "overflow",
      },
      {
        backgroundColor: "#fee",
        backgroundPaintLayer: "over-grid",
        bounds: {
          topLeft: { col: 1, row: 1 },
          bottomRight: { col: 1, row: 1 },
        },
        dataBar: {
          axisColor: "#666",
          axisRatio: 0,
          color: "#4f86f7",
          direction: "positive",
          ratio: 0.5,
          showValue: true,
        },
        displayValue: "42",
        font: "400 12px sans-serif",
        fontSize: 12,
        lineHeight: 20,
        rect: { height: 20, left: 100, top: 20, width: 100 },
        strikethrough: false,
        textAlign: "right",
        textClipRect: { left: 100, width: 100 },
        textColor: "#111",
        underline: true,
        verticalAlign: "middle",
        wrapStyle: "overflow",
      },
    ];
    const tables: CanvasTableRegion[] = [{
      active: true,
      bounds: {
        topLeft: { col: 0, row: 0 },
        bottomRight: { col: 1, row: 1 },
      },
      id: "table-1",
      name: "Table1",
      showTotals: false,
    }];

    paintSheetCanvas({
      caches: createSheetCanvasPaintCaches(),
      canvas,
      cells,
      layout,
      pixelRatio: 2,
      tables,
      viewport: {
        height: 40,
        scrollLeft: 0,
        scrollTop: 0,
        width: 200,
      },
    });

    expect(canvas.width).toBe(400);
    expect(canvas.height).toBe(80);
    expect(ctx.operations).toContainEqual({ type: "setTransform", a: 2, d: 2 });
    expect(ctx.operations).toContainEqual({
      type: "fillRect",
      fillStyle: TABLE_HEADER_FILL,
      height: 20,
      width: 100,
      x: 0,
      y: 0,
    });
    expect(ctx.operations).toContainEqual({
      type: "fillRect",
      fillStyle: "#4f86f7",
      height: 14,
      width: 48,
      x: 102,
      y: 23,
    });
    expect(ctx.operations).toContainEqual({
      type: "fillText",
      fillStyle: "#fff",
      text: "Product",
      x: 4,
      y: 16,
    });
    expect(ctx.operations.some((operation) =>
      operation.type === "fillRect" && operation.fillStyle === TABLE_ACTIVE_BORDER
    )).toBe(true);
  });

  it("paints checked checkbox cells without painting their boolean text", () => {
    const { canvas, ctx } = createCanvasHarness();
    const checkboxCell: CanvasCell = {
      backgroundColor: null,
      backgroundPaintLayer: "under-grid",
      bounds: {
        topLeft: { col: 0, row: 0 },
        bottomRight: { col: 0, row: 0 },
      },
      checkbox: {
        coord: { row: 0, col: 0 },
        input: "TRUE",
        ruleId: "dv-1",
        sheetId: "sheet-1",
        state: "checked",
        toggleCommand: {
          kind: "session.toggleCheckbox",
          ruleId: "dv-1",
          sheetId: "sheet-1",
          coord: { row: 0, col: 0 },
        },
        value: true,
      },
      displayValue: "",
      font: "400 12px sans-serif",
      fontSize: 12,
      lineHeight: 20,
      rect: { height: 20, left: 0, top: 0, width: 100 },
      strikethrough: false,
      textAlign: "center",
      textClipRect: { left: 0, width: 100 },
      textColor: "#000",
      underline: false,
      verticalAlign: "middle",
      wrapStyle: "overflow",
    };

    paintSheetCanvas({
      caches: createSheetCanvasPaintCaches(),
      canvas,
      cells: [checkboxCell],
      layout,
      tables: [],
      viewport: { height: 40, scrollLeft: 0, scrollTop: 0, width: 200 },
    });

    expect(ctx.operations.some((operation) =>
      operation.type === "fillRect" && operation.fillStyle === "#15803d"
    )).toBe(true);
    expect(ctx.operations.some((operation) =>
      operation.type === "fillText" && operation.text === "TRUE"
    )).toBe(false);

    ctx.operations.length = 0;
    paintSheetCanvas({
      caches: createSheetCanvasPaintCaches(),
      canvas,
      cells: [{
        ...checkboxCell,
        checkbox: { ...checkboxCell.checkbox!, input: "maybe", state: "invalid", value: null },
        displayValue: "maybe",
      }],
      layout,
      tables: [],
      viewport: { height: 40, scrollLeft: 0, scrollTop: 0, width: 200 },
    });
    expect(ctx.operations.some((operation) =>
      operation.type === "fillText" && operation.text === "maybe"
    )).toBe(true);
  });

  it("paints icon sets and reserves their leading text slot", () => {
    const { canvas, ctx } = createCanvasHarness();
    const cell: CanvasCell = {
      backgroundColor: null,
      backgroundPaintLayer: "under-grid",
      bounds: { topLeft: { col: 0, row: 0 }, bottomRight: { col: 0, row: 0 } },
      displayValue: "High",
      font: "400 12px sans-serif",
      fontSize: 12,
      iconSet: { iconSet: "3Arrows", iconIndex: 2, showValue: true },
      lineHeight: 20,
      rect: { height: 20, left: 0, top: 0, width: 100 },
      strikethrough: false,
      textAlign: "left",
      textClipRect: { left: 0, width: 100 },
      textColor: "#000",
      underline: false,
      verticalAlign: "middle",
      wrapStyle: "overflow",
    };

    paintSheetCanvas({
      caches: createSheetCanvasPaintCaches(),
      canvas,
      cells: [cell],
      layout,
      tables: [],
      viewport: { height: 40, scrollLeft: 0, scrollTop: 0, width: 200 },
    });

    const arrow = ctx.operations.find((operation) => operation.type === "fill");
    expect(arrow).toMatchObject({ fillStyle: "#16a34a", type: "fill" });
    if (arrow?.type !== "fill") throw new Error("Expected a filled arrow path");
    expect(arrow.points).toHaveLength(7);
    expect(arrow.points[0]![1]).toBe(Math.min(...arrow.points.map((point) => point[1])));
    expect(ctx.operations).toContainEqual(expect.objectContaining({
      type: "fillText",
      text: "High",
      x: 22,
    }));
  });

  it("paints all arrow-set directions as directional silhouettes", () => {
    const { ctx } = createCanvasHarness();
    const cell: CanvasCell = {
      backgroundColor: null,
      backgroundPaintLayer: "under-grid",
      bounds: { topLeft: { col: 0, row: 0 }, bottomRight: { col: 0, row: 0 } },
      displayValue: "",
      font: "400 12px sans-serif",
      fontSize: 12,
      iconSet: { iconSet: "3Arrows", iconIndex: 0, showValue: false },
      lineHeight: 20,
      rect: { height: 20, left: 0, top: 0, width: 100 },
      strikethrough: false,
      textAlign: "left",
      textClipRect: { left: 0, width: 100 },
      textColor: "#000",
      underline: false,
      verticalAlign: "middle",
      wrapStyle: "overflow",
    };

    for (const expected of [
      { color: "#dc2626", direction: "down", iconIndex: 0 },
      { color: "#eab308", direction: "right", iconIndex: 1 },
      { color: "#16a34a", direction: "up", iconIndex: 2 },
    ] as const) {
      ctx.operations.length = 0;
      drawCellIconSet(ctx, {
        ...cell,
        iconSet: { ...cell.iconSet!, iconIndex: expected.iconIndex },
      }, 0, 0);

      const operation = ctx.operations.find((entry) => entry.type === "fill");
      if (operation?.type !== "fill") throw new Error("Expected a filled arrow path");
      const [tip] = operation.points;
      const xs = operation.points.map(([x]) => x);
      const ys = operation.points.map(([, y]) => y);

      expect(operation.fillStyle).toBe(expected.color);
      expect(operation.points).toHaveLength(7);
      if (expected.direction === "down") expect(tip![1]).toBe(Math.max(...ys));
      if (expected.direction === "right") expect(tip![0]).toBe(Math.max(...xs));
      if (expected.direction === "up") expect(tip![1]).toBe(Math.min(...ys));
    }
  });

  it("reuses measured text widths across paints", () => {
    const { canvas, ctx } = createCanvasHarness();
    const caches = createSheetCanvasPaintCaches();
    const cell: CanvasCell = {
      backgroundColor: null,
      backgroundPaintLayer: "under-grid",
      bounds: {
        topLeft: { col: 0, row: 0 },
        bottomRight: { col: 0, row: 0 },
      },
      displayValue: "Repeated text",
      font: "400 12px sans-serif",
      fontSize: 12,
      lineHeight: 20,
      rect: { height: 20, left: 0, top: 0, width: 100 },
      strikethrough: false,
      textAlign: "left",
      textClipRect: { left: 0, width: 100 },
      textColor: "#000",
      underline: false,
      verticalAlign: "middle",
      wrapStyle: "overflow",
    };
    const paint = () => paintSheetCanvas({
      caches,
      canvas,
      cells: [cell],
      layout,
      tables: [],
      viewport: { height: 40, scrollLeft: 0, scrollTop: 0, width: 200 },
    });

    paint();
    const firstMeasureCount = ctx.measureTextCount;
    paint();

    expect(firstMeasureCount).toBeGreaterThan(0);
    expect(ctx.measureTextCount).toBe(firstMeasureCount);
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
  measureTextCount = 0;
  operations: CanvasOperation[] = [];
  strokeStyle: unknown = "#000";
  textAlign: GridCanvasTextAlign = "left";
  textBaseline: GridCanvasTextBaseline = "alphabetic";
  private currentPath: Array<readonly [number, number]> = [];

  arc(): void {}

  beginPath(): void {
    this.currentPath = [];
  }

  clearRect(x: number, y: number, width: number, height: number): void {
    this.operations.push({ type: "clearRect", height, width, x, y });
  }

  clip(): void {}

  closePath(): void {}

  fill(): void {
    this.operations.push({
      type: "fill",
      fillStyle: this.fillStyle,
      points: [...this.currentPath],
    });
  }

  fillRect(x: number, y: number, width: number, height: number): void {
    this.operations.push({ type: "fillRect", fillStyle: this.fillStyle, height, width, x, y });
  }

  fillText(text: string, x: number, y: number): void {
    this.operations.push({ type: "fillText", fillStyle: this.fillStyle, text, x, y });
  }

  lineTo(x: number, y: number): void {
    this.currentPath.push([x, y]);
  }

  measureText(text: string): GridCanvasTextMetrics {
    this.measureTextCount += 1;
    return {
      actualBoundingBoxAscent: 10,
      actualBoundingBoxDescent: 2,
      fontBoundingBoxAscent: 10,
      fontBoundingBoxDescent: 2,
      width: text.length * 8,
    };
  }

  moveTo(x: number, y: number): void {
    this.currentPath.push([x, y]);
  }

  quadraticCurveTo(): void {}

  rect(x: number, y: number, width: number, height: number): void {
    this.operations.push({ type: "rect", height, width, x, y });
  }

  restore(): void {}

  save(): void {}

  setLineDash(): void {}

  setTransform(a: number, _b: number, _c: number, d: number): void {
    this.operations.push({ type: "setTransform", a, d });
  }

  stroke(): void {}

  translate(): void {}
}

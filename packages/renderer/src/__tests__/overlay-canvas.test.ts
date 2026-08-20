import { describe, expect, it } from "vitest";
import { paintOverlayCanvas } from "../overlay-canvas";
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
  | { type: "fillText"; fillStyle: unknown; font: string; text: string; x: number; y: number }
  | { type: "setTransform"; a: number; d: number };

describe("overlay canvas renderer", () => {
  it("paints solid and dashed overlay commands without relying on canvas dash APIs", () => {
    const { canvas, ctx } = createCanvasHarness();

    paintOverlayCanvas({
      canvas,
      commands: [
        {
          color: "#111827",
          kind: "line",
          axis: "horizontal",
          lineStyle: "solid",
          rect: { left: 10, top: 20, width: 30, height: 2 },
          width: 2,
        },
        {
          color: "#2563eb",
          kind: "line",
          axis: "vertical",
          lineStyle: "dashed",
          rect: { left: 40, top: 10, width: 2, height: 18 },
          width: 2,
        },
        {
          color: "#fff",
          font: "600 10px sans-serif",
          kind: "text",
          rect: { left: 4, top: 4, width: 30, height: 12 },
          text: "COPY",
        },
      ],
      height: 50,
      pixelRatio: 2,
      width: 80,
    });

    expect(canvas.width).toBe(160);
    expect(canvas.height).toBe(100);
    expect(ctx.operations).toContainEqual({ type: "setTransform", a: 2, d: 2 });
    expect(ctx.operations).toContainEqual({
      type: "fillRect",
      fillStyle: "#111827",
      height: 2,
      width: 30,
      x: 10,
      y: 20,
    });
    expect(ctx.operations).toContainEqual({
      type: "fillRect",
      fillStyle: "#2563eb",
      height: 6,
      width: 2,
      x: 40,
      y: 10,
    });
    expect(ctx.operations).toContainEqual({
      type: "fillText",
      fillStyle: "#fff",
      font: "600 10px sans-serif",
      text: "COPY",
      x: 19,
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
    this.operations.push({
      type: "fillText",
      fillStyle: this.fillStyle,
      font: this.font,
      text,
      x,
      y,
    });
  }

  lineTo(): void {}

  measureText(): GridCanvasTextMetrics {
    return { width: 0 };
  }

  moveTo(): void {}

  quadraticCurveTo(): void {}

  rect(): void {}

  restore(): void {}

  save(): void {}

  setLineDash(): void {
    throw new Error("setLineDash should not be used for overlay commands");
  }

  setTransform(a: number, _b: number, _c: number, d: number): void {
    this.operations.push({ type: "setTransform", a, d });
  }

  stroke(): void {}

  translate(): void {}
}

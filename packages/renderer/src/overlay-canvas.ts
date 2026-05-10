import type { LayoutRect } from "@msheet/grid-layout";
import {
  prepareGridCanvasContext,
  type GridCanvasContext2D,
  type GridCanvasSurface,
} from "./canvas";

export type OverlayLineStyle = "solid" | "dashed" | "dotted" | "double";
export type OverlayStrokeAxis = "horizontal" | "vertical";

export type OverlayCanvasCommand =
  | {
      color: string;
      kind: "fillRect";
      rect: LayoutRect;
    }
  | {
      axis: OverlayStrokeAxis;
      color: string;
      kind: "line";
      lineStyle: OverlayLineStyle;
      rect: LayoutRect;
      width: number;
    }
  | {
      color: string;
      kind: "strokeRect";
      rect: LayoutRect;
      width: number;
    }
  | {
      color: string;
      font?: string;
      kind: "text";
      rect: LayoutRect;
      text: string;
    };

export interface OverlayCanvasPaintInput {
  canvas: GridCanvasSurface;
  commands: readonly OverlayCanvasCommand[];
  height: number;
  pixelRatio?: number;
  width: number;
}

export function paintOverlayCanvas({
  canvas,
  commands,
  height,
  pixelRatio = 1,
  width,
}: OverlayCanvasPaintInput) {
  const ctx = prepareGridCanvasContext({
    canvas,
    height,
    pixelRatio,
    width,
  });
  if (!ctx) return;

  paintOverlayCanvasContext(ctx, commands);
}

export function paintOverlayCanvasContext(
  ctx: GridCanvasContext2D,
  commands: readonly OverlayCanvasCommand[],
) {
  for (const command of commands) {
    if (command.kind === "fillRect") {
      ctx.fillStyle = command.color;
      ctx.fillRect(command.rect.left, command.rect.top, command.rect.width, command.rect.height);
      continue;
    }

    if (command.kind === "strokeRect") {
      drawStrokeRect(ctx, command.rect, command.color, command.width);
      continue;
    }

    if (command.kind === "text") {
      drawText(ctx, command);
      continue;
    }

    drawLine(ctx, command);
  }
}

function drawText(
  ctx: GridCanvasContext2D,
  command: Extract<OverlayCanvasCommand, { kind: "text" }>,
) {
  const previousTextAlign = ctx.textAlign;
  const previousTextBaseline = ctx.textBaseline;
  const previousFont = ctx.font;

  ctx.fillStyle = command.color;
  ctx.font = command.font ?? "600 10px sans-serif";
  ctx.textAlign = "center";
  ctx.textBaseline = "middle";
  ctx.fillText(
    command.text,
    command.rect.left + command.rect.width / 2,
    command.rect.top + command.rect.height / 2,
  );

  ctx.font = previousFont;
  ctx.textAlign = previousTextAlign;
  ctx.textBaseline = previousTextBaseline;
}

function drawStrokeRect(
  ctx: GridCanvasContext2D,
  rect: LayoutRect,
  color: string,
  width: number,
) {
  ctx.fillStyle = color;
  ctx.fillRect(rect.left, rect.top, rect.width, width);
  ctx.fillRect(rect.left, rect.top + rect.height - width, rect.width, width);
  ctx.fillRect(rect.left, rect.top, width, rect.height);
  ctx.fillRect(rect.left + rect.width - width, rect.top, width, rect.height);
}

function drawLine(
  ctx: GridCanvasContext2D,
  command: Extract<OverlayCanvasCommand, { kind: "line" }>,
) {
  if (command.lineStyle === "solid") {
    ctx.fillStyle = command.color;
    ctx.fillRect(command.rect.left, command.rect.top, command.rect.width, command.rect.height);
    return;
  }

  if (command.lineStyle === "double") {
    drawDoubleLine(ctx, command);
    return;
  }

  const dashLength = command.lineStyle === "dotted"
    ? Math.max(1, command.width)
    : Math.max(4, command.width * 3);
  const gapLength = command.lineStyle === "dotted"
    ? Math.max(2, command.width * 2)
    : Math.max(3, command.width * 2);

  drawSegmentedLine(ctx, command, dashLength, gapLength);
}

function drawDoubleLine(
  ctx: GridCanvasContext2D,
  command: Extract<OverlayCanvasCommand, { kind: "line" }>,
) {
  const first = { ...command.rect };
  const second = { ...command.rect };
  const gap = Math.max(1, command.width);
  const thickness = Math.max(1, Math.floor(command.width / 2));

  if (command.axis === "horizontal") {
    first.height = thickness;
    second.top = command.rect.top + thickness + gap;
    second.height = thickness;
  } else {
    first.width = thickness;
    second.left = command.rect.left + thickness + gap;
    second.width = thickness;
  }

  ctx.fillStyle = command.color;
  ctx.fillRect(first.left, first.top, first.width, first.height);
  ctx.fillRect(second.left, second.top, second.width, second.height);
}

function drawSegmentedLine(
  ctx: GridCanvasContext2D,
  command: Extract<OverlayCanvasCommand, { kind: "line" }>,
  dashLength: number,
  gapLength: number,
) {
  ctx.fillStyle = command.color;

  if (command.axis === "horizontal") {
    const right = command.rect.left + command.rect.width;
    for (let left = command.rect.left; left < right; left += dashLength + gapLength) {
      ctx.fillRect(
        left,
        command.rect.top,
        Math.min(dashLength, right - left),
        command.rect.height,
      );
    }
    return;
  }

  const bottom = command.rect.top + command.rect.height;
  for (let top = command.rect.top; top < bottom; top += dashLength + gapLength) {
    ctx.fillRect(
      command.rect.left,
      top,
      command.rect.width,
      Math.min(dashLength, bottom - top),
    );
  }
}

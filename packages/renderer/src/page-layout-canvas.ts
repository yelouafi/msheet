import type { LayoutRect } from "@msheet/grid-layout";
import type { GridCanvasContext2D } from "./canvas";
import type {
  GridPageLayoutViewModel,
  GridPageViewMode,
} from "./page-layout-view-model";
import type { CellRenderPane, GridRenderTransaction } from "./transaction";

export interface PaintGridPageLayoutCanvasContextInput {
  ctx: GridCanvasContext2D;
  model: GridPageLayoutViewModel;
  renderTransaction: GridRenderTransaction;
}

const PAGE_BOUNDARY_COLOR = "#64748b";
const PAGE_BREAK_COLOR = "#2563eb";
const PAGE_MARGIN_COLOR = "#94a3b8";

function drawLine(
  ctx: GridCanvasContext2D,
  x1: number,
  y1: number,
  x2: number,
  y2: number,
  color: string,
  width: number,
  dashed = false,
): void {
  ctx.strokeStyle = color;
  ctx.lineWidth = width;
  if (!dashed) {
    ctx.beginPath();
    ctx.moveTo(x1, y1);
    ctx.lineTo(x2, y2);
    ctx.stroke();
    return;
  }

  const dx = x2 - x1;
  const dy = y2 - y1;
  const length = Math.hypot(dx, dy);
  if (length <= 0) return;
  const dashLength = 6;
  const gapLength = 4;
  const ux = dx / length;
  const uy = dy / length;
  for (let offset = 0; offset < length; offset += dashLength + gapLength) {
    const end = Math.min(length, offset + dashLength);
    ctx.beginPath();
    ctx.moveTo(x1 + ux * offset, y1 + uy * offset);
    ctx.lineTo(x1 + ux * end, y1 + uy * end);
    ctx.stroke();
  }
}

function drawRect(
  ctx: GridCanvasContext2D,
  rect: LayoutRect,
  color: string,
  width: number,
  dashed = false,
): void {
  const right = rect.left + rect.width;
  const bottom = rect.top + rect.height;
  drawLine(ctx, rect.left, rect.top, right, rect.top, color, width, dashed);
  drawLine(ctx, right, rect.top, right, bottom, color, width, dashed);
  drawLine(ctx, right, bottom, rect.left, bottom, color, width, dashed);
  drawLine(ctx, rect.left, bottom, rect.left, rect.top, color, width, dashed);
}

function paintPageNumber(
  ctx: GridCanvasContext2D,
  rect: LayoutRect,
  pageNumber: number,
): void {
  if (rect.width < 30 || rect.height < 30) return;
  const fontSize = Math.max(26, Math.min(64, Math.min(rect.width, rect.height) * 0.22));
  ctx.fillStyle = "rgba(37, 99, 235, 0.34)";
  ctx.font = `600 ${fontSize}px sans-serif`;
  ctx.textAlign = "center";
  ctx.textBaseline = "middle";
  ctx.fillText(`Page ${pageNumber}`, rect.left + rect.width / 2, rect.top + rect.height / 2);
}

function paintPanePageLayout(
  ctx: GridCanvasContext2D,
  pane: CellRenderPane,
  model: GridPageLayoutViewModel,
  mode: Exclude<GridPageViewMode, "normal">,
): void {
  ctx.save();
  ctx.beginPath();
  ctx.rect(
    pane.viewportRect.left,
    pane.viewportRect.top,
    pane.viewportRect.width,
    pane.viewportRect.height,
  );
  ctx.clip();
  ctx.translate(
    pane.viewportRect.left - pane.sheetViewport.left,
    pane.viewportRect.top - pane.sheetViewport.top,
  );

  ctx.fillStyle = mode === "page-layout"
    ? "rgba(100, 116, 139, 0.12)"
    : "rgba(71, 85, 105, 0.20)";
  ctx.fillRect(
    pane.sheetViewport.left,
    pane.sheetViewport.top,
    pane.sheetViewport.width,
    pane.sheetViewport.height,
  );

  for (const page of model.pages) {
    ctx.fillStyle = mode === "page-layout"
      ? "rgba(255, 255, 255, 0.54)"
      : "rgba(255, 255, 255, 0.44)";
    ctx.fillRect(page.rect.left, page.rect.top, page.rect.width, page.rect.height);
    if (mode === "page-layout") {
      drawRect(ctx, page.rect, PAGE_BOUNDARY_COLOR, 1);
      drawRect(ctx, page.marginRect, PAGE_MARGIN_COLOR, 1, true);
    } else {
      paintPageNumber(ctx, page.rect, page.pageNumber);
    }
  }

  const bounds = model.printBounds;
  if (bounds) {
    if (mode === "page-break-preview") {
      drawRect(ctx, bounds, PAGE_BREAK_COLOR, 2);
    }
    for (const pageBreak of model.breaks) {
      const manual = pageBreak.kind === "manual";
      if (pageBreak.axis === "column") {
        drawLine(
          ctx,
          pageBreak.position,
          bounds.top,
          pageBreak.position,
          bounds.top + bounds.height,
          PAGE_BREAK_COLOR,
          manual ? 3 : 2,
          !manual,
        );
      } else {
        drawLine(
          ctx,
          bounds.left,
          pageBreak.position,
          bounds.left + bounds.width,
          pageBreak.position,
          PAGE_BREAK_COLOR,
          manual ? 3 : 2,
          !manual,
        );
      }
    }
  }

  ctx.restore();
}

export function paintGridPageLayoutCanvasContext({
  ctx,
  model,
  renderTransaction,
}: PaintGridPageLayoutCanvasContextInput): void {
  if (model.mode === "normal") return;
  for (const pane of renderTransaction.cellPanes) {
    paintPanePageLayout(ctx, pane, model, model.mode);
  }
}

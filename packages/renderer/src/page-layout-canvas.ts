import type { LayoutRect } from "@msheet/grid-layout";
import type { GridCanvasContext2D } from "./canvas";
import type {
  GridPageBreakViewModel,
  GridPageLayoutPageViewModel,
  GridPageLayoutPrintAreaViewModel,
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

function rectsIntersect(left: LayoutRect, right: LayoutRect): boolean {
  return left.left <= right.left + right.width
    && left.left + left.width >= right.left
    && left.top <= right.top + right.height
    && left.top + left.height >= right.top;
}

function getPageAt(
  model: GridPageLayoutViewModel,
  printArea: GridPageLayoutPrintAreaViewModel,
  rowPageIndex: number,
  columnPageIndex: number,
): GridPageLayoutPageViewModel | undefined {
  return model.pages[
    printArea.pageStartIndex
    + rowPageIndex * printArea.columnPageCount
    + columnPageIndex
  ];
}

function findFirstVisiblePageRow(
  model: GridPageLayoutViewModel,
  printArea: GridPageLayoutPrintAreaViewModel,
  viewportTop: number,
): number {
  let low = 0;
  let high = printArea.rowPageCount;
  while (low < high) {
    const middle = Math.floor((low + high) / 2);
    const page = getPageAt(model, printArea, middle, 0);
    if (page && page.rect.top + page.rect.height < viewportTop) low = middle + 1;
    else high = middle;
  }
  return low;
}

function findFirstVisiblePageColumn(
  model: GridPageLayoutViewModel,
  printArea: GridPageLayoutPrintAreaViewModel,
  rowPageIndex: number,
  viewportLeft: number,
): number {
  let low = 0;
  let high = printArea.columnPageCount;
  while (low < high) {
    const middle = Math.floor((low + high) / 2);
    const page = getPageAt(model, printArea, rowPageIndex, middle);
    if (page && page.rect.left + page.rect.width < viewportLeft) low = middle + 1;
    else high = middle;
  }
  return low;
}

function forEachVisiblePage(
  model: GridPageLayoutViewModel,
  printArea: GridPageLayoutPrintAreaViewModel,
  viewport: LayoutRect,
  visit: (page: GridPageLayoutPageViewModel) => void,
): void {
  const viewportBottom = viewport.top + viewport.height;
  const viewportRight = viewport.left + viewport.width;
  for (
    let rowPageIndex = findFirstVisiblePageRow(model, printArea, viewport.top);
    rowPageIndex < printArea.rowPageCount;
    rowPageIndex += 1
  ) {
    const firstPage = getPageAt(model, printArea, rowPageIndex, 0);
    if (!firstPage || firstPage.rect.top > viewportBottom) break;
    for (
      let columnPageIndex = findFirstVisiblePageColumn(
        model,
        printArea,
        rowPageIndex,
        viewport.left,
      );
      columnPageIndex < printArea.columnPageCount;
      columnPageIndex += 1
    ) {
      const page = getPageAt(model, printArea, rowPageIndex, columnPageIndex);
      if (!page || page.rect.left > viewportRight) break;
      visit(page);
    }
  }
}

function findFirstVisibleBreak(
  breaks: readonly GridPageBreakViewModel[],
  start: number,
): number {
  let low = 0;
  let high = breaks.length;
  while (low < high) {
    const middle = Math.floor((low + high) / 2);
    if (breaks[middle]!.position < start) low = middle + 1;
    else high = middle;
  }
  return low;
}

interface ClippedLine {
  x1: number;
  y1: number;
  x2: number;
  y2: number;
  skippedLength: number;
}

function clipAxisAlignedLineToRect(
  x1: number,
  y1: number,
  x2: number,
  y2: number,
  clipRect: LayoutRect,
): ClippedLine | null {
  const clipRight = clipRect.left + clipRect.width;
  const clipBottom = clipRect.top + clipRect.height;
  if (x1 === x2) {
    if (x1 < clipRect.left || x1 > clipRight) return null;
    const top = Math.max(Math.min(y1, y2), clipRect.top);
    const bottom = Math.min(Math.max(y1, y2), clipBottom);
    if (top > bottom) return null;
    const forward = y2 >= y1;
    const clippedY1 = forward ? top : bottom;
    return {
      x1,
      y1: clippedY1,
      x2,
      y2: forward ? bottom : top,
      skippedLength: Math.abs(clippedY1 - y1),
    };
  }
  if (y1 === y2) {
    if (y1 < clipRect.top || y1 > clipBottom) return null;
    const left = Math.max(Math.min(x1, x2), clipRect.left);
    const right = Math.min(Math.max(x1, x2), clipRight);
    if (left > right) return null;
    const forward = x2 >= x1;
    const clippedX1 = forward ? left : right;
    return {
      x1: clippedX1,
      y1,
      x2: forward ? right : left,
      y2,
      skippedLength: Math.abs(clippedX1 - x1),
    };
  }
  return { x1, y1, x2, y2, skippedLength: 0 };
}

function drawLine(
  ctx: GridCanvasContext2D,
  x1: number,
  y1: number,
  x2: number,
  y2: number,
  color: string,
  width: number,
  dashed = false,
  clipRect?: LayoutRect,
): void {
  const clipped = clipRect
    ? clipAxisAlignedLineToRect(x1, y1, x2, y2, clipRect)
    : { x1, y1, x2, y2, skippedLength: 0 };
  if (!clipped) return;
  ({ x1, y1, x2, y2 } = clipped);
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
  const dashPeriod = dashLength + gapLength;
  const phase = clipped.skippedLength % dashPeriod;
  const ux = dx / length;
  const uy = dy / length;
  for (let offset = -phase; offset < length; offset += dashPeriod) {
    const start = Math.max(0, offset);
    const end = Math.min(length, offset + dashLength);
    if (end <= start) continue;
    ctx.beginPath();
    ctx.moveTo(x1 + ux * start, y1 + uy * start);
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
  clipRect?: LayoutRect,
): void {
  const right = rect.left + rect.width;
  const bottom = rect.top + rect.height;
  drawLine(ctx, rect.left, rect.top, right, rect.top, color, width, dashed, clipRect);
  drawLine(ctx, right, rect.top, right, bottom, color, width, dashed, clipRect);
  drawLine(ctx, right, bottom, rect.left, bottom, color, width, dashed, clipRect);
  drawLine(ctx, rect.left, bottom, rect.left, rect.top, color, width, dashed, clipRect);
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

  for (const printArea of model.printAreas) {
    if (!rectsIntersect(printArea.rect, pane.sheetViewport)) continue;

    forEachVisiblePage(model, printArea, pane.sheetViewport, (page) => {
      ctx.fillStyle = mode === "page-layout"
        ? "rgba(255, 255, 255, 0.54)"
        : "rgba(255, 255, 255, 0.44)";
      ctx.fillRect(page.rect.left, page.rect.top, page.rect.width, page.rect.height);
      if (mode === "page-layout") {
        drawRect(ctx, page.rect, PAGE_BOUNDARY_COLOR, 1, false, pane.sheetViewport);
        drawRect(ctx, page.marginRect, PAGE_MARGIN_COLOR, 1, true, pane.sheetViewport);
      } else {
        paintPageNumber(ctx, page.rect, page.pageNumber);
      }
    });

    if (mode === "page-break-preview") {
      drawRect(ctx, printArea.rect, PAGE_BREAK_COLOR, 2, false, pane.sheetViewport);
    }

    const viewportRight = pane.sheetViewport.left + pane.sheetViewport.width;
    for (
      let index = findFirstVisibleBreak(
        printArea.columnBreaks,
        pane.sheetViewport.left,
      );
      index < printArea.columnBreaks.length;
      index += 1
    ) {
      const pageBreak = printArea.columnBreaks[index]!;
      if (pageBreak.position > viewportRight) break;
      const manual = pageBreak.kind === "manual";
      drawLine(
        ctx,
        pageBreak.position,
        printArea.rect.top,
        pageBreak.position,
        printArea.rect.top + printArea.rect.height,
        PAGE_BREAK_COLOR,
        manual ? 3 : 2,
        !manual,
        pane.sheetViewport,
      );
    }

    const viewportBottom = pane.sheetViewport.top + pane.sheetViewport.height;
    for (
      let index = findFirstVisibleBreak(printArea.rowBreaks, pane.sheetViewport.top);
      index < printArea.rowBreaks.length;
      index += 1
    ) {
      const pageBreak = printArea.rowBreaks[index]!;
      if (pageBreak.position > viewportBottom) break;
      const manual = pageBreak.kind === "manual";
      drawLine(
        ctx,
        printArea.rect.left,
        pageBreak.position,
        printArea.rect.left + printArea.rect.width,
        pageBreak.position,
        PAGE_BREAK_COLOR,
        manual ? 3 : 2,
        !manual,
        pane.sheetViewport,
      );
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

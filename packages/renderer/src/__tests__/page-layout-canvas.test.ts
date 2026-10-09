import { describe, expect, it } from "vitest";
import type { LayoutRect } from "@msheet/grid-layout";
import type {
  GridCanvasContext2D,
  GridCanvasTextAlign,
  GridCanvasTextBaseline,
  GridCanvasTextMetrics,
} from "../canvas";
import { paintGridPageLayoutCanvasContext } from "../page-layout-canvas";
import type {
  GridPageLayoutPageViewModel,
  GridPageLayoutViewModel,
} from "../page-layout-view-model";
import type { GridRenderTransaction } from "../transaction";

const PAGE_BREAK_COLOR = "#2563eb";

describe("page-layout canvas", () => {
  it("keeps page boundaries and breaks inside separate print areas", () => {
    const ctx = new RecordingCanvasContext();

    paintGridPageLayoutCanvasContext({
      ctx,
      model: createDisjointPrintAreaModel(),
      renderTransaction: createRenderTransaction({
        left: 0,
        top: 0,
        width: 120,
        height: 320,
      }),
    });

    const blueLines = ctx.lines.filter((line) => line.color === PAGE_BREAK_COLOR);
    expect(blueLines).toContainEqual({
      color: PAGE_BREAK_COLOR,
      width: 3,
      x1: 50,
      x2: 50,
      y1: 0,
      y2: 100,
    });
    expect(blueLines).toContainEqual({
      color: PAGE_BREAK_COLOR,
      width: 3,
      x1: 50,
      x2: 50,
      y1: 200,
      y2: 300,
    });
    expect(blueLines).not.toContainEqual(expect.objectContaining({
      x1: 50,
      x2: 50,
      y1: 0,
      y2: 300,
    }));
    expect(blueLines.some((line) => (
      line.y1 === 0
      && line.y2 === 0
      && Math.min(line.x1, line.x2) === 0
      && Math.max(line.x1, line.x2) === 100
    ))).toBe(true);
    expect(blueLines.some((line) => (
      line.y1 === 200
      && line.y2 === 200
      && Math.min(line.x1, line.x2) === 0
      && Math.max(line.x1, line.x2) === 100
    ))).toBe(true);
  });

  it("does not paint pages, boundaries, or breaks outside a pane viewport", () => {
    const ctx = new RecordingCanvasContext();

    paintGridPageLayoutCanvasContext({
      ctx,
      model: createDisjointPrintAreaModel(),
      renderTransaction: createRenderTransaction({
        left: 0,
        top: 0,
        width: 120,
        height: 120,
      }),
    });

    expect(ctx.text).toEqual(["Page 1"]);
    expect(ctx.lines.filter((line) => line.color === PAGE_BREAK_COLOR)).toHaveLength(5);
    expect(ctx.lines.filter((line) => line.color === PAGE_BREAK_COLOR).every((line) => (
      line.y1 <= 100 && line.y2 <= 100
    ))).toBe(true);
  });

  it("indexes into large page grids instead of scanning every page", () => {
    const ctx = new RecordingCanvasContext();
    const { model, getPageAccessCount } = createVirtualLargePageModel(100_000);

    paintGridPageLayoutCanvasContext({
      ctx,
      model,
      renderTransaction: createRenderTransaction({
        left: 0,
        top: 5_000_000,
        width: 100,
        height: 120,
      }),
    });

    expect(ctx.text).toEqual(["Page 50000", "Page 50001", "Page 50002"]);
    expect(getPageAccessCount()).toBeLessThan(60);
    expect(ctx.lines.length).toBeLessThan(100);
    const visibleAutomaticBreakLines = ctx.lines.filter((line) => (
      line.color === PAGE_BREAK_COLOR
      && line.x1 === 50
      && line.x2 === 50
    ));
    expect(visibleAutomaticBreakLines.length).toBeGreaterThan(0);
    expect(visibleAutomaticBreakLines.every((line) => (
      line.y1 >= 5_000_000
      && line.y2 <= 5_000_120
    ))).toBe(true);
  });
});

function createDisjointPrintAreaModel(): GridPageLayoutViewModel {
  const first = { left: 0, top: 0, width: 100, height: 100 };
  const second = { left: 0, top: 200, width: 100, height: 100 };
  return {
    kind: "grid-page-layout",
    mode: "page-break-preview",
    pageCount: 2,
    pages: [{
      key: "sheet-1:0:0:0",
      pageNumber: 1,
      printAreaIndex: 0,
      rect: first,
      marginRect: inset(first),
      sourceBounds: {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 4, col: 1 },
      },
      manualColumnBreakBefore: false,
      manualRowBreakBefore: false,
    }, {
      key: "sheet-1:1:0:0",
      pageNumber: 2,
      printAreaIndex: 1,
      rect: second,
      marginRect: inset(second),
      sourceBounds: {
        topLeft: { row: 10, col: 0 },
        bottomRight: { row: 14, col: 1 },
      },
      manualColumnBreakBefore: false,
      manualRowBreakBefore: false,
    }],
    printAreas: [{
      index: 0,
      rect: first,
      pageStartIndex: 0,
      pageCount: 1,
      rowPageCount: 1,
      columnPageCount: 1,
      columnBreaks: [{
        axis: "column",
        index: 1,
        kind: "manual",
        position: 50,
        printAreaIndex: 0,
      }],
      rowBreaks: [],
    }, {
      index: 1,
      rect: second,
      pageStartIndex: 1,
      pageCount: 1,
      rowPageCount: 1,
      columnPageCount: 1,
      columnBreaks: [{
        axis: "column",
        index: 1,
        kind: "manual",
        position: 50,
        printAreaIndex: 1,
      }],
      rowBreaks: [],
    }],
    printAreaRects: [first, second],
    printBounds: { left: 0, top: 0, width: 100, height: 300 },
    breaks: [{
      axis: "column",
      index: 1,
      kind: "manual",
      position: 50,
      printAreaIndex: 0,
    }, {
      axis: "column",
      index: 1,
      kind: "manual",
      position: 50,
      printAreaIndex: 1,
    }],
  };
}

function inset(rect: LayoutRect): LayoutRect {
  return {
    left: rect.left + 10,
    top: rect.top + 10,
    width: rect.width - 20,
    height: rect.height - 20,
  };
}

function createVirtualLargePageModel(pageCount: number): {
  getPageAccessCount: () => number;
  model: GridPageLayoutViewModel;
} {
  let pageAccessCount = 0;
  const pages = new Proxy([] as GridPageLayoutPageViewModel[], {
    get(target, property, receiver) {
      if (typeof property !== "string" || !/^\d+$/.test(property)) {
        return Reflect.get(target, property, receiver);
      }
      pageAccessCount += 1;
      const index = Number(property);
      const rect = { left: 0, top: index * 100, width: 100, height: 100 };
      return {
        key: `page:${index}`,
        pageNumber: index + 1,
        printAreaIndex: 0,
        rect,
        marginRect: inset(rect),
        sourceBounds: {
          topLeft: { row: index, col: 0 },
          bottomRight: { row: index, col: 0 },
        },
        manualColumnBreakBefore: false,
        manualRowBreakBefore: false,
      } satisfies GridPageLayoutPageViewModel;
    },
  });
  const rect = { left: 0, top: 0, width: 100, height: pageCount * 100 };
  const automaticColumnBreak = {
    axis: "column" as const,
    index: 1,
    kind: "automatic" as const,
    position: 50,
    printAreaIndex: 0,
  };
  return {
    getPageAccessCount: () => pageAccessCount,
    model: {
      kind: "grid-page-layout",
      mode: "page-break-preview",
      pageCount,
      pages,
      printAreas: [{
        index: 0,
        rect,
        pageStartIndex: 0,
        pageCount,
        rowPageCount: pageCount,
        columnPageCount: 1,
        columnBreaks: [automaticColumnBreak],
        rowBreaks: [],
      }],
      printAreaRects: [rect],
      printBounds: rect,
      breaks: [automaticColumnBreak],
    },
  };
}

function createRenderTransaction(sheetViewport: LayoutRect): GridRenderTransaction {
  return {
    cellPanes: [{
      id: "body",
      frozenColumns: false,
      frozenRows: false,
      sheetViewport,
      viewportRect: { ...sheetViewport },
      window: {
        colStart: 0,
        colEnd: 2,
        rowStart: 0,
        rowEnd: 20,
      },
    }],
    columnHeaderPanes: [],
    cornerHeaderRect: { left: 0, top: 0, width: 0, height: 0 },
    freeze: { frozenColumns: 0, frozenRows: 0, height: 0, width: 0 },
    rowHeaderPanes: [],
    sheetSurfaceRect: { ...sheetViewport },
    viewport: {
      height: sheetViewport.height,
      scrollLeft: sheetViewport.left,
      scrollTop: sheetViewport.top,
      width: sheetViewport.width,
    },
  };
}

interface LineOperation {
  color: unknown;
  width: number;
  x1: number;
  x2: number;
  y1: number;
  y2: number;
}

class RecordingCanvasContext implements GridCanvasContext2D {
  fillStyle: unknown = "#000";
  font = "";
  lineWidth = 1;
  lines: LineOperation[] = [];
  strokeStyle: unknown = "#000";
  text: string[] = [];
  textAlign: GridCanvasTextAlign = "left";
  textBaseline: GridCanvasTextBaseline = "alphabetic";
  private start: { x: number; y: number } | null = null;
  private end: { x: number; y: number } | null = null;

  arc(): void {}

  beginPath(): void {
    this.start = null;
    this.end = null;
  }

  clearRect(): void {}
  clip(): void {}
  closePath(): void {}
  drawImage(): void {}
  fill(): void {}
  fillRect(): void {}

  fillText(text: string): void {
    this.text.push(text);
  }

  lineTo(x: number, y: number): void {
    this.end = { x, y };
  }

  measureText(text: string): GridCanvasTextMetrics {
    return { width: text.length * 8 };
  }

  moveTo(x: number, y: number): void {
    this.start = { x, y };
  }

  quadraticCurveTo(): void {}

  rect(): void {}
  restore(): void {}
  save(): void {}
  setLineDash(): void {}
  setTransform(): void {}

  stroke(): void {
    if (!this.start || !this.end) return;
    this.lines.push({
      color: this.strokeStyle,
      width: this.lineWidth,
      x1: this.start.x,
      x2: this.end.x,
      y1: this.start.y,
      y2: this.end.y,
    });
  }

  translate(): void {}
}

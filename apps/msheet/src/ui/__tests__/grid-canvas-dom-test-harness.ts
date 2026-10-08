import {expect, vi} from "vitest";
import {within} from "@testing-library/react";
import {DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT} from "@msheet/core/spreadsheet-defaults";
import {CELL_EDITOR_BORDER_WIDTH, CELL_LINE_HEIGHT, CELL_TEXT_SIZE} from "../cell-text-layout";
export const GRID_TEST_EDGE_FUZZ = 4;
export const HEADER_TEST_STROKE_FUZZ = 1;
export const COL_HEADER_HEIGHT = 24;
export const ROW_HEADER_WIDTH = 50;

export type CanvasOperation =
  | {
      type: "clearRect";
      x: number;
      y: number;
      width: number;
      height: number;
    }
  | {
      type: "fill";
      fillStyle: string;
      x: number;
      y: number;
    }
  | {
      type: "fillRect";
      x: number;
      y: number;
      width: number;
      height: number;
      fillStyle: string;
    }
  | {
      type: "fillText";
      text: string;
      x: number;
      y: number;
      fillStyle: string;
      font: string;
      textAlign: CanvasTextAlign;
    };

export const canvasContexts = new WeakMap<HTMLCanvasElement, CanvasRenderingContext2D>();
export const canvasOperations = new WeakMap<HTMLCanvasElement, CanvasOperation[]>();
export const canvasOperationRegions = new WeakMap<
  HTMLCanvasElement,
  "column" | "corner" | "grid" | "row" | "surface"
>();
export const canvasOperationViewTargets = new WeakMap<HTMLCanvasElement, HTMLCanvasElement>();

export interface MockFontFaceSetController {
  fontFaceSet: {
    ready: Promise<void>;
    addEventListener: ReturnType<typeof vi.fn>;
    removeEventListener: ReturnType<typeof vi.fn>;
  };
  dispatch(type: "loadingdone" | "loadingerror"): void;
  resolveReady(): Promise<void>;
}

export function createMockFontFaceSetController(): MockFontFaceSetController {
  const listeners = new Map<"loadingdone" | "loadingerror", Set<() => void>>([
    ["loadingdone", new Set()],
    ["loadingerror", new Set()],
  ]);
  let resolveReadyPromise: (() => void) | null = null;
  const ready = new Promise<void>((resolve) => {
    resolveReadyPromise = resolve;
  });

  return {
    fontFaceSet: {
      ready,
      addEventListener: vi.fn((type: "loadingdone" | "loadingerror", listener: () => void) => {
        listeners.get(type)?.add(listener);
      }),
      removeEventListener: vi.fn((type: "loadingdone" | "loadingerror", listener: () => void) => {
        listeners.get(type)?.delete(listener);
      }),
    },
    dispatch(type) {
      for (const listener of listeners.get(type) ?? []) {
        listener();
      }
    },
    async resolveReady() {
      resolveReadyPromise?.();
      await Promise.resolve();
    },
  };
}

export function getMockFontSize(font: string): number {
  return Number.parseFloat(font.match(/(\d+(?:\.\d+)?)px/)?.[1] ?? `${CELL_TEXT_SIZE}`) || CELL_TEXT_SIZE;
}

export function getMockTextMetrics(text: string, font: string = `400 ${CELL_TEXT_SIZE}px sans-serif`) {
  const hasDescender = /[gjpqy]/.test(text);
  const hasTallGlyph = /[A-Zbdfhklt]/.test(text);
  const isNumeric = /^[0-9]+$/.test(text);
  const scale = getMockFontSize(font) / CELL_TEXT_SIZE;
  const actualBoundingBoxAscent = (isNumeric ? 10 : (hasTallGlyph ? 10 : 8)) * scale;
  const actualBoundingBoxDescent = (isNumeric ? 1 : (hasDescender ? 4 : 1)) * scale;
  const width = text.length * 8 * scale;

  return {
    width,
    actualBoundingBoxAscent,
    actualBoundingBoxDescent,
    actualBoundingBoxLeft: 0,
    actualBoundingBoxRight: width,
    alphabeticBaseline: 0,
    emHeightAscent: 10 * scale,
    emHeightDescent: 4 * scale,
    fontBoundingBoxAscent: 10 * scale,
    fontBoundingBoxDescent: 4 * scale,
    hangingBaseline: 0,
    ideographicBaseline: 0,
  };
}

export function mockGridLayout() {
  const baseRect = {
    x: 0,
    y: 0,
    left: 0,
    top: 0,
    right: 1200,
    bottom: 800,
    width: 1200,
    height: 800,
  };

  vi.spyOn(HTMLElement.prototype, "getBoundingClientRect").mockImplementation(function (this: HTMLElement) {
    if (this.dataset.autofitMeasure === "true") {
      const text = this.textContent ?? "";
      const wrapStyle = this.dataset.wrapStyle ?? "overflow";
      const availableWidth = Number.parseFloat(this.dataset.availableWidth ?? "0") || 0;
      const fontSize = Number.parseFloat(this.style.fontSize || `${CELL_TEXT_SIZE}`) || CELL_TEXT_SIZE;
      const lineHeight = Number.parseFloat(this.style.lineHeight || `${CELL_LINE_HEIGHT}`) || CELL_LINE_HEIGHT;
      const widthScale = fontSize / CELL_TEXT_SIZE;
      const lines = text.split(/\r?\n/);
      const contentWidth = lines.reduce((max, line) => Math.max(max, line.length * 8 * widthScale), 0);
      const lineCount = wrapStyle === "wrap" && availableWidth > 0
        ? lines.reduce((total, line) => {
            const width = Math.max(1, line.length * 8 * widthScale);
            return total + Math.max(1, Math.ceil(width / availableWidth));
          }, 0)
        : Math.max(1, lines.length);
      const paddingX = (Number.parseFloat(this.style.paddingLeft) || 0) + (Number.parseFloat(this.style.paddingRight) || 0);
      const width = wrapStyle === "wrap" && availableWidth > 0
        ? Math.max(30, availableWidth + paddingX)
        : Math.max(30, contentWidth + paddingX);
      const paddingY = (Number.parseFloat(this.style.paddingTop) || 0) + (Number.parseFloat(this.style.paddingBottom) || 0);
      const height = text === "" ? DEFAULT_ROW_HEIGHT : paddingY + (lineCount * lineHeight);
      return {
        ...baseRect,
        right: width,
        bottom: height,
        width,
        height,
        toJSON() {
          return this;
        },
      };
    }

    return {
      ...baseRect,
      toJSON() {
        return this;
      },
    };
  });
  vi.spyOn(window, "requestAnimationFrame").mockImplementation((callback: FrameRequestCallback) => {
    callback(0);
    return 0;
  });
  vi.spyOn(HTMLTextAreaElement.prototype, "scrollHeight", "get").mockImplementation(function (
    this: HTMLTextAreaElement,
  ) {
    const value = this.value || this.textContent || "";
    const lineCount = Math.max(1, value.split(/\r?\n/).length);
    const lineHeight = Number.parseFloat(this.style.lineHeight || `${CELL_LINE_HEIGHT}`) || CELL_LINE_HEIGHT;
    const paddingTop = Number.parseFloat(this.style.paddingTop || "0") || 0;
    const paddingBottom = Number.parseFloat(this.style.paddingBottom || "0") || 0;
    return (lineCount * lineHeight) + paddingTop + paddingBottom;
  });
  vi.spyOn(HTMLTextAreaElement.prototype, "scrollWidth", "get").mockImplementation(function (
    this: HTMLTextAreaElement,
  ) {
    const value = this.value || this.textContent || "";
    const longestLine = value.split(/\r?\n/).reduce((max, line) => Math.max(max, line.length), 0);
    const fontSize = Number.parseFloat(this.style.fontSize || `${CELL_TEXT_SIZE}`) || CELL_TEXT_SIZE;
    const widthScale = fontSize / CELL_TEXT_SIZE;
    const paddingLeft = Number.parseFloat(this.style.paddingLeft || "0") || 0;
    const paddingRight = Number.parseFloat(this.style.paddingRight || "0") || 0;
    const currentWidth = Number.parseFloat(this.style.width || "0") || DEFAULT_COL_WIDTH;
    const currentClientWidth = Math.max(0, currentWidth - (CELL_EDITOR_BORDER_WIDTH * 2));
    return Math.max(currentClientWidth, (longestLine * 8 * widthScale) + paddingLeft + paddingRight);
  });
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockImplementation(function (
    this: HTMLCanvasElement,
    contextId: string,
  ) {
    if (contextId !== "2d") return null;

    const existing = canvasContexts.get(this);
    if (existing) return existing;

    const operations: CanvasOperation[] = [];
    canvasOperations.set(this, operations);

    const stateStack: Array<{
      fillStyle: string | CanvasGradient | CanvasPattern;
      font: string;
      textAlign: CanvasTextAlign;
      textBaseline: CanvasTextBaseline;
      translateX: number;
      translateY: number;
    }> = [];
    let fillStyle: string | CanvasGradient | CanvasPattern = "#000";
    let font = "400 13px sans-serif";
    let textAlign: CanvasTextAlign = "left";
    let textBaseline: CanvasTextBaseline = "alphabetic";
    let translateX = 0;
    let translateY = 0;
    let pathX = 0;
    let pathY = 0;
    let pathStarted = false;

    const context = {
      canvas: this,
      save: vi.fn(() => {
        stateStack.push({ fillStyle, font, textAlign, textBaseline, translateX, translateY });
      }),
      restore: vi.fn(() => {
        const next = stateStack.pop();
        if (!next) return;
        fillStyle = next.fillStyle;
        font = next.font;
        textAlign = next.textAlign;
        textBaseline = next.textBaseline;
        translateX = next.translateX;
        translateY = next.translateY;
      }),
      beginPath: vi.fn(() => {
        pathX = 0;
        pathY = 0;
        pathStarted = false;
      }),
      closePath: vi.fn(),
      arc: vi.fn((x: number, y: number, radius: number) => {
        pathX = x - radius + translateX;
        pathY = y - radius + translateY;
        pathStarted = true;
      }),
      moveTo: vi.fn((x: number, y: number) => {
        if (pathStarted) return;
        pathX = x + translateX;
        pathY = y + translateY;
        pathStarted = true;
      }),
      lineTo: vi.fn(),
      quadraticCurveTo: vi.fn(),
      rect: vi.fn((x: number, y: number) => {
        pathX = x + translateX;
        pathY = y + translateY;
        pathStarted = true;
      }),
      stroke: vi.fn(),
      fill: vi.fn(() => {
        operations.push({
          type: "fill",
          fillStyle: String(fillStyle),
          x: pathX,
          y: pathY,
        });
      }),
      clip: vi.fn(),
      setTransform: vi.fn(() => {
        translateX = 0;
        translateY = 0;
      }),
      clearRect: vi.fn((x: number, y: number, width: number, height: number) => {
        operations.push({ type: "clearRect", x, y, width, height });
      }),
      fillRect: vi.fn((x: number, y: number, width: number, height: number) => {
        operations.push({
          type: "fillRect",
          x: x + translateX,
          y: y + translateY,
          width,
          height,
          fillStyle: String(fillStyle),
        });
      }),
      fillText: vi.fn((text: string, x: number, y: number) => {
        operations.push({
          type: "fillText",
          text,
          x: x + translateX,
          y: y + translateY,
          fillStyle: String(fillStyle),
          font,
          textAlign,
        });
      }),
      translate: vi.fn((x: number, y: number) => {
        translateX += x;
        translateY += y;
      }),
      measureText: vi.fn((text: string) => getMockTextMetrics(text, font)),
    } as unknown as CanvasRenderingContext2D;

    Object.defineProperties(context, {
      fillStyle: {
        get: () => fillStyle,
        set: (value: string | CanvasGradient | CanvasPattern) => {
          fillStyle = value;
        },
      },
      font: {
        get: () => font,
        set: (value: string) => {
          font = value;
        },
      },
      textAlign: {
        get: () => textAlign,
        set: (value: CanvasTextAlign) => {
          textAlign = value;
        },
      },
      textBaseline: {
        get: () => textBaseline,
        set: (value: CanvasTextBaseline) => {
          textBaseline = value;
        },
      },
    });

    canvasContexts.set(this, context);
    return context;
  });
}

export function getGridCanvas(container: HTMLElement) {
  const canvas = within(container).getByTestId("grid-viewport-canvas") as HTMLCanvasElement;
  canvasOperationRegions.set(canvas, "grid");
  return canvas;
}

export function getColumnHeaderCanvas(container: HTMLElement) {
  const overlayCanvas = within(container).queryByTestId("grid-viewport-overlay-canvas");
  const canvas = overlayCanvas instanceof HTMLCanvasElement
    ? overlayCanvas
    : getGridCanvas(container);
  return createCanvasOperationView(canvas, "column");
}

export function getRowHeaderCanvas(container: HTMLElement) {
  const overlayCanvas = within(container).queryByTestId("grid-viewport-overlay-canvas");
  const canvas = overlayCanvas instanceof HTMLCanvasElement
    ? overlayCanvas
    : getGridCanvas(container);
  return createCanvasOperationView(canvas, "row");
}

export function getCornerHeaderCanvas(container: HTMLElement) {
  const overlayCanvas = within(container).queryByTestId("grid-viewport-overlay-canvas");
  const canvas = overlayCanvas instanceof HTMLCanvasElement
    ? overlayCanvas
    : getGridCanvas(container);
  return createCanvasOperationView(canvas, "corner");
}

export function createCanvasOperationView(
  canvas: HTMLCanvasElement,
  region: "corner" | "column" | "row" | "surface",
): HTMLCanvasElement {
  const view = new Proxy(canvas, {}) as HTMLCanvasElement;
  canvasOperationViewTargets.set(view, canvas);
  canvasOperationRegions.set(view, region);
  return view;
}

export function getCurrentCanvasOperations(canvas: HTMLCanvasElement): CanvasOperation[] {
  const targetCanvas = canvasOperationViewTargets.get(canvas) ?? canvas;
  const operations = canvasOperations.get(targetCanvas) ?? [];
  let lastClearIndex = -1;

  for (let index = operations.length - 1; index >= 0; index--) {
    if (operations[index]?.type === "clearRect") {
      lastClearIndex = index;
      break;
    }
  }

  return normalizeCanvasOperations(canvas, operations.slice(lastClearIndex + 1));
}

export function normalizeCanvasOperations(
  canvas: HTMLCanvasElement,
  operations: CanvasOperation[],
): CanvasOperation[] {
  const region = canvasOperationRegions.get(canvas);
  if (!region) return operations;
  if (region === "surface") return operations;

  return operations.flatMap((operation) => {
    if (operation.type === "clearRect") return [];
    if (region === "grid") {
      if (operation.type === "fillRect") {
        if (
          operation.x < ROW_HEADER_WIDTH - GRID_TEST_EDGE_FUZZ ||
          operation.y < COL_HEADER_HEIGHT - GRID_TEST_EDGE_FUZZ ||
          operation.x + operation.width <= ROW_HEADER_WIDTH ||
          operation.y + operation.height <= COL_HEADER_HEIGHT
        ) return [];
        if (
          operation.fillStyle === "#e5e7eb" &&
          operation.y <= COL_HEADER_HEIGHT &&
          operation.width > DEFAULT_COL_WIDTH * 2
        ) return [];
        if (
          operation.fillStyle === "#e5e7eb" &&
          operation.x <= ROW_HEADER_WIDTH &&
          operation.height > DEFAULT_ROW_HEIGHT * 2
        ) return [];
      } else if (operation.x < ROW_HEADER_WIDTH || operation.y < COL_HEADER_HEIGHT) {
        return [];
      }
      return [{
        ...operation,
        x: toLegacyCanvasZero(operation.x - ROW_HEADER_WIDTH),
        y: toLegacyCanvasZero(operation.y - COL_HEADER_HEIGHT),
      }];
    }
    if (region === "column") {
      if (operation.x < ROW_HEADER_WIDTH || operation.y > COL_HEADER_HEIGHT + HEADER_TEST_STROKE_FUZZ) return [];
      return [{
        ...operation,
        x: operation.x - ROW_HEADER_WIDTH,
      }];
    }
    if (region === "row") {
      if (operation.y < COL_HEADER_HEIGHT || operation.x > ROW_HEADER_WIDTH + HEADER_TEST_STROKE_FUZZ) return [];
      return [{
        ...operation,
        y: operation.y - COL_HEADER_HEIGHT,
      }];
    }
    if (operation.x > ROW_HEADER_WIDTH + HEADER_TEST_STROKE_FUZZ || operation.y > COL_HEADER_HEIGHT + HEADER_TEST_STROKE_FUZZ) {
      return [];
    }
    return [operation];
  });
}

export function toLegacyCanvasZero(value: number): number {
  return Object.is(value, 0) ? -0 : value;
}

export function getCurrentCanvasTextOperations(canvas: HTMLCanvasElement) {
  return getCurrentCanvasOperations(canvas).filter(
    (operation): operation is Extract<CanvasOperation, { type: "fillText" }> =>
      operation.type === "fillText",
  );
}

export function getCurrentCanvasFillRectOperations(canvas: HTMLCanvasElement) {
  return getCurrentCanvasOperations(canvas).filter(
    (operation): operation is Extract<CanvasOperation, { type: "fillRect" }> =>
      operation.type === "fillRect",
  );
}

export function findLastCanvasTextOperation(canvas: HTMLCanvasElement, text: string) {
  const matches = getCurrentCanvasTextOperations(canvas)
    .filter((operation) => operation.text === text);
  return matches[matches.length - 1];
}

export function getCanvasDecorationOperations(canvas: HTMLCanvasElement, text: string, fillStyle: string = "#000") {
  const textWidth = getMockTextMetrics(text).width;
  return getCurrentCanvasFillRectOperations(canvas).filter((operation) =>
    operation.fillStyle === fillStyle &&
    operation.width === textWidth &&
    operation.height === 1,
  );
}

export function findLastCanvasFillRectIndex(canvas: HTMLCanvasElement, fillStyle: string) {
  const operations = getCurrentCanvasOperations(canvas);

  for (let index = operations.length - 1; index >= 0; index--) {
    const operation = operations[index];
    if (operation?.type === "fillRect" && operation.fillStyle === fillStyle) {
      return index;
    }
  }

  return -1;
}

export function findLastCanvasFillIndex(canvas: HTMLCanvasElement, fillStyle: string) {
  const operations = getCurrentCanvasOperations(canvas);

  for (let index = operations.length - 1; index >= 0; index--) {
    const operation = operations[index];
    if ((operation?.type === "fill" || operation?.type === "fillRect")
      && operation.fillStyle === fillStyle) {
      return index;
    }
  }

  return -1;
}

export function findCanvasFillRect(
  canvas: HTMLCanvasElement,
  matcher: Partial<Extract<CanvasOperation, { type: "fillRect" }>>,
) {
  return getCurrentCanvasFillRectOperations(canvas).find((operation) =>
    Object.entries(matcher).every(([key, value]) => operation[key as keyof typeof operation] === value)
  );
}

export function getBorderCanvasFillRects(container: HTMLElement) {
  const legacyCanvases = within(container)
    .queryAllByTestId("border-overlay-canvas")
    .filter((element): element is HTMLCanvasElement => element instanceof HTMLCanvasElement);
  if (legacyCanvases.length > 0) {
    return legacyCanvases.flatMap((canvas) => getCurrentCanvasFillRectOperations(canvas));
  }

  const viewportOverlayCanvas = within(container)
    .queryByTestId("grid-viewport-overlay-canvas");
  if (viewportOverlayCanvas instanceof HTMLCanvasElement) {
    return getCurrentCanvasFillRectOperations(viewportOverlayCanvas);
  }

  return getCurrentCanvasFillRectOperations(
    createCanvasOperationView(getGridCanvas(container), "surface"),
  );
}

export function findBorderCanvasFillRect(
  container: HTMLElement,
  matcher: Partial<Extract<CanvasOperation, { type: "fillRect" }>>,
) {
  return getBorderCanvasFillRects(container).find((operation) =>
    Object.entries(matcher).every(([key, value]) => operation[key as keyof typeof operation] === value)
  );
}

export function getSelectionCanvasFillRects(container: HTMLElement) {
  const dynamicOverlays = Array.from(
    container.querySelectorAll<HTMLElement>(
      '[data-grid-dynamic-overlay-kind="fill"], [data-grid-dynamic-overlay-kind="line"]',
    ),
  );
  const dynamicFillRects = dynamicOverlays.map((overlay) => ({
      fillStyle: overlay.dataset.gridDynamicOverlayColor ?? "",
      height: Number(overlay.dataset.gridDynamicOverlayHeight),
      type: "fillRect" as const,
      width: Number(overlay.dataset.gridDynamicOverlayWidth),
      x: Number(overlay.dataset.gridDynamicOverlayLeft),
      y: Number(overlay.dataset.gridDynamicOverlayTop),
  }));
  const viewportOverlayCanvas = within(container)
    .queryByTestId("grid-viewport-overlay-canvas");
  if (viewportOverlayCanvas instanceof HTMLCanvasElement) {
    return [
      ...dynamicFillRects,
      ...getCurrentCanvasFillRectOperations(viewportOverlayCanvas),
    ];
  }

  const legacyCanvases = within(container)
    .queryAllByTestId("selection-overlay-canvas")
    .filter((element): element is HTMLCanvasElement => element instanceof HTMLCanvasElement);
  if (legacyCanvases.length > 0) {
    return legacyCanvases.flatMap((canvas) => getCurrentCanvasFillRectOperations(canvas));
  }

  return getCurrentCanvasFillRectOperations(
    createCanvasOperationView(getGridCanvas(container), "surface"),
  );
}

export function findSelectionCanvasFillRect(
  container: HTMLElement,
  matcher: Partial<Extract<CanvasOperation, { type: "fillRect" }>>,
) {
  return getSelectionCanvasFillRects(container).find((operation) =>
    Object.entries(matcher).every(([key, value]) => operation[key as keyof typeof operation] === value)
  );
}

export function getOverlayCanvasFillRects(container: HTMLElement, testId: string) {
  const legacyCanvases = within(container)
    .queryAllByTestId(testId)
    .filter((element): element is HTMLCanvasElement => element instanceof HTMLCanvasElement);
  if (legacyCanvases.length > 0) {
    return legacyCanvases.flatMap((canvas) => getCurrentCanvasFillRectOperations(canvas));
  }

  const viewportOverlayCanvas = within(container)
    .queryByTestId("grid-viewport-overlay-canvas");
  const operations = viewportOverlayCanvas instanceof HTMLCanvasElement
    ? getCurrentCanvasFillRectOperations(viewportOverlayCanvas)
    : getCurrentCanvasFillRectOperations(
        createCanvasOperationView(getGridCanvas(container), "surface"),
      );
  if (testId === "freeze-pane-divider-canvas") {
    return operations.filter((operation) => operation.fillStyle === "rgba(148, 163, 184, 0.7)");
  }
  if (testId === "table-resize-handle-canvas") {
    return operations.filter((operation) =>
      operation.fillStyle === "#107c41" && operation.width === 7 && operation.height === 7
    );
  }
  if (testId === "table-resize-preview-canvas") {
    return operations.filter((operation) =>
      operation.fillStyle === "#107c41" && (operation.width === 2 || operation.height === 2)
    );
  }

  return operations;
}

export function getOverlayCanvasTextOperations(container: HTMLElement, testId: string) {
  const legacyCanvases = within(container)
    .queryAllByTestId(testId)
    .filter((element): element is HTMLCanvasElement => element instanceof HTMLCanvasElement);
  if (legacyCanvases.length > 0) {
    return legacyCanvases.flatMap((canvas) => getCurrentCanvasTextOperations(canvas));
  }

  const viewportOverlayCanvas = within(container)
    .queryByTestId("grid-viewport-overlay-canvas");
  if (viewportOverlayCanvas instanceof HTMLCanvasElement) {
    return getCurrentCanvasTextOperations(viewportOverlayCanvas);
  }

  return getCurrentCanvasTextOperations(
    createCanvasOperationView(getGridCanvas(container), "surface"),
  );
}

export function expectClipboardCanvas(container: HTMLElement) {
  expect(getOverlayCanvasFillRects(container, "clipboard-overlay-canvas").some((operation) =>
    operation.fillStyle === "#111827"
  )).toBe(true);
  expect(getOverlayCanvasTextOperations(container, "clipboard-overlay-canvas").some((operation) =>
    operation.text === "COPY"
  )).toBe(true);
}

export function expectFormulaReferenceCanvas(container: HTMLElement) {
  expect(getOverlayCanvasFillRects(container, "reference-overlay-canvas").length).toBeGreaterThan(0);
}

export function findFormulaReferenceCanvasFillRect(
  container: HTMLElement,
  matcher: Partial<Extract<CanvasOperation, { type: "fillRect" }>>,
) {
  return getOverlayCanvasFillRects(container, "reference-overlay-canvas").find((operation) =>
    Object.entries(matcher).every(([key, value]) => operation[key as keyof typeof operation] === value)
  );
}

export function hasTableResizePreviewCanvas(container: HTMLElement) {
  return getOverlayCanvasFillRects(container, "table-resize-preview-canvas").some((operation) =>
    operation.fillStyle === "#107c41"
  );
}

export function hasTableResizeHandleCanvas(container: HTMLElement) {
  return getOverlayCanvasFillRects(container, "table-resize-handle-canvas").some((operation) =>
    operation.fillStyle === "#107c41"
  );
}


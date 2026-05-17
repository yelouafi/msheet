// @vitest-environment jsdom

import { afterEach, beforeAll, beforeEach, describe, expect, it, vi } from "vitest";
import { act, cleanup, fireEvent, render, waitFor, within } from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import { Profiler } from "react";
import { Spreadsheet } from "../Spreadsheet";
import { ConditionalFormatPanel } from "../ConditionalFormatPanel";
import { initializeSpreadsheetStore, resetSpreadsheetStore, useSpreadsheetStore } from "../../store/spreadsheet-store";
import {
  addConditionalFormatRule,
  addGreaterThanConditionalFormatRule,
} from "../../store/conditional-format-rule-command-model";
import { createTableFromReference } from "../../store/create-table-dialog-model";
import { defineNamedRange } from "../../store/formula-name-box-model";
import { getFormulaAssistState, setFormulaAutocompleteIndex } from "../../store/formula-assist-model";
import { applyBorderPreset } from "../../store/toolbar-border-model";
import { formatSelectedCells } from "../../store/toolbar-formatting-model";
import { canClearRangeFilters } from "../../store/toolbar-filter-model";
import { dispatchFilterHeaderMenuCommand } from "../../store/filter-header-menu-command-model";
import { undo } from "../../store/toolbar-history-model";
import { mergeSelectedCells } from "../../store/toolbar-merge-model";
import {
  copy as copyClipboard,
  getClipboardPayload,
} from "../../store/clipboard-model";
import {
  setTableStyleOptions,
  setTableTotalRow,
} from "../../store/toolbar-table-model";
import { setSettings } from "../../store/toolbar-settings-model";
import {
  addSheet,
  renameSheet,
  setActiveSheet,
} from "../../store/sheet-tabs-model";
import {
  commitEdit,
  doubleClickCell,
  setEditorSelection,
  startEditing,
} from "../../store/editor-session-model";
import { DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT, MIN_ROW_HEIGHT } from "@msheet/core/spreadsheet-defaults";
import type { PersistenceAdapter, PersistedState } from "@msheet/workbook";
import { DEFAULT_GRID_RENDER_SURFACE_CHROME } from "../spreadsheet-ui-renderer";
import { getEffectiveCellFormat } from "@msheet/conditional-formatting";
import { DISPLAY_FORMAT_PERCENT_VALUE } from "@msheet/session";
import { getCellBorderStyle } from "@msheet/core/borders";
import { cellKey } from "@msheet/core/cell-address";
import { buildDateSerial, buildDateSerialFromDate } from "@msheet/core/temporal";
import { unwrapCellValue } from "../../test-utils/cell-values";
import {
  CELL_EDITOR_BORDER_WIDTH,
  CELL_FONT_FAMILY,
  CELL_LINE_HEIGHT,
  CELL_PADDING_X,
  CELL_PADDING_Y,
  CELL_TEXT_SIZE,
  getCellLineHeightForSize,
} from "../cell-text-layout";
import {
  TABLE_ACTIVE_BORDER,
  TABLE_BANDED_COLUMN_FILL,
  TABLE_BANDED_ROW_FILL,
  TABLE_EMPHASIZED_COLUMN_FILL,
  TABLE_HEADER_FILL,
  TABLE_HEADER_TEXT,
  TABLE_TOTAL_ROW_FILL,
  TABLE_TOTAL_ROW_SEPARATOR,
  GRID_ROOT_SCROLLBAR_THUMB_COLOR,
} from "../spreadsheet-ui-renderer";

const NORMAL_RANGE_SELECTION_FILL = "#e8f0fe";
const GRID_TEST_EDGE_FUZZ = 4;
const HEADER_TEST_STROKE_FUZZ = 1;
const COL_HEADER_HEIGHT = DEFAULT_GRID_RENDER_SURFACE_CHROME.columnHeaderHeight;
const ROW_HEADER_WIDTH = DEFAULT_GRID_RENDER_SURFACE_CHROME.rowHeaderWidth;

type CanvasOperation =
  | {
      type: "clearRect";
      x: number;
      y: number;
      width: number;
      height: number;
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

const canvasContexts = new WeakMap<HTMLCanvasElement, CanvasRenderingContext2D>();
const canvasOperations = new WeakMap<HTMLCanvasElement, CanvasOperation[]>();
const canvasOperationRegions = new WeakMap<HTMLCanvasElement, "corner" | "grid" | "column" | "row">();
const canvasOperationViewTargets = new WeakMap<HTMLCanvasElement, HTMLCanvasElement>();

interface MockFontFaceSetController {
  fontFaceSet: {
    ready: Promise<void>;
    addEventListener: ReturnType<typeof vi.fn>;
    removeEventListener: ReturnType<typeof vi.fn>;
  };
  dispatch(type: "loadingdone" | "loadingerror"): void;
  resolveReady(): Promise<void>;
}

function createMockFontFaceSetController(): MockFontFaceSetController {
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

function getMockFontSize(font: string): number {
  return Number.parseFloat(font.match(/(\d+(?:\.\d+)?)px/)?.[1] ?? `${CELL_TEXT_SIZE}`) || CELL_TEXT_SIZE;
}

function getMockTextMetrics(text: string, font: string = `400 ${CELL_TEXT_SIZE}px sans-serif`) {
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

function mockGridLayout() {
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
      const width = wrapStyle === "wrap" && availableWidth > 0
        ? Math.max(30, availableWidth + (CELL_PADDING_X * 2))
        : Math.max(30, contentWidth + 12);
      const height = text === "" ? DEFAULT_ROW_HEIGHT : 12 + (lineCount * lineHeight);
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
      beginPath: vi.fn(),
      rect: vi.fn(),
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

function getGrid(container: HTMLElement) {
  const grid = container.querySelector('div[tabindex="0"]');
  expect(grid).toBeInstanceOf(HTMLDivElement);
  return grid as HTMLDivElement;
}

function getGridCanvas(container: HTMLElement) {
  const canvas = within(container).getByTestId("grid-viewport-canvas") as HTMLCanvasElement;
  canvasOperationRegions.set(canvas, "grid");
  return canvas;
}

function getColumnHeaderCanvas(container: HTMLElement) {
  const canvas = within(container).getByTestId("grid-viewport-canvas") as HTMLCanvasElement;
  return createCanvasOperationView(canvas, "column");
}

function getRowHeaderCanvas(container: HTMLElement) {
  const canvas = within(container).getByTestId("grid-viewport-canvas") as HTMLCanvasElement;
  return createCanvasOperationView(canvas, "row");
}

function getCornerHeaderCanvas(container: HTMLElement) {
  const canvas = within(container).getByTestId("grid-viewport-canvas") as HTMLCanvasElement;
  return createCanvasOperationView(canvas, "corner");
}

function createCanvasOperationView(
  canvas: HTMLCanvasElement,
  region: "corner" | "column" | "row",
): HTMLCanvasElement {
  const view = new Proxy(canvas, {}) as HTMLCanvasElement;
  canvasOperationViewTargets.set(view, canvas);
  canvasOperationRegions.set(view, region);
  return view;
}

function getFormulaBarInput(container: HTMLElement) {
  return within(container).getByLabelText("Formula bar") as HTMLTextAreaElement;
}

function getNameBoxInput(container: HTMLElement) {
  return within(container).getByLabelText("Name box") as HTMLInputElement;
}

async function chooseConditionalFormatRule(
  user: ReturnType<typeof userEvent.setup>,
  panel: HTMLElement,
  label: string,
) {
  const chooser = within(panel).getByTestId("conditional-format-rule-chooser");
  const familyButton = within(chooser).getByTestId("conditional-format-rule-family-select");
  const optionButton = within(chooser).getByTestId("conditional-format-rule-option-select");

  await user.click(optionButton);
  let option = within(document.body).queryByRole("menuitemradio", { name: label });
  if (!option) {
    await user.click(familyButton);
    let familyMenu = await within(document.body).findByTestId("conditional-format-rule-family-menu");
    const familyLabels = within(familyMenu)
      .getAllByRole("menuitemradio")
      .map((familyOption) => familyOption.textContent ?? "")
      .filter((familyLabel) => familyLabel.length > 0);

    for (const [index, familyLabel] of familyLabels.entries()) {
      if (index > 0) {
        await user.click(familyButton);
        familyMenu = await within(document.body).findByTestId("conditional-format-rule-family-menu");
      }
      await user.click(
        within(familyMenu).getByRole("menuitemradio", { name: familyLabel }),
      );
      await user.click(optionButton);
      option = within(document.body).queryByRole("menuitemradio", { name: label });
      if (option) {
        break;
      }
    }
  }
  expect(option).toBeTruthy();
  await user.click(option!);
}

async function setConditionalFormatColor(
  user: ReturnType<typeof userEvent.setup>,
  panel: HTMLElement,
  buttonName: string,
  inputTestId: string,
  color: string,
) {
  await user.click(within(panel).getByRole("button", { name: buttonName }));
  fireEvent.change(within(panel).getByTestId(inputTestId), {
    target: { value: color },
  });
}

async function resetConditionalFormatColor(
  user: ReturnType<typeof userEvent.setup>,
  panel: HTMLElement,
  buttonName: string,
) {
  await user.click(within(panel).getByRole("button", { name: buttonName }));
  await user.click(within(panel).getByRole("button", { name: "Reset" }));
}

async function chooseConditionalFormatDisplayFormat(
  user: ReturnType<typeof userEvent.setup>,
  panel: HTMLElement,
  label: string,
) {
  await user.click(within(panel).getByRole("button", { name: /^Number format:/ }));
  await user.click(within(panel).getByRole("menuitemradio", { name: new RegExp(label) }));
}

async function chooseConditionalFormatFontFamily(
  user: ReturnType<typeof userEvent.setup>,
  panel: HTMLElement,
  label: string,
) {
  await user.click(within(panel).getByRole("button", { name: /^Font family:/ }));
  await user.click(within(panel).getByRole("menuitemradio", { name: `Font family option: ${label}` }));
}

async function chooseConditionalFormatTextWrapping(
  user: ReturnType<typeof userEvent.setup>,
  panel: HTMLElement,
  label: string,
) {
  await user.click(within(panel).getByRole("button", { name: "Text wrapping" }));
  await user.click(within(panel).getByRole("menuitemradio", { name: label }));
}

function getFormulaBar(container: HTMLElement) {
  return within(container).getByTestId("formula-bar") as HTMLDivElement;
}

function getFormulaAutocompleteMenu() {
  return within(document.body).getByTestId("formula-autocomplete-menu") as HTMLDivElement;
}

function getFormulaSignatureHelp() {
  return within(document.body).getByRole("note", { name: "Function signature" }) as HTMLDivElement;
}

function getFormulaSignatureOptions() {
  return within(getFormulaSignatureHelp()).getByTestId("formula-signature-options") as HTMLDivElement;
}

function getColumnHeaderClientX(col: number, edge: "center" | "resize" = "center") {
  const sheet = useSpreadsheetStore.getState().getActiveSheet();
  let left = ROW_HEADER_WIDTH;
  for (let index = 0; index < col; index += 1) {
    if (sheet.hiddenColumns?.[index]) continue;
    left += sheet.columnWidths[index] ?? DEFAULT_COL_WIDTH;
  }

  const width = sheet.hiddenColumns?.[col] ? 0 : (sheet.columnWidths[col] ?? DEFAULT_COL_WIDTH);
  return edge === "resize" ? left + width : left + (width / 2);
}

function getRowHeaderClientY(row: number, edge: "center" | "resize" = "center") {
  const sheet = useSpreadsheetStore.getState().getActiveSheet();
  let top = COL_HEADER_HEIGHT;
  for (let index = 0; index < row; index += 1) {
    if (sheet.hiddenRows?.[index]) continue;
    top += sheet.rowHeights[index] ?? DEFAULT_ROW_HEIGHT;
  }

  const height = sheet.hiddenRows?.[row] ? 0 : (sheet.rowHeights[row] ?? DEFAULT_ROW_HEIGHT);
  return edge === "resize" ? top + height : top + (height / 2);
}

function mouseDownColumnHeader(
  container: HTMLElement,
  col: number,
  init: MouseEventInit = {},
) {
  fireEvent.mouseDown(getGrid(container), {
    clientX: getColumnHeaderClientX(col),
    clientY: COL_HEADER_HEIGHT / 2,
    button: 0,
    ...init,
  });
}

function mouseDownRowHeader(
  container: HTMLElement,
  row: number,
  init: MouseEventInit = {},
) {
  fireEvent.mouseDown(getGrid(container), {
    clientX: ROW_HEADER_WIDTH / 2,
    clientY: getRowHeaderClientY(row),
    button: 0,
    ...init,
  });
}

function mouseDownColumnResizeHandle(
  container: HTMLElement,
  col: number,
  init: MouseEventInit = {},
) {
  fireEvent.mouseDown(getGrid(container), {
    clientX: getColumnHeaderClientX(col, "resize"),
    clientY: COL_HEADER_HEIGHT / 2,
    button: 0,
    buttons: 1,
    ...init,
  });
}

function mouseDownRowResizeHandle(
  container: HTMLElement,
  row: number,
  init: MouseEventInit = {},
) {
  fireEvent.mouseDown(getGrid(container), {
    clientX: ROW_HEADER_WIDTH / 2,
    clientY: getRowHeaderClientY(row, "resize"),
    button: 0,
    buttons: 1,
    ...init,
  });
}

function doubleClickColumnResizeHandle(container: HTMLElement, col: number) {
  fireEvent.doubleClick(getGrid(container), {
    clientX: getColumnHeaderClientX(col, "resize"),
    clientY: COL_HEADER_HEIGHT / 2,
    button: 0,
  });
}

function doubleClickRowResizeHandle(container: HTMLElement, row: number) {
  fireEvent.doubleClick(getGrid(container), {
    clientX: ROW_HEADER_WIDTH / 2,
    clientY: getRowHeaderClientY(row, "resize"),
    button: 0,
  });
}

function getCurrentCanvasOperations(canvas: HTMLCanvasElement): CanvasOperation[] {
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

function normalizeCanvasOperations(
  canvas: HTMLCanvasElement,
  operations: CanvasOperation[],
): CanvasOperation[] {
  const region = canvasOperationRegions.get(canvas);
  if (!region) return operations;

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

function toLegacyCanvasZero(value: number): number {
  return Object.is(value, 0) ? -0 : value;
}

function getCurrentCanvasTextOperations(canvas: HTMLCanvasElement) {
  return getCurrentCanvasOperations(canvas).filter(
    (operation): operation is Extract<CanvasOperation, { type: "fillText" }> =>
      operation.type === "fillText",
  );
}

function getCurrentCanvasFillRectOperations(canvas: HTMLCanvasElement) {
  return getCurrentCanvasOperations(canvas).filter(
    (operation): operation is Extract<CanvasOperation, { type: "fillRect" }> =>
      operation.type === "fillRect",
  );
}

function findLastCanvasTextOperation(canvas: HTMLCanvasElement, text: string) {
  const matches = getCurrentCanvasTextOperations(canvas)
    .filter((operation) => operation.text === text);
  return matches[matches.length - 1];
}

function getCanvasDecorationOperations(canvas: HTMLCanvasElement, text: string, fillStyle: string = "#000") {
  const textWidth = getMockTextMetrics(text).width;
  return getCurrentCanvasFillRectOperations(canvas).filter((operation) =>
    operation.fillStyle === fillStyle &&
    operation.width === textWidth &&
    operation.height === 1,
  );
}

function findLastCanvasFillRectIndex(canvas: HTMLCanvasElement, fillStyle: string) {
  const operations = getCurrentCanvasOperations(canvas);

  for (let index = operations.length - 1; index >= 0; index--) {
    const operation = operations[index];
    if (operation?.type === "fillRect" && operation.fillStyle === fillStyle) {
      return index;
    }
  }

  return -1;
}

function findCanvasFillRect(
  canvas: HTMLCanvasElement,
  matcher: Partial<Extract<CanvasOperation, { type: "fillRect" }>>,
) {
  return getCurrentCanvasFillRectOperations(canvas).find((operation) =>
    Object.entries(matcher).every(([key, value]) => operation[key as keyof typeof operation] === value)
  );
}

function getBorderCanvasFillRects(container: HTMLElement) {
  const legacyCanvases = within(container)
    .queryAllByTestId("border-overlay-canvas")
    .filter((element): element is HTMLCanvasElement => element instanceof HTMLCanvasElement);
  if (legacyCanvases.length > 0) {
    return legacyCanvases.flatMap((canvas) => getCurrentCanvasFillRectOperations(canvas));
  }

  return getCurrentCanvasFillRectOperations(getGridCanvas(container));
}

function findBorderCanvasFillRect(
  container: HTMLElement,
  matcher: Partial<Extract<CanvasOperation, { type: "fillRect" }>>,
) {
  return getBorderCanvasFillRects(container).find((operation) =>
    Object.entries(matcher).every(([key, value]) => operation[key as keyof typeof operation] === value)
  );
}

function getSelectionCanvasFillRects(container: HTMLElement) {
  const legacyCanvases = within(container)
    .queryAllByTestId("selection-overlay-canvas")
    .filter((element): element is HTMLCanvasElement => element instanceof HTMLCanvasElement);
  if (legacyCanvases.length > 0) {
    return legacyCanvases.flatMap((canvas) => getCurrentCanvasFillRectOperations(canvas));
  }

  return getCurrentCanvasFillRectOperations(getGridCanvas(container));
}

function findSelectionCanvasFillRect(
  container: HTMLElement,
  matcher: Partial<Extract<CanvasOperation, { type: "fillRect" }>>,
) {
  return getSelectionCanvasFillRects(container).find((operation) =>
    Object.entries(matcher).every(([key, value]) => operation[key as keyof typeof operation] === value)
  );
}

function getOverlayCanvasFillRects(container: HTMLElement, testId: string) {
  const legacyCanvases = within(container)
    .queryAllByTestId(testId)
    .filter((element): element is HTMLCanvasElement => element instanceof HTMLCanvasElement);
  if (legacyCanvases.length > 0) {
    return legacyCanvases.flatMap((canvas) => getCurrentCanvasFillRectOperations(canvas));
  }

  const operations = getCurrentCanvasFillRectOperations(getGridCanvas(container));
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

function getOverlayCanvasTextOperations(container: HTMLElement, testId: string) {
  const legacyCanvases = within(container)
    .queryAllByTestId(testId)
    .filter((element): element is HTMLCanvasElement => element instanceof HTMLCanvasElement);
  if (legacyCanvases.length > 0) {
    return legacyCanvases.flatMap((canvas) => getCurrentCanvasTextOperations(canvas));
  }

  return getCurrentCanvasTextOperations(getGridCanvas(container));
}

function expectClipboardCanvas(container: HTMLElement) {
  expect(getOverlayCanvasFillRects(container, "clipboard-overlay-canvas").some((operation) =>
    operation.fillStyle === "#111827"
  )).toBe(true);
  expect(getOverlayCanvasTextOperations(container, "clipboard-overlay-canvas").some((operation) =>
    operation.text === "COPY"
  )).toBe(true);
}

function expectFormulaReferenceCanvas(container: HTMLElement) {
  expect(getOverlayCanvasFillRects(container, "reference-overlay-canvas").length).toBeGreaterThan(0);
}

function findFormulaReferenceCanvasFillRect(
  container: HTMLElement,
  matcher: Partial<Extract<CanvasOperation, { type: "fillRect" }>>,
) {
  return getOverlayCanvasFillRects(container, "reference-overlay-canvas").find((operation) =>
    Object.entries(matcher).every(([key, value]) => operation[key as keyof typeof operation] === value)
  );
}

function hasTableResizePreviewCanvas(container: HTMLElement) {
  return getOverlayCanvasFillRects(container, "table-resize-preview-canvas").some((operation) =>
    operation.fillStyle === "#107c41"
  );
}

function hasTableResizeHandleCanvas(container: HTMLElement) {
  return getOverlayCanvasFillRects(container, "table-resize-handle-canvas").some((operation) =>
    operation.fillStyle === "#107c41"
  );
}

function getCellClientPoint(row: number, col: number) {
  return {
    clientX: ROW_HEADER_WIDTH + (col * DEFAULT_COL_WIDTH) + 10,
    clientY: COL_HEADER_HEIGHT + (row * DEFAULT_ROW_HEIGHT) + 6,
  };
}

function clickCell(container: HTMLElement, row: number, col: number) {
  const surface = getGridCanvas(container);
  const { clientX, clientY } = getCellClientPoint(row, col);
  fireEvent.pointerDown(surface, {
    clientX,
    clientY,
    button: 0,
    buttons: 1,
    isPrimary: true,
    pointerId: 1,
    pointerType: "mouse",
  });
  fireEvent.pointerUp(surface, {
    clientX,
    clientY,
    button: 0,
    isPrimary: true,
    pointerId: 1,
    pointerType: "mouse",
  });
}

function pointerDownGridCanvas(
  container: HTMLElement,
  init: PointerEventInit,
) {
  fireEvent.pointerDown(getGridCanvas(container), {
    button: 0,
    buttons: 1,
    isPrimary: true,
    pointerId: 1,
    pointerType: "mouse",
    ...init,
  });
}

function clickGridCanvasPoint(
  container: HTMLElement,
  clientX: number,
  clientY: number,
  options: Partial<PointerEventInit & { detail: number }> = {},
) {
  const surface = getGridCanvas(container);
  fireEvent.pointerDown(surface, {
    clientX,
    clientY,
    button: 0,
    buttons: 1,
    isPrimary: true,
    pointerId: 1,
    pointerType: "mouse",
    ...options,
  });
  fireEvent.pointerUp(surface, {
    clientX,
    clientY,
    button: 0,
    isPrimary: true,
    pointerId: 1,
    pointerType: "mouse",
    ...options,
  });
}

function dragCells(
  container: HTMLElement,
  startRow: number,
  startCol: number,
  endRow: number,
  endCol: number,
) {
  const surface = getGridCanvas(container);
  const start = getCellClientPoint(startRow, startCol);
  const end = getCellClientPoint(endRow, endCol);
  fireEvent.pointerDown(surface, {
    ...start,
    button: 0,
    buttons: 1,
    isPrimary: true,
    pointerId: 1,
    pointerType: "mouse",
  });
  fireEvent.pointerMove(surface, {
    ...end,
    button: 0,
    buttons: 1,
    isPrimary: true,
    pointerId: 1,
    pointerType: "mouse",
  });
  fireEvent.pointerUp(surface, {
    ...end,
    button: 0,
    isPrimary: true,
    pointerId: 1,
    pointerType: "mouse",
  });
}

function rightClickCell(container: HTMLElement, row: number, col: number) {
  const surface = getGridCanvas(container);
  const clientX = ROW_HEADER_WIDTH + (col * DEFAULT_COL_WIDTH) + 10;
  const clientY = COL_HEADER_HEIGHT + (row * DEFAULT_ROW_HEIGHT) + 6;
  fireEvent.contextMenu(surface, {
    clientX,
    clientY,
    button: 2,
    buttons: 2,
  });
}

function rightClickRowHeader(container: HTMLElement, row: number) {
  fireEvent.contextMenu(getGrid(container), {
    clientX: 12,
    clientY: getRowHeaderClientY(row),
    button: 2,
    buttons: 2,
  });
}

function rightClickColumnHeader(container: HTMLElement, col: number) {
  fireEvent.contextMenu(getGrid(container), {
    clientX: getColumnHeaderClientX(col),
    clientY: 12,
    button: 2,
    buttons: 2,
  });
}

async function chooseBorderStroke(
  container: HTMLElement,
  user: ReturnType<typeof userEvent.setup>,
  label: string,
) {
  await user.click(within(container).getByRole("button", { name: "Border Thickness" }));
  await user.click(within(container).getByRole("menuitemradio", { name: label }));
}

describe("Spreadsheet DOM interactions", () => {
  beforeAll(async () => {
    await initializeSpreadsheetStore({ persistence: null });
  });

  beforeEach(() => {
    localStorage.clear();
    resetSpreadsheetStore({ persistence: null, rows: 20, cols: 10 });
    mockGridLayout();
  });

  afterEach(() => {
    cleanup();
    vi.restoreAllMocks();
  });

  it("uses the renderer viewport instead of DOM scroll/header shell elements", () => {
    const { container } = render(<Spreadsheet />);
    const grid = getGrid(container);

    expect(grid.className).toContain("overflow-hidden");
    expect(within(container).getByTestId("grid-viewport-canvas")).toBeInstanceOf(HTMLCanvasElement);
    expect(within(container).queryByTestId("grid-scroll-sizer")).toBeNull();
    expect(within(container).queryByTestId("column-header-row")).toBeNull();
    expect(within(container).queryByTestId("row-header-column")).toBeNull();
    expect(within(container).queryByTestId("corner-header-hitbox")).toBeNull();
  });

  it("uses virtual scroll state for pointer hit testing after wheel scrolling", async () => {
    resetSpreadsheetStore({ persistence: null, rows: 100, cols: 30 });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);
    const grid = getGrid(container);
    const canvas = getGridCanvas(container);

    expect(getCurrentCanvasFillRectOperations(canvas).some((operation) =>
      operation.fillStyle === GRID_ROOT_SCROLLBAR_THUMB_COLOR
    )).toBe(false);

    await act(async () => {
      fireEvent.wheel(grid, {
        deltaMode: 0,
        deltaX: DEFAULT_COL_WIDTH * 2,
        deltaY: DEFAULT_ROW_HEIGHT * 3,
      });
    });
    clickGridCanvasPoint(
      container,
      ROW_HEADER_WIDTH + 10,
      COL_HEADER_HEIGHT + 6,
    );

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().selection.activeCell).toEqual({
        row: 3,
        col: 2,
      });
    });
    expect((within(container).getByTestId("active-cell-label") as HTMLInputElement).value).toBe("C4");
    expect(getCurrentCanvasFillRectOperations(canvas).some((operation) =>
      operation.fillStyle === GRID_ROOT_SCROLLBAR_THUMB_COLOR
    )).toBe(true);
  });

  it("restores persisted formulas after loading the async formula preset", async () => {
    const persisted: PersistedState = {
      sheets: {
        sheet1: {
          id: "sheet1",
          name: "Sheet1",
          cells: {
            [cellKey(0, 0)]: { input: "=SUM(1,2)", value: null },
          },
          borderEdges: {},
          merges: {},
          columnWidths: {},
          rowHeights: {},
          hiddenColumns: {},
          hiddenRows: {},
          filteredRows: {},
        },
      },
      sheetOrder: ["sheet1"],
      namedRanges: {},
      tables: {},
    };
    const persistence: PersistenceAdapter = {
      load: vi.fn(() => persisted),
      save: vi.fn(),
    };

    await act(async () => {
      await initializeSpreadsheetStore({ persistence, rows: 20, cols: 10, displayLanguage: "en" });
    });

    const store = useSpreadsheetStore.getState();
    expect(store.activeSheetId).toBe("sheet1");
    expect(unwrapCellValue(store.getCellData("sheet1", 0, 0)?.value ?? null)).toBe(3);
  });

  it("restores persisted tables from local storage on reload", async () => {
    const persisted: PersistedState = {
      sheets: {
        sheet1: {
          id: "sheet1",
          name: "Sheet1",
          cells: {
            [cellKey(0, 0)]: { input: "Product", value: "Product" },
            [cellKey(0, 1)]: { input: "Qty", value: "Qty" },
            [cellKey(1, 0)]: { input: "Tea", value: "Tea" },
            [cellKey(1, 1)]: { input: "3", value: { kind: "number", value: 3 } },
          },
          borderEdges: {},
          merges: {},
          columnWidths: {},
          rowHeights: {},
          hiddenColumns: {},
          hiddenRows: {},
          filteredRows: {},
        },
      },
      sheetOrder: ["sheet1"],
      namedRanges: {},
      tables: {
        table1: {
          id: "table1",
          name: "Table1",
          sheetId: "sheet1",
          range: {
            start: { row: 0, col: 0 },
            end: { row: 1, col: 1 },
          },
          hasHeaders: true,
          columns: [
            { id: "column_1", name: "Product", index: 0 },
            { id: "column_2", name: "Qty", index: 1 },
          ],
        },
      },
    };
    localStorage.setItem("msheet-data", JSON.stringify(persisted));

    await act(async () => {
      await initializeSpreadsheetStore({ rows: 20, cols: 10, displayLanguage: "en" });
    });

    const tables = Object.values(useSpreadsheetStore.getState().tables);
    expect(tables).toHaveLength(1);
    expect(tables[0]).toMatchObject({
      id: "table1",
      name: "Table1",
      sheetId: "sheet1",
      range: {
        start: { row: 0, col: 0 },
        end: { row: 1, col: 1 },
      },
      columns: [
        { id: "column_1", name: "Product", index: 0 },
        { id: "column_2", name: "Qty", index: 1 },
      ],
    });
  });

  it("freezes and unfreezes panes from the toolbar", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      useSpreadsheetStore.getState().setActiveCell({ row: 2, col: 1 });
    });

    await user.click(within(container).getByRole("button", { name: "Freeze panes" }));
    await user.click(within(container).getByRole("menuitemradio", { name: "Freeze panes at active cell" }));

    expect(useSpreadsheetStore.getState().getActiveSheet()).toMatchObject({
      frozenRows: 2,
      frozenColumns: 1,
    });
    expect(getOverlayCanvasFillRects(container, "freeze-pane-divider-canvas")).toHaveLength(2);

    await user.click(within(container).getByRole("button", { name: "Freeze panes" }));
    await user.click(within(container).getByRole("menuitemradio", { name: "Unfreeze panes" }));

    expect(useSpreadsheetStore.getState().getActiveSheet()).toMatchObject({
      frozenRows: 0,
      frozenColumns: 0,
    });
    expect(within(container).queryByTestId("freeze-pane-divider-canvas")).toBeNull();
  });

  it("keeps the in-cell editor focused after clicking a formula reference", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const grid = getGrid(container);

    act(() => {
      useSpreadsheetStore.getState().setActiveCell({ row: 0, col: 2 });
      useSpreadsheetStore.getState().setCellInput(0, 0, "10");
      useSpreadsheetStore.getState().setCellInput(0, 1, "20");
    });

    (grid as HTMLDivElement).focus();
    await user.keyboard("=");

    let editor = within(grid).getByLabelText("Cell editor") as HTMLTextAreaElement;
    expect(editor.value).toBe("=");
    await waitFor(() => {
      expect(document.activeElement).toBe(editor);
    });

    clickCell(container, 0, 0);

    editor = within(grid).getByLabelText("Cell editor") as HTMLTextAreaElement;
    await waitFor(() => {
      expect(document.activeElement).toBe(editor);
      expect(editor.value).toBe("=A1");
    });

    await user.keyboard("+");

    expect(within(grid).getByLabelText("Cell editor")).toBe(editor);
    expect(editor.value).toBe("=A1+");
    expect(useSpreadsheetStore.getState().editValue).toBe("=A1+");
  });

  it("keeps the clipboard overlay visible while navigating to a paste destination", async () => {
    const { container } = render(<Spreadsheet />);
    const grid = getGrid(container);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Hello");
      store.setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
      copyClipboard();
    });

    expectClipboardCanvas(container);

    fireEvent.keyDown(grid, { key: "ArrowRight" });
    expectClipboardCanvas(container);

    clickCell(container, 2, 2);
    expectClipboardCanvas(container);
  });

  it("keeps the formula bar focused after clicking a formula reference", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const formulaBarInput = getFormulaBarInput(container);

    act(() => {
      useSpreadsheetStore.getState().setActiveCell({ row: 0, col: 2 });
      useSpreadsheetStore.getState().setCellInput(0, 0, "10");
      useSpreadsheetStore.getState().setCellInput(0, 1, "20");
    });

    await user.click(formulaBarInput);
    await user.keyboard("=");

    await waitFor(() => {
      expect(document.activeElement).toBe(formulaBarInput);
      expect(formulaBarInput.value).toBe("=");
    });

    clickCell(container, 0, 0);

    await waitFor(() => {
      expect(document.activeElement).toBe(formulaBarInput);
      expect(formulaBarInput.value).toBe("=A1");
    });

    await user.keyboard("+");

    expect(document.activeElement).toBe(formulaBarInput);
    expect(formulaBarInput.value).toBe("=A1+");
    expect(useSpreadsheetStore.getState().editValue).toBe("=A1+");
  });

  it("shows a cell context menu with clear actions and structural actions", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({ persistence: null, rows: 20, cols: 10, displayLanguage: "en" });
    mockGridLayout();

    const { container } = render(<Spreadsheet />);

    act(() => {
      useSpreadsheetStore.getState().setCellInput(0, 0, "=1+1");
    });

    rightClickCell(container, 0, 0);
    let menu = within(document.body).getByRole("menu", { name: "Cell actions" });
    expect(within(menu).getByRole("menuitem", { name: "Clear content" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Clear formatting" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Clear all" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Insert rows above" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Insert columns left" })).toBeTruthy();
    expect(within(menu).getByTestId("grid-context-menu-copy").querySelector("svg[aria-hidden='true']")).toBeTruthy();
    expect(within(menu).getByTestId("grid-context-menu-clear-content").querySelector("svg[aria-hidden='true']")).toBeTruthy();
    expect(within(menu).getByTestId("grid-context-menu-clear-formatting").querySelector("svg[aria-hidden='true']")).toBeTruthy();
    expect(within(menu).getByTestId("grid-context-menu-clear-all").querySelector("svg[aria-hidden='true']")).toBeTruthy();
    await user.click(within(menu).getByRole("menuitem", { name: "Copy" }));
    await waitFor(() => {
      expect(useSpreadsheetStore.getState().clipboardMode).toBe("copy");
    });

    rightClickCell(container, 0, 1);
    await waitFor(() => {
      expect(useSpreadsheetStore.getState().selection.activeCell).toEqual({ row: 0, col: 1 });
    });

    menu = within(document.body).getByRole("menu", { name: "Cell actions" });
    await user.hover(within(menu).getByRole("menuitem", { name: "Paste special" }));
    const pasteSpecialMenu = await within(document.body).findByTestId("grid-context-menu-paste-special");
    expect(
      within(pasteSpecialMenu).getByTestId("grid-context-menu-paste-special-values").querySelector("svg[aria-hidden='true']"),
    ).toBeTruthy();
    fireEvent.click(within(pasteSpecialMenu).getByRole("menuitem", { name: "Values" }));

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.cells["0,0"]?.input).toBe("=1+1");
      expect(sheet.cells["0,1"]?.input).toBe("2");
    });

    rightClickCell(container, 0, 1);
    menu = within(document.body).getByRole("menu", { name: "Cell actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Clear content" }));

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.cells["0,1"]?.input).toBe("");
      expect(sheet.cells["0,1"]?.value).toBeNull();
    });

    expect(within(document.body).queryByTestId("grid-context-menu")).toBeNull();
  });

  it("inserts copied cells from the cell context menu", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({ persistence: null, rows: 20, cols: 10, displayLanguage: "en" });
    mockGridLayout();

    const { container } = render(<Spreadsheet />);

    act(() => {
      const state = useSpreadsheetStore.getState();
      state.setCellInput(0, 0, "10");
      state.setCellInput(1, 0, "20");
      state.setCellInput(0, 2, "Copied");
    });

    rightClickCell(container, 0, 2);
    await user.click(within(document.body).getByRole("menuitem", { name: "Copy" }));

    rightClickCell(container, 0, 0);
    const menu = within(document.body).getByRole("menu", { name: "Cell actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Insert copied cells" }));

    await waitFor(() => {
      const state = useSpreadsheetStore.getState();
      expect(state.getCellData(state.activeSheetId, 0, 0)?.input).toBe("Copied");
      expect(state.getCellData(state.activeSheetId, 1, 0)?.input).toBe("10");
      expect(state.getCellData(state.activeSheetId, 2, 0)?.input).toBe("20");
    });
  });

  it("opens a row header context menu with row insertion commands", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      useSpreadsheetStore.getState().setCellInput(1, 0, "20");
    });

    rightClickRowHeader(container, 1);
    const menu = within(document.body).getByRole("menu", { name: "Row actions" });
    expect(within(menu).getByRole("menuitem", { name: "Cut" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Copy" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Paste" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Paste special" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Hide rows" })).toBeTruthy();
    expect(within(menu).queryByRole("menuitem", { name: "Insert columns left" })).toBeNull();
    expect(within(menu).getByRole("menuitem", { name: "Clear content" })).toBeTruthy();

    await user.click(within(menu).getByRole("menuitem", { name: "Insert rows above" }));

    await waitFor(() => {
      const state = useSpreadsheetStore.getState();
      expect(state.getCellData(state.activeSheetId, 2, 0)?.input).toBe("20");
      expect(state.getCellData(state.activeSheetId, 1, 0)).toBeUndefined();
      expect(state.selection.ranges[0]).toEqual({
        start: { row: 1, col: 0 },
        end: { row: 1, col: 9 },
      });
    });
  });

  it("opens a column header context menu with column insertion commands", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      useSpreadsheetStore.getState().setCellInput(0, 1, "20");
    });

    rightClickColumnHeader(container, 1);
    const menu = within(document.body).getByRole("menu", { name: "Column actions" });
    expect(within(menu).getByRole("menuitem", { name: "Cut" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Copy" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Paste" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Paste special" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Hide columns" })).toBeTruthy();
    expect(within(menu).queryByRole("menuitem", { name: "Insert rows above" })).toBeNull();
    expect(within(menu).getByRole("menuitem", { name: "Clear content" })).toBeTruthy();

    await user.click(within(menu).getByRole("menuitem", { name: "Insert columns left" }));

    await waitFor(() => {
      const state = useSpreadsheetStore.getState();
      expect(state.getCellData(state.activeSheetId, 0, 2)?.input).toBe("20");
      expect(state.getCellData(state.activeSheetId, 0, 1)).toBeUndefined();
      expect(state.selection.ranges[0]).toEqual({
        start: { row: 0, col: 1 },
        end: { row: 19, col: 1 },
      });
    });
  });

  it("copies a selected row from the row context menu", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const state = useSpreadsheetStore.getState();
      state.setCellInput(1, 0, "20");
      state.setCellInput(1, 1, "30");
    });

    rightClickRowHeader(container, 1);
    const menu = within(document.body).getByRole("menu", { name: "Row actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Copy" }));

    await waitFor(() => {
      const state = useSpreadsheetStore.getState();
      const payload = getClipboardPayload();
      expect(state.clipboardMode).toBe("copy");
      expect(payload?.clipboardMode).toBe("copy");
      expect(payload?.clipboard.bounds).toEqual({
        topLeft: { row: 1, col: 0 },
        bottomRight: { row: 1, col: 9 },
      });
      expect(payload?.clipboard.cells["0,0"]?.input).toBe("20");
      expect(payload?.clipboard.cells["0,1"]?.input).toBe("30");
    });
  });

  it("cuts a selected column from the column context menu", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const state = useSpreadsheetStore.getState();
      state.setCellInput(0, 1, "20");
      state.setCellInput(1, 1, "30");
    });

    rightClickColumnHeader(container, 1);
    const menu = within(document.body).getByRole("menu", { name: "Column actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Cut" }));

    await waitFor(() => {
      const state = useSpreadsheetStore.getState();
      const payload = getClipboardPayload();
      expect(state.clipboardMode).toBe("cut");
      expect(payload?.clipboardMode).toBe("cut");
      expect(payload?.clipboard.bounds).toEqual({
        topLeft: { row: 0, col: 1 },
        bottomRight: { row: 19, col: 1 },
      });
      expect(payload?.clipboard.cells["0,0"]?.input).toBe("20");
      expect(payload?.clipboard.cells["1,0"]?.input).toBe("30");
    });
  });

  it("pastes into a selected row from the row context menu using the row anchor", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const state = useSpreadsheetStore.getState();
      state.setCellInput(0, 0, "20");
      state.setCellInput(0, 1, "30");
      state.setSelection({ row: 0, col: 0 }, { row: 0, col: 1 });
    });

    rightClickCell(container, 0, 0);
    await user.click(within(document.body).getByRole("menuitem", { name: "Copy" }));

    rightClickRowHeader(container, 2);
    const menu = within(document.body).getByRole("menu", { name: "Row actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Paste" }));

    await waitFor(() => {
      const state = useSpreadsheetStore.getState();
      expect(state.getCellData(state.activeSheetId, 2, 0)?.input).toBe("20");
      expect(state.getCellData(state.activeSheetId, 2, 1)?.input).toBe("30");
      expect(state.selection.ranges[0]).toEqual({
        start: { row: 2, col: 0 },
        end: { row: 2, col: 1 },
      });
    });
  });

  it("shows row paste special options without column widths", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const state = useSpreadsheetStore.getState();
      state.setCellInput(0, 0, "20");
      state.setCellInput(0, 1, "30");
      state.setSelection({ row: 0, col: 0 }, { row: 0, col: 1 });
    });

    rightClickCell(container, 2, 0);
    await user.click(within(document.body).getByRole("menuitem", { name: "Copy" }));

    rightClickRowHeader(container, 2);
    const menu = within(document.body).getByRole("menu", { name: "Row actions" });
    await user.hover(within(menu).getByRole("menuitem", { name: "Paste special" }));
    const pasteSpecialMenu = await within(document.body).findByTestId("grid-context-menu-paste-special");

    expect(within(pasteSpecialMenu).getByRole("menuitem", { name: "Values" })).toBeTruthy();
    expect(within(pasteSpecialMenu).getByRole("menuitem", { name: "Formats" })).toBeTruthy();
    expect(within(pasteSpecialMenu).getByRole("menuitem", { name: "Formulas" })).toBeTruthy();
    expect(within(pasteSpecialMenu).queryByRole("menuitem", { name: "Column widths" })).toBeNull();
  });

  it("pastes values from the row context menu using the row anchor", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const state = useSpreadsheetStore.getState();
      state.setCellInput(0, 0, "=1+1");
      state.setCellInput(0, 1, "=2+2");
      state.setSelection({ row: 0, col: 0 }, { row: 0, col: 1 });
    });

    rightClickCell(container, 0, 0);
    await user.click(within(document.body).getByRole("menuitem", { name: "Copy" }));

    rightClickRowHeader(container, 2);
    const menu = within(document.body).getByRole("menu", { name: "Row actions" });
    await user.hover(within(menu).getByRole("menuitem", { name: "Paste special" }));
    const pasteSpecialMenu = await within(document.body).findByTestId("grid-context-menu-paste-special");
    fireEvent.click(within(pasteSpecialMenu).getByRole("menuitem", { name: "Values" }));

    await waitFor(() => {
      const state = useSpreadsheetStore.getState();
      expect(state.getCellData(state.activeSheetId, 2, 0)?.input).toBe("2");
      expect(state.getCellData(state.activeSheetId, 2, 1)?.input).toBe("4");
      expect(state.selection.ranges[0]).toEqual({
        start: { row: 2, col: 0 },
        end: { row: 2, col: 1 },
      });
    });
  });

  it("pastes into a selected column from the column context menu using the column anchor", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const state = useSpreadsheetStore.getState();
      state.setCellInput(0, 0, "20");
      state.setCellInput(1, 0, "30");
      state.setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
    });

    rightClickCell(container, 0, 0);
    await user.click(within(document.body).getByRole("menuitem", { name: "Copy" }));

    rightClickColumnHeader(container, 2);
    const menu = within(document.body).getByRole("menu", { name: "Column actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Paste" }));

    await waitFor(() => {
      const state = useSpreadsheetStore.getState();
      expect(state.getCellData(state.activeSheetId, 0, 2)?.input).toBe("20");
      expect(state.getCellData(state.activeSheetId, 1, 2)?.input).toBe("30");
      expect(state.selection.ranges[0]).toEqual({
        start: { row: 0, col: 2 },
        end: { row: 1, col: 2 },
      });
    });
  });

  it("shows column paste special options including column widths", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const state = useSpreadsheetStore.getState();
      state.setCellInput(0, 0, "20");
      state.setCellInput(1, 0, "30");
      state.setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
    });

    rightClickCell(container, 0, 0);
    await user.click(within(document.body).getByRole("menuitem", { name: "Copy" }));

    rightClickColumnHeader(container, 2);
    const menu = within(document.body).getByRole("menu", { name: "Column actions" });
    await user.hover(within(menu).getByRole("menuitem", { name: "Paste special" }));
    const pasteSpecialMenu = await within(document.body).findByTestId("grid-context-menu-paste-special");

    expect(within(pasteSpecialMenu).getByRole("menuitem", { name: "Values" })).toBeTruthy();
    expect(within(pasteSpecialMenu).getByRole("menuitem", { name: "Formats" })).toBeTruthy();
    expect(within(pasteSpecialMenu).getByRole("menuitem", { name: "Formulas" })).toBeTruthy();
    expect(within(pasteSpecialMenu).getByRole("menuitem", { name: "Column widths" })).toBeTruthy();
  });

  it("shows a column-scoped menu when right-clicking inside a selected whole column", () => {
    resetSpreadsheetStore({ persistence: null, rows: 20, cols: 10, displayLanguage: "en" });
    mockGridLayout();

    const { container } = render(<Spreadsheet />);

    act(() => {
      useSpreadsheetStore.getState().setSelection(
        { row: 0, col: 1 },
        { row: 19, col: 1 },
      );
    });

    rightClickCell(container, 5, 1);
    const menu = within(document.body).getByRole("menu", { name: "Column actions" });
    expect(within(menu).getByRole("menuitem", { name: "Cut" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Copy" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Paste" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Paste special" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Hide columns" })).toBeTruthy();
    expect(within(menu).queryByRole("menuitem", { name: "Insert rows above" })).toBeNull();
    expect(within(menu).getByRole("menuitem", { name: "Insert columns left" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Clear content" })).toBeTruthy();
  });

  it("shows a row-scoped menu when right-clicking inside a selected whole row", () => {
    resetSpreadsheetStore({ persistence: null, rows: 20, cols: 10, displayLanguage: "en" });
    mockGridLayout();

    const { container } = render(<Spreadsheet />);

    act(() => {
      useSpreadsheetStore.getState().setSelection(
        { row: 4, col: 0 },
        { row: 4, col: 9 },
      );
    });

    rightClickCell(container, 4, 3);
    const menu = within(document.body).getByRole("menu", { name: "Row actions" });
    expect(within(menu).getByRole("menuitem", { name: "Cut" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Copy" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Paste" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Paste special" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Hide rows" })).toBeTruthy();
    expect(within(menu).queryByRole("menuitem", { name: "Insert columns left" })).toBeNull();
    expect(within(menu).getByRole("menuitem", { name: "Insert rows above" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Clear content" })).toBeTruthy();
  });

  it("filters by the selected cell value from the cell context menu and clears the filter", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({ persistence: null, rows: 20, cols: 10, displayLanguage: "en" });
    mockGridLayout();

    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Status");
      store.setCellInput(1, 0, "Open");
      store.setCellInput(2, 0, "Closed");
      store.setCellInput(3, 0, "Open");
      store.setActiveCell({ row: 2, col: 0 });
    });

    rightClickCell(container, 2, 0);
    let menu = within(document.body).getByRole("menu", { name: "Cell actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Filter by cell value" }));

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.filters?.criteria[0]).toEqual({ type: "equals", value: "Closed" });
      expect(sheet.filteredRows).toEqual({ 1: true, 3: true });
    });

    rightClickCell(container, 0, 0);
    menu = within(document.body).getByRole("menu", { name: "Cell actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Clear filter" }));

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.filters).toBeUndefined();
      expect(sheet.filteredRows).toEqual({});
    });
  });

  it("filters the local current region instead of the whole used range from a single cell", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({ persistence: null, rows: 40, cols: 10, displayLanguage: "en" });
    mockGridLayout();

    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Scenario");
      store.setCellInput(1, 0, "Keep me");
      store.setCellInput(2, 0, "Also keep me");

      store.setCellInput(21, 5, "P1");
      store.setCellInput(21, 6, "12");
      store.setCellInput(22, 5, "P3");
      store.setCellInput(22, 6, "44");
      store.setCellInput(23, 5, "P1");
      store.setCellInput(23, 6, "55");
      store.setCellInput(24, 5, "P2");
      store.setCellInput(24, 6, "66");
      store.setCellInput(25, 5, "P3");
      store.setCellInput(25, 6, "77");
      store.setCellInput(26, 5, "P1");
      store.setCellInput(26, 6, "9");
      store.setActiveCell({ row: 23, col: 5 });
    });

    rightClickCell(container, 23, 5);
    const menu = within(document.body).getByRole("menu", { name: "Cell actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Filter by cell value" }));

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.filters?.range).toEqual({
        start: { row: 21, col: 5 },
        end: { row: 26, col: 6 },
      });
      expect(sheet.filters?.criteria[5]).toEqual({ type: "equals", value: "P1" });
      expect(sheet.filteredRows).toEqual({ 22: true, 24: true, 25: true });
    });
  });

  it("creates a filter from the selected range and filters from the header button menu", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({ persistence: null, rows: 20, cols: 10, displayLanguage: "en" });
    mockGridLayout();

    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Status");
      store.setCellInput(0, 1, "Amount");
      store.setCellInput(1, 0, "Open");
      store.setCellInput(1, 1, "10");
      store.setCellInput(2, 0, "Closed");
      store.setCellInput(2, 1, "20");
      store.setCellInput(3, 0, "Pending");
      store.setCellInput(3, 1, "30");
      store.setCellInput(4, 0, "Open");
      store.setCellInput(4, 1, "40");
      store.setSelection({ row: 0, col: 0 }, { row: 4, col: 1 });
    });

    rightClickCell(container, 2, 0);
    let menu = within(document.body).getByRole("menu", { name: "Cell actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Create filter" }));

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.filters?.range).toEqual({
        start: { row: 0, col: 0 },
        end: { row: 4, col: 1 },
      });
      expect(sheet.filters?.criteria).toEqual({});
      expect(within(container).getByTestId("filter-header-button-0")).toBeTruthy();
      expect(within(container).getByTestId("filter-header-button-1")).toBeTruthy();
      expect(within(container).getByTestId("filter-header-button-0").querySelectorAll("svg")).toHaveLength(1);
      expect(within(container).getByTestId("filter-header-button-1").querySelectorAll("svg")).toHaveLength(1);
    });

    await user.click(within(container).getByTestId("filter-header-button-0"));
    let filterDialog = within(document.body).getByRole("dialog", { name: "Filter Status" });
    const search = within(filterDialog).getByRole("textbox", { name: "Search values for Status" });
    await user.type(search, "pend");
    expect(within(filterDialog).getByRole("checkbox", { name: /Pending/ })).toBeTruthy();
    expect(within(filterDialog).queryByRole("checkbox", { name: /Closed/ })).toBeNull();

    await user.clear(search);
    await user.click(within(filterDialog).getByTestId("filter-header-menu-auto-apply"));

    await user.click(within(filterDialog).getByRole("checkbox", { name: /Open/ }));
    await user.click(within(filterDialog).getByRole("checkbox", { name: /Pending/ }));
    await user.click(within(filterDialog).getByRole("button", { name: "Apply Filter" }));

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.filters?.criteria[0]).toEqual({ type: "equals", value: "Closed" });
      expect(sheet.filteredRows).toEqual({ 1: true, 3: true, 4: true });
    });

    filterDialog = within(document.body).getByRole("dialog", { name: "Filter Status" });
    await user.click(within(filterDialog).getByRole("button", { name: "Clear Filter" }));

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.filters?.criteria).toEqual({});
      expect(sheet.filteredRows).toEqual({});
    });
  });

  it("supports keyboard navigation inside the filter header menu", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({ persistence: null, rows: 20, cols: 10, displayLanguage: "en" });
    mockGridLayout();

    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Status");
      store.setCellInput(1, 0, "Open");
      store.setCellInput(2, 0, "Closed");
      store.setCellInput(3, 0, "Pending");
      store.setSelection({ row: 0, col: 0 }, { row: 3, col: 0 });
    });

    rightClickCell(container, 1, 0);
    const menu = within(document.body).getByRole("menu", { name: "Cell actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Create filter" }));

    await waitFor(() => {
      expect(within(container).getByTestId("filter-header-button-0")).toBeTruthy();
    });

    const trigger = within(container).getByTestId("filter-header-button-0");
    await user.click(trigger);
    const filterDialog = within(document.body).getByRole("dialog", { name: "Filter Status" });
    const search = within(filterDialog).getByRole("textbox", { name: "Search values for Status" });
    await waitFor(() => {
      expect(document.activeElement).toBe(search);
    });

    await user.keyboard("{ArrowDown}");
    const selectAll = within(filterDialog).getByTestId("filter-header-menu-select-all-checkbox");
    expect(document.activeElement).toBe(selectAll);

    await user.keyboard("{ArrowDown}");
    const closed = within(filterDialog).getByRole("checkbox", { name: "Closed" }) as HTMLInputElement;
    expect(document.activeElement).toBe(closed);

    await user.keyboard("{Enter}");
    await waitFor(() => {
      expect(closed.checked).toBe(false);
      expect(useSpreadsheetStore.getState().getActiveSheet().filters?.criteria[0]).toEqual({
        type: "oneOf",
        values: ["Open", "Pending"],
        includeBlank: undefined,
      });
    });

    await user.keyboard("{ArrowUp}");
    expect(document.activeElement).toBe(selectAll);

    await user.keyboard("{Home}");
    const ascending = within(filterDialog).getByRole("button", { name: "Ascending" });
    expect(document.activeElement).toBe(ascending);

    await user.keyboard("{End}");
    const clearFilter = within(filterDialog).getByRole("button", { name: "Clear Filter" });
    expect(document.activeElement).toBe(clearFilter);

    fireEvent.keyDown(clearFilter, { key: "Tab" });
    expect(document.activeElement).toBe(ascending);

    fireEvent.keyDown(ascending, { key: "Tab", shiftKey: true });
    expect(document.activeElement).toBe(clearFilter);

    await user.keyboard("{Escape}");
    await waitFor(() => {
      expect(within(document.body).queryByRole("dialog", { name: "Filter Status" })).toBeNull();
      expect(document.activeElement).toBe(trigger);
    });
  });

  it("auto-applies compound text filters from the header button menu", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({ persistence: null, rows: 20, cols: 10, displayLanguage: "en" });
    mockGridLayout();

    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Status");
      store.setCellInput(1, 0, "P1");
      store.setCellInput(2, 0, "Q1");
      store.setCellInput(3, 0, "P2");
      store.setCellInput(4, 0, "R3");
      store.setSelection({ row: 0, col: 0 }, { row: 4, col: 0 });
    });

    rightClickCell(container, 1, 0);
    const menu = within(document.body).getByRole("menu", { name: "Cell actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Create filter" }));

    await waitFor(() => {
      expect(within(container).getByTestId("filter-header-button-0")).toBeTruthy();
    });

    await user.click(within(container).getByTestId("filter-header-button-0"));
    const filterDialog = within(document.body).getByRole("dialog", { name: "Filter Status" });
    expect(within(filterDialog).queryByTestId("filter-header-menu-condition-1-operator")).toBeNull();
    expect(within(filterDialog).queryByTestId("filter-header-menu-condition-relation-or")).toBeNull();

    await user.selectOptions(
      within(filterDialog).getByTestId("filter-header-menu-condition-0-operator"),
      "beginsWith",
    );
    expect(within(filterDialog).queryByTestId("filter-header-menu-condition-1-operator")).toBeNull();
    await user.type(within(filterDialog).getByTestId("filter-header-menu-condition-0-value"), "P");

    await waitFor(() => {
      expect(within(filterDialog).getByTestId("filter-header-menu-condition-1-operator")).toBeTruthy();
      expect(within(filterDialog).getByTestId("filter-header-menu-condition-relation-or")).toBeTruthy();
    });

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.filters?.criteria[0]).toEqual({ type: "beginsWith", value: "P" });
      expect(sheet.filteredRows).toEqual({ 2: true, 4: true });
    });

    await user.click(within(filterDialog).getByTestId("filter-header-menu-condition-relation-or"));
    await user.selectOptions(
      within(filterDialog).getByTestId("filter-header-menu-condition-1-operator"),
      "endsWith",
    );
    await user.type(within(filterDialog).getByTestId("filter-header-menu-condition-1-value"), "3");

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.filters?.criteria[0]).toEqual({
        type: "compound",
        operator: "or",
        criteria: [
          { type: "beginsWith", value: "P" },
          { type: "endsWith", value: "3" },
        ],
      });
      expect(sheet.filteredRows).toEqual({ 2: true });
    });
  });

  it("filters an explicit filter range by fill color from the header button menu", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({ persistence: null, rows: 20, cols: 10, displayLanguage: "en" });
    mockGridLayout();

    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Status");
      store.setCellInput(1, 0, "P1");
      store.setCellInput(2, 0, "P2");
      store.setCellInput(3, 0, "P3");

      store.setSelection({ row: 1, col: 0 }, { row: 1, col: 0 });
      formatSelectedCells({ bgColor: "#34A853" });
      store.setSelection({ row: 3, col: 0 }, { row: 3, col: 0 });
      formatSelectedCells({ bgColor: "#34A853" });
      store.setSelection({ row: 0, col: 0 }, { row: 3, col: 0 });
    });

    rightClickCell(container, 1, 0);
    const menu = within(document.body).getByRole("menu", { name: "Cell actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Create filter" }));

    await waitFor(() => {
      expect(within(container).getByTestId("filter-header-button-0")).toBeTruthy();
    });

    await user.click(within(container).getByTestId("filter-header-button-0"));
    const filterDialog = within(document.body).getByRole("dialog", { name: "Filter Status" });
    await user.click(within(filterDialog).getByTestId("filter-header-menu-filter-color"));
    expect(within(document.body).getByTestId("filter-header-menu-filter-color-menu")).toBeTruthy();
    await user.click(within(filterDialog).getByTestId("filter-header-menu-search"));
    await waitFor(() => {
      expect(within(document.body).queryByTestId("filter-header-menu-filter-color-menu")).toBeNull();
    });
    await user.click(within(filterDialog).getByTestId("filter-header-menu-filter-color"));
    expect((within(document.body).getByTestId("filter-header-menu-filter-color-target-textColor") as HTMLButtonElement).disabled).toBe(true);
    await user.click(within(document.body).getByTestId("filter-header-menu-filter-color-target-bgColor"));
    await user.click(within(document.body).getByTestId("filter-header-menu-filter-color-option-bgColor-34a853"));

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.filters?.criteria[0]).toEqual({
        type: "color",
        target: "bgColor",
        color: "#34a853",
      });
      expect(sheet.filteredRows).toEqual({ 2: true });
    });
  });

  it("opens nested filter color menus with the keyboard", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({ persistence: null, rows: 20, cols: 10, displayLanguage: "en" });
    mockGridLayout();

    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Status");
      store.setCellInput(1, 0, "P1");
      store.setCellInput(2, 0, "P2");
      store.setCellInput(3, 0, "P3");

      store.setSelection({ row: 1, col: 0 }, { row: 1, col: 0 });
      formatSelectedCells({ bgColor: "#34A853" });
      store.setSelection({ row: 0, col: 0 }, { row: 3, col: 0 });
    });

    rightClickCell(container, 1, 0);
    const menu = within(document.body).getByRole("menu", { name: "Cell actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Create filter" }));

    await waitFor(() => {
      expect(within(container).getByTestId("filter-header-button-0")).toBeTruthy();
    });

    await user.click(within(container).getByTestId("filter-header-button-0"));
    const filterDialog = within(document.body).getByRole("dialog", { name: "Filter Status" });
    const filterColorTrigger = within(filterDialog).getByTestId("filter-header-menu-filter-color");
    filterColorTrigger.focus();

    fireEvent.keyDown(filterColorTrigger, { key: "Enter" });
    const bgTarget = within(document.body).getByTestId("filter-header-menu-filter-color-target-bgColor");
    await waitFor(() => {
      expect(within(document.body).getByTestId("filter-header-menu-filter-color-menu")).toBeTruthy();
      expect(document.activeElement).toBe(bgTarget);
    });

    await user.keyboard("{ArrowRight}");
    const colorOption = within(document.body).getByTestId("filter-header-menu-filter-color-option-bgColor-34a853");
    await waitFor(() => {
      expect(document.activeElement).toBe(colorOption);
    });

    await user.keyboard("{ArrowLeft}");
    await waitFor(() => {
      expect(within(document.body).queryByTestId("filter-header-menu-filter-color-target-bgColor-menu")).toBeNull();
      expect(document.activeElement).toBe(bgTarget);
    });

    await user.keyboard("{Escape}");
    await waitFor(() => {
      expect(within(document.body).queryByTestId("filter-header-menu-filter-color-menu")).toBeNull();
      expect(document.activeElement).toBe(filterColorTrigger);
    });
  });

  it("sorts an explicit filter range by fill color from the header button menu", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({ persistence: null, rows: 20, cols: 10, displayLanguage: "en" });
    mockGridLayout();

    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Status");
      store.setCellInput(1, 0, "Pending");
      store.setCellInput(2, 0, "Open");
      store.setCellInput(3, 0, "Closed");

      store.setSelection({ row: 2, col: 0 }, { row: 2, col: 0 });
      formatSelectedCells({ bgColor: "#34A853" });
      store.setSelection({ row: 0, col: 0 }, { row: 3, col: 0 });
    });

    rightClickCell(container, 1, 0);
    const menu = within(document.body).getByRole("menu", { name: "Cell actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Create filter" }));

    await waitFor(() => {
      expect(within(container).getByTestId("filter-header-button-0")).toBeTruthy();
    });

    await user.click(within(container).getByTestId("filter-header-button-0"));
    const filterDialog = within(document.body).getByRole("dialog", { name: "Filter Status" });
    await user.click(within(filterDialog).getByTestId("filter-header-menu-sort-color"));
    expect((within(document.body).getByTestId("filter-header-menu-sort-color-target-textColor") as HTMLButtonElement).disabled).toBe(true);
    await user.click(within(document.body).getByTestId("filter-header-menu-sort-color-target-bgColor"));
    await user.click(within(document.body).getByTestId("filter-header-menu-sort-color-option-bgColor-34a853"));

    await waitFor(() => {
      const store = useSpreadsheetStore.getState();
      expect(store.getCellData(store.activeSheetId, 1, 0)?.input).toBe("Open");
      expect(store.getCellData(store.activeSheetId, 1, 0)?.format?.bgColor).toBe("#34A853");
    });

    await user.click(within(container).getByTestId("filter-header-button-0"));
    const reopenedDialog = within(document.body).getByRole("dialog", { name: "Filter Status" });
    expect(within(within(reopenedDialog).getByTestId("filter-header-menu-sort-color")).getByText("Cell Color")).toBeTruthy();
  });

  it("sorts an explicit filter range from the header button menu", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({ persistence: null, rows: 20, cols: 10, displayLanguage: "en" });
    mockGridLayout();

    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Status");
      store.setCellInput(0, 1, "Amount");
      store.setCellInput(1, 0, "Pending");
      store.setCellInput(1, 1, "30");
      store.setCellInput(2, 0, "Open");
      store.setCellInput(2, 1, "10");
      store.setCellInput(3, 0, "Closed");
      store.setCellInput(3, 1, "20");
      store.setSelection({ row: 0, col: 0 }, { row: 3, col: 1 });
    });

    rightClickCell(container, 2, 0);
    const menu = within(document.body).getByRole("menu", { name: "Cell actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Create filter" }));

    await waitFor(() => {
      expect(within(container).getByTestId("filter-header-button-0")).toBeTruthy();
    });

    await user.click(within(container).getByTestId("filter-header-button-0"));
    const filterDialog = within(document.body).getByRole("dialog", { name: "Filter Status" });
    await user.click(within(filterDialog).getByRole("button", { name: "Ascending" }));

    await waitFor(() => {
      const store = useSpreadsheetStore.getState();
      expect(store.getCellData(store.activeSheetId, 1, 0)?.input).toBe("Closed");
      expect(store.getCellData(store.activeSheetId, 2, 0)?.input).toBe("Open");
      expect(store.getCellData(store.activeSheetId, 3, 0)?.input).toBe("Pending");
    });
  });

  it("adapts filter condition operators to the column value type", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({
      persistence: null,
      rows: 20,
      cols: 10,
      locale: "fr-FR",
      decimalSeparator: ",",
      thousandsSeparator: ".",
      displayLanguage: "en",
    });
    mockGridLayout();

    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Product");
      store.setCellInput(0, 1, "Amount");
      store.setCellInput(1, 0, "P1");
      store.setCellInput(1, 1, "1,5");
      store.setCellInput(2, 0, "P2");
      store.setCellInput(2, 1, "3");
      store.setCellInput(3, 0, "P3");
      store.setCellInput(3, 1, "12,5");
      store.setSelection({ row: 0, col: 0 }, { row: 3, col: 1 });
    });

    rightClickCell(container, 1, 0);
    const menu = within(document.body).getByRole("menu", { name: "Cell actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Create filter" }));

    await waitFor(() => {
      expect(within(container).getByTestId("filter-header-button-0")).toBeTruthy();
      expect(within(container).getByTestId("filter-header-button-1")).toBeTruthy();
    });

    await user.click(within(container).getByTestId("filter-header-button-0"));
    const productDialog = within(document.body).getByRole("dialog", { name: "Filter Product" });
    const productOperator = within(productDialog).getByTestId(
      "filter-header-menu-condition-0-operator",
    ) as HTMLSelectElement;
    const productOperatorLabels = [...productOperator.options].map((option) => option.textContent);
    expect(productOperatorLabels).toContain("Begins With");
    expect(productOperatorLabels).not.toContain("Greater Than");

    fireEvent.keyDown(document, { key: "Escape" });
    await waitFor(() => {
      expect(within(document.body).queryByRole("dialog", { name: "Filter Product" })).toBeNull();
    });

    await user.click(within(container).getByTestId("filter-header-button-1"));
    const amountDialog = within(document.body).getByRole("dialog", { name: "Filter Amount" });
    const amountOperator = within(amountDialog).getByTestId(
      "filter-header-menu-condition-0-operator",
    ) as HTMLSelectElement;
    const amountOperatorLabels = [...amountOperator.options].map((option) => option.textContent);
    expect(amountOperatorLabels).toContain("Greater Than");
    expect(amountOperatorLabels).toContain("Blanks");
    expect(amountOperatorLabels).not.toContain("Begins With");

    await user.selectOptions(amountOperator, "greaterThan");
    const amountValueInput = within(amountDialog).getByTestId("filter-header-menu-condition-0-value") as HTMLInputElement;
    expect(amountValueInput.type).toBe("text");
    expect(amountValueInput.value).toBe("");
    fireEvent.change(amountValueInput, { target: { value: "2,5" } });
    expect(amountValueInput.value).toBe("2,5");
    expect(useSpreadsheetStore.getState().decimalSeparator).toBe(",");
    expect(useSpreadsheetStore.getState().thousandsSeparator).toBe(".");

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.filters?.criteria[1]).toEqual({ type: "greaterThan", value: 2.5 });
      expect(sheet.filteredRows).toEqual({ 1: true });
    });
  });

  it("hides rows from the row context menu and can show adjacent hidden rows", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    rightClickRowHeader(container, 2);
    let menu = within(document.body).getByRole("menu", { name: "Row actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Hide rows" }));

    await waitFor(() => {
      const state = useSpreadsheetStore.getState();
      expect(state.getActiveSheet().hiddenRows?.[2]).toBe(true);
      expect(state.selection.ranges[0]).toEqual({
        start: { row: 3, col: 0 },
        end: { row: 3, col: 9 },
      });
    });

    rightClickRowHeader(container, 3);
    menu = within(document.body).getByRole("menu", { name: "Row actions" });
    expect(within(menu).getByRole("menuitem", { name: "Show hidden rows" })).toBeTruthy();
    await user.click(within(menu).getByRole("menuitem", { name: "Show hidden rows" }));

    await waitFor(() => {
      const state = useSpreadsheetStore.getState();
      expect(state.getActiveSheet().hiddenRows?.[2]).toBeUndefined();
      expect(state.selection.ranges[0]).toEqual({
        start: { row: 3, col: 0 },
        end: { row: 3, col: 9 },
      });
    });
  });

  it("hides columns from the column context menu and can show adjacent hidden columns", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    rightClickColumnHeader(container, 2);
    let menu = within(document.body).getByRole("menu", { name: "Column actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Hide columns" }));

    await waitFor(() => {
      const state = useSpreadsheetStore.getState();
      expect(state.getActiveSheet().hiddenColumns?.[2]).toBe(true);
      expect(state.selection.ranges[0]).toEqual({
        start: { row: 0, col: 3 },
        end: { row: 19, col: 3 },
      });
    });

    rightClickColumnHeader(container, 3);
    menu = within(document.body).getByRole("menu", { name: "Column actions" });
    expect(within(menu).getByRole("menuitem", { name: "Show hidden columns" })).toBeTruthy();
    await user.click(within(menu).getByRole("menuitem", { name: "Show hidden columns" }));

    await waitFor(() => {
      const state = useSpreadsheetStore.getState();
      expect(state.getActiveSheet().hiddenColumns?.[2]).toBeUndefined();
      expect(state.selection.ranges[0]).toEqual({
        start: { row: 0, col: 3 },
        end: { row: 19, col: 3 },
      });
    });
  });

  it("keeps localized semicolon formulas intact when clicking refs from the formula bar", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({ persistence: null, rows: 20, cols: 10, locale: "fr-FR", decimalSeparator: "," });
    mockGridLayout();

    const { container } = render(<Spreadsheet />);
    const formulaBarInput = getFormulaBarInput(container);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setActiveCell({ row: 0, col: 2 });
      store.setCellInput(0, 0, "10");
      store.setCellInput(0, 1, "20");
    });

    await user.click(formulaBarInput);
    await user.keyboard("=SOMME(");

    clickCell(container, 0, 0);
    await waitFor(() => {
      expect(document.activeElement).toBe(formulaBarInput);
      expect(formulaBarInput.value).toBe("=SOMME(A1");
    });

    await user.keyboard(";");
    clickCell(container, 0, 1);
    await waitFor(() => {
      expect(document.activeElement).toBe(formulaBarInput);
      expect(formulaBarInput.value).toBe("=SOMME(A1;B1");
    });

    await user.keyboard(")");
    await user.keyboard("{Enter}");

    await waitFor(() => {
      const store = useSpreadsheetStore.getState();
      expect(store.getCellData(store.activeSheetId, 0, 2)?.input).toBe("=SUM(A1,B1)");
      expect(formulaBarInput.value).toBe("=SOMME(A1;B1)");
    });
  });

  it("commits exponentiation and postfix percent formulas from the formula bar", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const formulaBarInput = getFormulaBarInput(container);

    await user.click(formulaBarInput);
    await user.keyboard("12{Enter}");

    await waitFor(() => {
      const store = useSpreadsheetStore.getState();
      expect(store.selection.activeCell).toEqual({ row: 0, col: 0 });
      expect(store.getCellData(store.activeSheetId, 0, 0)?.input).toBe("12");
      expect(unwrapCellValue(store.getCellData(store.activeSheetId, 0, 0)?.value ?? null)).toBe(12);
      expect(formulaBarInput.value).toBe("12");
    });

    clickCell(container, 0, 1);
    await waitFor(() => {
      expect(useSpreadsheetStore.getState().selection.activeCell).toEqual({ row: 0, col: 1 });
    });

    await user.click(formulaBarInput);
    await user.keyboard("=A1^2{Enter}");

    await waitFor(() => {
      const store = useSpreadsheetStore.getState();
      expect(store.selection.activeCell).toEqual({ row: 0, col: 1 });
      expect(store.getCellData(store.activeSheetId, 0, 1)?.input).toBe("=A1^2");
      expect(unwrapCellValue(store.getCellData(store.activeSheetId, 0, 1)?.value ?? null)).toBe(144);
      expect(formulaBarInput.value).toBe("=A1^2");
    });

    clickCell(container, 0, 2);
    await waitFor(() => {
      expect(useSpreadsheetStore.getState().selection.activeCell).toEqual({ row: 0, col: 2 });
    });

    await user.click(formulaBarInput);
    await user.keyboard("=(A1+5)%{Enter}");

    await waitFor(() => {
      const store = useSpreadsheetStore.getState();
      expect(store.selection.activeCell).toEqual({ row: 0, col: 2 });
      expect(store.getCellData(store.activeSheetId, 0, 2)?.input).toBe("=(A1+5)%");
      expect(unwrapCellValue(store.getCellData(store.activeSheetId, 0, 2)?.value ?? null)).toBe(0.17);
      expect(formulaBarInput.value).toBe("=(A1+5)%");
    });
  });

  it("keeps arrow-based formula ref insertion moving after hitting a named cell", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const grid = getGrid(container);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setActiveCell({ row: 3, col: 1 });
      store.setSelection({ row: 1, col: 1 }, { row: 1, col: 1 });
      expect(defineNamedRange("Revenue")).toBe(true);
      store.setActiveCell({ row: 3, col: 1 });
    });

    grid.focus();
    await user.keyboard("=");

    let editor = within(grid).getByLabelText("Cell editor") as HTMLTextAreaElement;
    await waitFor(() => {
      expect(editor.value).toBe("=");
      expect(document.activeElement).toBe(editor);
    });

    await user.keyboard("{ArrowUp}");
    await waitFor(() => {
      editor = within(grid).getByLabelText("Cell editor") as HTMLTextAreaElement;
      expect(editor.value).toBe("=B3");
    });

    await user.keyboard("{ArrowUp}");
    await waitFor(() => {
      editor = within(grid).getByLabelText("Cell editor") as HTMLTextAreaElement;
      expect(editor.value).toBe("=Revenue");
    });

    await user.keyboard("{ArrowUp}");
    await waitFor(() => {
      editor = within(grid).getByLabelText("Cell editor") as HTMLTextAreaElement;
      expect(editor.value).toBe("=B1");
    });
  });

  it("assigns a workbook name from the name box for the current rectangular selection", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const nameBox = getNameBoxInput(container);

    act(() => {
      useSpreadsheetStore.getState().setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
    });

    expect(nameBox.value).toBe("A1:B2");

    await user.click(nameBox);
    await user.clear(nameBox);
    await user.type(nameBox, "Sales");
    expect(nameBox.value).toBe("Sales");
    await user.type(nameBox, "{Enter}");

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().namedRanges.SALES).toMatchObject({
        name: "Sales",
        sheetId: useSpreadsheetStore.getState().activeSheetId,
        start: { row: 0, col: 0 },
        end: { row: 1, col: 1 },
      });
    });
    expect(nameBox.value).toBe("Sales");

    act(() => {
      useSpreadsheetStore.getState().setActiveCell({ row: 2, col: 2 });
    });
    expect(nameBox.value).toBe("C3");

    act(() => {
      useSpreadsheetStore.getState().setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
    });
    expect(nameBox.value).toBe("Sales");
  });

  it("selects an existing workbook name from the name box on the same sheet", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const nameBox = getNameBoxInput(container);

    await user.click(nameBox);
    await user.clear(nameBox);
    await user.type(nameBox, "Sales{Enter}");

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().namedRanges.SALES).toMatchObject({
        name: "Sales",
        sheetId: useSpreadsheetStore.getState().activeSheetId,
        start: { row: 0, col: 0 },
        end: { row: 0, col: 0 },
      });
    });

    act(() => {
      useSpreadsheetStore.getState().setActiveCell({ row: 2, col: 2 });
    });
    expect(nameBox.value).toBe("C3");

    await user.click(nameBox);
    await user.clear(nameBox);
    await user.type(nameBox, "Sales{Enter}");

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().selection).toMatchObject({
        activeCell: { row: 0, col: 0 },
        ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      });
    });
    expect(useSpreadsheetStore.getState().namedRanges.SALES).toMatchObject({
      name: "Sales",
      sheetId: useSpreadsheetStore.getState().activeSheetId,
      start: { row: 0, col: 0 },
      end: { row: 0, col: 0 },
    });
    expect(nameBox.value).toBe("Sales");
    expect(nameBox.getAttribute("aria-invalid")).toBeNull();
  });

  it("selects an existing workbook name from the name box across sheets", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const nameBox = getNameBoxInput(container);

    let targetSheetId = "";
    act(() => {
      addSheet();
      targetSheetId = useSpreadsheetStore.getState().activeSheetId;
    });

    act(() => {
      const store = useSpreadsheetStore.getState();
      renameSheet(targetSheetId, "Input");
      setActiveSheet(targetSheetId);
      store.setSelection({ row: 1, col: 1 }, { row: 2, col: 2 });
      expect(defineNamedRange("Budget")).toBe(true);
      setActiveSheet(store.sheetOrder[0]!);
      store.setActiveCell({ row: 4, col: 4 });
    });

    expect(useSpreadsheetStore.getState().activeSheetId).not.toBe(targetSheetId);
    expect(nameBox.value).toBe("E5");

    await user.click(nameBox);
    await user.clear(nameBox);
    await user.type(nameBox, "Budget{Enter}");

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().activeSheetId).toBe(targetSheetId);
      expect(useSpreadsheetStore.getState().selection).toMatchObject({
        activeCell: { row: 1, col: 1 },
        ranges: [{ start: { row: 1, col: 1 }, end: { row: 2, col: 2 } }],
      });
    });
    expect(nameBox.value).toBe("Budget");
    expect(nameBox.getAttribute("aria-invalid")).toBeNull();
  });

  it("goes to a cell reference from the name box without defining a workbook name", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const nameBox = getNameBoxInput(container);

    await user.click(nameBox);
    await user.clear(nameBox);
    await user.type(nameBox, "C4{Enter}");

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().selection).toMatchObject({
        activeCell: { row: 3, col: 2 },
        ranges: [{ start: { row: 3, col: 2 }, end: { row: 3, col: 2 } }],
      });
    });
    expect(useSpreadsheetStore.getState().namedRanges.C4).toBeUndefined();
    expect(nameBox.value).toBe("C4");
  });

  it("opens Go To from the keyboard and moves the active selection", async () => {
    const user = userEvent.setup();
    render(<Spreadsheet />);

    fireEvent.keyDown(document, { key: "F5" });

    const dialog = within(document.body).getByRole("dialog", { name: "Go To" });
    const input = within(dialog).getByLabelText("Reference") as HTMLInputElement;
    await user.clear(input);
    await user.type(input, "D5{Enter}");

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().selection).toMatchObject({
        activeCell: { row: 4, col: 3 },
        ranges: [{ start: { row: 4, col: 3 }, end: { row: 4, col: 3 } }],
      });
    });
    expect(within(document.body).queryByRole("dialog", { name: "Go To" })).toBeNull();
    expect(useSpreadsheetStore.getState().recentGoToTargets).toEqual(["D5"]);
  });

  it("opens compact Find from the keyboard and selects matches", async () => {
    const user = userEvent.setup();
    render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "needle");
      store.setCellInput(0, 2, "needle");
      store.setCellInput(1, 0, "=SUM(2,3)");
      store.setActiveCell({ row: 0, col: 0 });
    });

    fireEvent.keyDown(document, { key: "f", ctrlKey: true });

    const dialog = within(document.body).getByRole("dialog", { name: "Find" });
    const input = within(dialog).getByLabelText("Find what") as HTMLInputElement;
    await user.type(input, "needle");
    await user.click(within(dialog).getByRole("button", { name: "Find Next" }));

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().selection).toMatchObject({
        activeCell: { row: 0, col: 2 },
        ranges: [{ start: { row: 0, col: 2 }, end: { row: 0, col: 2 } }],
      });
    });
    expect(within(document.body).getByRole("dialog", { name: "Find" })).toBeTruthy();

    await user.click(within(dialog).getByRole("button", { name: "Find All" }));
    expect(within(dialog).getByText("2 cell(s) found")).toBeTruthy();
    await user.click(within(dialog).getByText("Sheet1!A1"));
    await waitFor(() => {
      expect(useSpreadsheetStore.getState().selection).toMatchObject({
        activeCell: { row: 0, col: 0 },
        ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      });
    });
    expect(useSpreadsheetStore.getState().recentGoToTargets).toEqual([]);

    await user.clear(input);
    await user.type(input, "SUM");
    await user.click(within(dialog).getByRole("button", { name: "Find Next" }));

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().selection).toMatchObject({
        activeCell: { row: 1, col: 0 },
        ranges: [{ start: { row: 1, col: 0 }, end: { row: 1, col: 0 } }],
      });
    });
  });

  it("returns focus to the grid after closing Find", async () => {
    render(<Spreadsheet />);

    fireEvent.keyDown(document, { key: "f", ctrlKey: true });

    const dialog = within(document.body).getByRole("dialog", { name: "Find" });
    expect(within(dialog).getByLabelText("Find what")).toBe(document.activeElement);

    fireEvent.keyDown(document, { key: "Escape" });

    await waitFor(() => {
      expect(within(document.body).queryByRole("dialog", { name: "Find" })).toBeNull();
      expect(within(document.body).getByTestId("grid-root")).toBe(document.activeElement);
    });
  });

  it("returns focus to the grid after closing modal dialogs", async () => {
    const user = userEvent.setup();
    render(<Spreadsheet />);
    const grid = within(document.body).getByTestId("grid-root");

    fireEvent.keyDown(document, { key: "t", ctrlKey: true });
    expect(within(document.body).getByRole("dialog", { name: "Create Table" })).toBeTruthy();
    fireEvent.keyDown(document, { key: "Escape" });
    await waitFor(() => {
      expect(within(document.body).queryByRole("dialog", { name: "Create Table" })).toBeNull();
      expect(grid).toBe(document.activeElement);
    });

    fireEvent.keyDown(document, { key: "F5" });
    expect(within(document.body).getByRole("dialog", { name: "Go To" })).toBeTruthy();
    fireEvent.keyDown(document, { key: "Escape" });
    await waitFor(() => {
      expect(within(document.body).queryByRole("dialog", { name: "Go To" })).toBeNull();
      expect(grid).toBe(document.activeElement);
    });

    await user.click(within(document.body).getByRole("button", { name: "Settings" }));
    expect(within(document.body).getByRole("dialog", { name: "Global settings" })).toBeTruthy();
    fireEvent.keyDown(document, { key: "Escape" });
    await waitFor(() => {
      expect(within(document.body).queryByRole("dialog", { name: "Global settings" })).toBeNull();
      expect(grid).toBe(document.activeElement);
    });

    await user.click(within(document.body).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(document.body).getByRole("complementary", { name: "Conditional formatting" });
    await waitFor(() => {
      expect(grid).toBe(document.activeElement);
    });
    await user.click(within(panel).getByRole("button", { name: "Close" }));
    await waitFor(() => {
      expect(within(document.body).queryByRole("complementary", { name: "Conditional formatting" })).toBeNull();
      expect(grid).toBe(document.activeElement);
    });
  });

  it("returns focus to the grid after applying a toolbar dropdown command", async () => {
    const user = userEvent.setup();
    render(<Spreadsheet />);
    const grid = within(document.body).getByTestId("grid-root");

    await user.click(within(document.body).getByTestId("font-family-button"));
    await user.click(within(document.body).getByRole("menuitemradio", {
      name: "Font family option: Georgia",
    }));

    await waitFor(() => {
      expect(grid).toBe(document.activeElement);
    });

    await user.click(within(document.body).getByRole("button", { name: "Undo (Ctrl+Z)" }));
    await waitFor(() => {
      expect(grid).toBe(document.activeElement);
    });

    await user.click(within(document.body).getByRole("button", { name: "Copy" }));
    await waitFor(() => {
      expect(grid).toBe(document.activeElement);
    });
  });

  it("opens compact Replace from the keyboard and replaces all matches with undo", async () => {
    const user = userEvent.setup();
    render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "old old");
      store.setCellInput(0, 1, "old");
    });

    fireEvent.keyDown(document, { key: "h", ctrlKey: true });

    const dialog = within(document.body).getByRole("dialog", { name: "Replace" });
    await user.type(within(dialog).getByLabelText("Find what"), "old");
    await user.type(within(dialog).getByLabelText("Replace with"), "new");
    await user.click(within(dialog).getByRole("button", { name: "Replace All" }));

    expect(within(dialog).getByText("3 replacement(s) made")).toBeTruthy();
    await waitFor(() => {
      const state = useSpreadsheetStore.getState();
      const sheet = state.sheets[state.activeSheetId]!;
      expect(sheet.cells[cellKey(0, 0)]?.input).toBe("new new");
      expect(sheet.cells[cellKey(0, 1)]?.input).toBe("new");
    });

    act(() => {
      undo();
    });

    await waitFor(() => {
      const state = useSpreadsheetStore.getState();
      const sheet = state.sheets[state.activeSheetId]!;
      expect(sheet.cells[cellKey(0, 0)]?.input).toBe("old old");
      expect(sheet.cells[cellKey(0, 1)]?.input).toBe("old");
    });
  });

  it("replaces the highlighted Find match and advances to the next match", async () => {
    const user = userEvent.setup();
    render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "old");
      store.setCellInput(0, 1, "old");
      store.setActiveCell({ row: 0, col: 0 });
    });

    fireEvent.keyDown(document, { key: "f", ctrlKey: true });

    const dialog = within(document.body).getByRole("dialog", { name: "Find" });
    await user.type(within(dialog).getByLabelText("Find what"), "old");
    await user.click(within(dialog).getByRole("button", { name: "Find Next" }));

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().selection.activeCell).toEqual({ row: 0, col: 1 });
    });

    await user.click(within(dialog).getByRole("button", { name: "Replace" }));
    await user.type(within(dialog).getByLabelText("Replace with"), "new");
    let replaceButtons = within(dialog).getAllByRole("button", { name: "Replace" });
    await user.click(replaceButtons[replaceButtons.length - 1]!);

    await waitFor(() => {
      const state = useSpreadsheetStore.getState();
      const sheet = state.sheets[state.activeSheetId]!;
      expect(sheet.cells[cellKey(0, 0)]?.input).toBe("old");
      expect(sheet.cells[cellKey(0, 1)]?.input).toBe("new");
      expect(state.selection.activeCell).toEqual({ row: 0, col: 0 });
    });

    replaceButtons = within(dialog).getAllByRole("button", { name: "Replace" });
    await user.click(replaceButtons[replaceButtons.length - 1]!);

    await waitFor(() => {
      const state = useSpreadsheetStore.getState();
      const sheet = state.sheets[state.activeSheetId]!;
      expect(sheet.cells[cellKey(0, 0)]?.input).toBe("new");
      expect(sheet.cells[cellKey(0, 1)]?.input).toBe("new");
      expect(state.selection.activeCell).toEqual({ row: 0, col: 0 });
    });
  });

  it("keeps Find and Replace dialog layout stable and matches settings label styling", async () => {
    const user = userEvent.setup();
    render(<Spreadsheet />);

    fireEvent.keyDown(document, { key: "f", ctrlKey: true });

    const dialog = within(document.body).getByRole("dialog", { name: "Find" });
    const findWhatLabel = within(dialog).getByText("Find what");
    expect(dialog.className).toContain("h-[300px]");
    expect(findWhatLabel.className).toContain("text-[13px]");
    expect(findWhatLabel.className).toContain("font-medium");
    expect(findWhatLabel.className).toContain("text-gray-700");
    expect(findWhatLabel.className).not.toContain("uppercase");
    expect(findWhatLabel.className).not.toContain("tracking-");

    await user.click(within(dialog).getByRole("button", { name: "Replace" }));

    expect(dialog.className).toContain("h-[300px]");
    const replaceWithLabel = within(dialog).getByText("Replace with");
    expect(replaceWithLabel.className).toContain("text-[13px]");
    expect(replaceWithLabel.className).toContain("font-medium");
    expect(replaceWithLabel.className).toContain("text-gray-700");
    expect(replaceWithLabel.className).not.toContain("uppercase");
    expect(replaceWithLabel.className).not.toContain("tracking-");

    await user.click(within(dialog).getByRole("button", { name: "Options >>" }));

    expect(dialog.className).toContain("h-[456px]");
    const optionsLabel = within(dialog).getByText("Options", { selector: "div" });
    expect(optionsLabel.className).toContain("text-[13px]");
    expect(optionsLabel.className).toContain("font-medium");
    expect(optionsLabel.className).toContain("text-gray-700");
    expect(optionsLabel.className).not.toContain("uppercase");
    expect(optionsLabel.className).not.toContain("tracking-");

    await user.click(within(dialog).getByRole("button", { name: "Find" }));

    expect(dialog.className).toContain("h-[456px]");
  });

  it("creates a table from the compact Create Table dialog", async () => {
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Product");
      store.setCellInput(0, 1, "Qty");
      store.setCellInput(1, 0, "Tea");
      store.setCellInput(1, 1, "3");
      store.setActiveCell({ row: 1, col: 1 });
    });

    fireEvent.keyDown(document, { key: "t", ctrlKey: true });

    const dialog = within(document.body).getByRole("dialog", { name: "Create Table" });
    const input = within(dialog).getByTestId("create-table-range-input") as HTMLInputElement;
    expect(input.value).toBe("=$A$1:$B$2");

    fireEvent.click(within(dialog).getByRole("button", { name: "OK" }));

    await waitFor(() => {
      expect(Object.values(useSpreadsheetStore.getState().tables)).toHaveLength(1);
    });
    const table = Object.values(useSpreadsheetStore.getState().tables)[0];
    expect(table).toMatchObject({
      name: "Table1",
      hasHeaders: true,
      range: {
        start: { row: 0, col: 0 },
        end: { row: 1, col: 1 },
      },
      columns: [
        { name: "Product", index: 0 },
        { name: "Qty", index: 1 },
      ],
    });
    expect(useSpreadsheetStore.getState().selection).toMatchObject({
      activeCell: { row: 0, col: 0 },
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 1, col: 1 } }],
    });
    const canvas = getGridCanvas(container);
    await waitFor(() => {
      expect(findLastCanvasFillRectIndex(canvas, TABLE_HEADER_FILL)).toBeGreaterThanOrEqual(0);
      expect(findLastCanvasFillRectIndex(canvas, TABLE_BANDED_ROW_FILL)).toBeGreaterThanOrEqual(0);
      expect(findLastCanvasFillRectIndex(canvas, TABLE_ACTIVE_BORDER)).toBeGreaterThanOrEqual(0);
    });
    expect(findLastCanvasTextOperation(canvas, "Product")?.fillStyle).toBe(TABLE_HEADER_TEXT);
    expect(within(document.body).queryByRole("dialog", { name: "Create Table" })).toBeNull();
    expect(within(container).getByRole("button", { name: "Create table" })).toBeTruthy();
  });

  it("renames and converts the active table from the toolbar", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Product");
      store.setCellInput(0, 1, "Qty");
      store.setCellInput(1, 0, "Tea");
      store.setCellInput(1, 1, "3");
      expect(createTableFromReference("A1:B2", true).ok).toBe(true);
    });

    expect(within(container).queryByTestId("toolbar-table-context")).toBeNull();
    const tableOptionsButton = within(container).getByTestId("toolbar-table-options") as HTMLButtonElement;
    expect(tableOptionsButton.disabled).toBe(false);

    await user.click(tableOptionsButton);

    const tableMenu = await within(container).findByTestId("toolbar-table-menu");
    expect(tableMenu.getAttribute("role")).toBe("dialog");
    expect(tableMenu.getAttribute("aria-label")).toBe("Table options");
    const nameInput = within(tableMenu).getByTestId("toolbar-table-name-input") as HTMLInputElement;
    expect(nameInput.value).toBe("Table1");

    await user.clear(nameInput);
    await user.type(nameInput, "SalesData{Enter}");

    await waitFor(() => {
      const table = Object.values(useSpreadsheetStore.getState().tables)[0];
      expect(table?.name).toBe("SalesData");
      expect((within(tableMenu).getByTestId("toolbar-table-name-input") as HTMLInputElement).value)
        .toBe("SalesData");
    });

    const renamedInput = within(tableMenu).getByTestId("toolbar-table-name-input") as HTMLInputElement;
    await user.clear(renamedInput);
    await user.type(renamedInput, "A1{Enter}");

    await waitFor(() => {
      const invalidInput = within(tableMenu).getByTestId("toolbar-table-name-input") as HTMLInputElement;
      expect(invalidInput.value).toBe("A1");
      expect(invalidInput.className).toContain("border-red-400");
      expect(Object.values(useSpreadsheetStore.getState().tables)[0]?.name).toBe("SalesData");
    });

    await user.click(within(tableMenu).getByRole("button", { name: "Convert to range" }));

    await waitFor(() => {
      expect(Object.values(useSpreadsheetStore.getState().tables)).toHaveLength(0);
    });
    expect(useSpreadsheetStore.getState().getCellData(
      useSpreadsheetStore.getState().activeSheetId,
      0,
      0,
    )?.input).toBe("Product");
    expect(within(container).queryByTestId("toolbar-table-name-input")).toBeNull();
    expect(within(container).queryByTestId("toolbar-table-menu")).toBeNull();
    expect(within(container).queryByTestId("toolbar-table-context")).toBeNull();
    expect(within(container).queryByTestId("table-resize-handle")).toBeNull();
    expect(hasTableResizeHandleCanvas(container)).toBe(false);
  });

  it("removes table duplicates from the toolbar dialog", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Product");
      store.setCellInput(0, 1, "Qty");
      store.setCellInput(0, 2, "Price");
      store.setCellInput(1, 0, "Tea");
      store.setCellInput(1, 1, "2");
      store.setCellInput(1, 2, "5");
      store.setCellInput(2, 0, "Coffee");
      store.setCellInput(2, 1, "3");
      store.setCellInput(2, 2, "7");
      store.setCellInput(3, 0, "Tea");
      store.setCellInput(3, 1, "2");
      store.setCellInput(3, 2, "9");
      store.setCellInput(3, 4, "outside");
      store.setCellInput(4, 0, "Mint");
      store.setCellInput(4, 1, "4");
      store.setCellInput(4, 2, "11");
      expect(createTableFromReference("A1:C5", true).ok).toBe(true);
      store.setActiveCell({ row: 1, col: 0 });
    });

    await user.click(within(container).getByTestId("toolbar-table-options"));
    const tableMenu = await within(container).findByTestId("toolbar-table-menu");
    await user.click(within(tableMenu).getByRole("button", { name: "Remove duplicates..." }));

    const dialog = within(document.body).getByRole("dialog", { name: "Remove Duplicates" });
    const priceCheckbox = within(dialog).getByRole("checkbox", { name: "Price" }) as HTMLInputElement;
    expect(priceCheckbox.checked).toBe(true);
    await user.click(priceCheckbox);
    await user.click(within(dialog).getByRole("button", { name: "OK" }));

    await waitFor(() => {
      const state = useSpreadsheetStore.getState();
      const table = Object.values(state.tables)[0];
      expect(table?.range).toEqual({
        start: { row: 0, col: 0 },
        end: { row: 3, col: 2 },
      });
      expect(state.getCellData(state.activeSheetId, 1, 0)?.input).toBe("Tea");
      expect(state.getCellData(state.activeSheetId, 2, 0)?.input).toBe("Coffee");
      expect(state.getCellData(state.activeSheetId, 3, 0)?.input).toBe("Mint");
      expect(state.getCellData(state.activeSheetId, 3, 4)?.input).toBe("outside");
      expect(state.getCellData(state.activeSheetId, 4, 0)).toBeUndefined();
    });
    await waitFor(() => {
      expect(within(document.body).queryByRole("dialog", { name: "Remove Duplicates" })).toBeNull();
      expect(within(document.body).getByTestId("grid-root")).toBe(document.activeElement);
    });
  });

  it("sorts the active table from the toolbar dialog", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Region");
      store.setCellInput(0, 1, "Product");
      store.setCellInput(0, 2, "Qty");
      store.setCellInput(1, 0, "West");
      store.setCellInput(1, 1, "Tea");
      store.setCellInput(1, 2, "1");
      store.setCellInput(2, 0, "East");
      store.setCellInput(2, 1, "Pear");
      store.setCellInput(2, 2, "2");
      store.setCellInput(2, 4, "outside");
      store.setCellInput(3, 0, "East");
      store.setCellInput(3, 1, "Banana");
      store.setCellInput(3, 2, "5");
      expect(createTableFromReference("A1:C4", true).ok).toBe(true);
      store.setActiveCell({ row: 1, col: 0 });
    });

    await user.click(within(container).getByTestId("toolbar-table-options"));
    const tableMenu = await within(container).findByTestId("toolbar-table-menu");
    await user.click(within(tableMenu).getByRole("button", { name: "Sort..." }));

    const dialog = within(document.body).getByRole("dialog", { name: "Sort" });
    await user.click(within(dialog).getByRole("button", { name: "Add Level" }));

    fireEvent.change(within(dialog).getByLabelText("Then by"), {
      target: { value: "2" },
    });
    fireEvent.change(within(dialog).getAllByLabelText("Order")[1]!, {
      target: { value: "desc" },
    });
    await user.click(within(dialog).getByRole("button", { name: "OK" }));

    await waitFor(() => {
      const state = useSpreadsheetStore.getState();
      expect(state.getCellData(state.activeSheetId, 1, 1)?.input).toBe("Banana");
      expect(state.getCellData(state.activeSheetId, 2, 1)?.input).toBe("Pear");
      expect(state.getCellData(state.activeSheetId, 3, 1)?.input).toBe("Tea");
      expect(state.getCellData(state.activeSheetId, 2, 4)?.input).toBe("outside");
      expect(Object.values(state.tables)[0]?.filter?.sort).toEqual({
        kind: "value",
        col: 0,
        order: "asc",
      });
    });
    await waitFor(() => {
      expect(within(document.body).queryByRole("dialog", { name: "Sort" })).toBeNull();
      expect(within(document.body).getByTestId("grid-root")).toBe(document.activeElement);
    });
  });

  it("returns focus to the grid after cancelling table toolbar dialogs", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const grid = within(document.body).getByTestId("grid-root");

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Region");
      store.setCellInput(0, 1, "Product");
      store.setCellInput(1, 0, "West");
      store.setCellInput(1, 1, "Tea");
      expect(createTableFromReference("A1:B2", true).ok).toBe(true);
      store.setActiveCell({ row: 1, col: 0 });
    });

    await user.click(within(container).getByTestId("toolbar-table-options"));
    let tableMenu = await within(container).findByTestId("toolbar-table-menu");
    await user.click(within(tableMenu).getByRole("button", { name: "Sort..." }));

    expect(within(document.body).getByRole("dialog", { name: "Sort" })).toBeTruthy();
    fireEvent.keyDown(document, { key: "Escape" });
    await waitFor(() => {
      expect(within(document.body).queryByRole("dialog", { name: "Sort" })).toBeNull();
      expect(grid).toBe(document.activeElement);
    });

    await user.click(within(container).getByTestId("toolbar-table-options"));
    tableMenu = await within(container).findByTestId("toolbar-table-menu");
    await user.click(within(tableMenu).getByRole("button", { name: "Remove duplicates..." }));
    expect(within(document.body).getByRole("dialog", { name: "Remove Duplicates" })).toBeTruthy();
    await user.click(within(document.body).getByRole("button", { name: "Cancel" }));
    await waitFor(() => {
      expect(within(document.body).queryByRole("dialog", { name: "Remove Duplicates" })).toBeNull();
      expect(grid).toBe(document.activeElement);
    });
  });

  it("enables table totals from the toolbar", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Product");
      store.setCellInput(0, 1, "Qty");
      store.setCellInput(1, 0, "Tea");
      store.setCellInput(1, 1, "3");
      expect(createTableFromReference("A1:B2", true).ok).toBe(true);
      store.setActiveCell({ row: 0, col: 1 });
    });

    await user.click(within(container).getByTestId("toolbar-table-options"));

    const tableMenu = await within(container).findByTestId("toolbar-table-menu");
    const totalToggle = within(tableMenu).getByRole("checkbox", { name: "Total row" }) as HTMLInputElement;
    expect(totalToggle.checked).toBe(false);
    expect(totalToggle.closest("label")?.className).toContain("whitespace-nowrap");

    await user.click(totalToggle);

    await waitFor(() => {
      const state = useSpreadsheetStore.getState();
      const table = Object.values(state.tables)[0];
      expect(table?.showTotals).toBe(true);
      expect(state.getCellData(state.activeSheetId, 2, 0)?.input).toBe("Total");
    });

    expect(within(tableMenu).queryByTestId("toolbar-table-total-function")).toBeNull();

    const canvas = getGridCanvas(container);
    await waitFor(() => {
      expect(findLastCanvasFillRectIndex(canvas, TABLE_TOTAL_ROW_FILL)).toBeGreaterThanOrEqual(0);
      const totalSeparatorLines = getCurrentCanvasFillRectOperations(canvas).filter((operation) =>
        operation.fillStyle === TABLE_TOTAL_ROW_SEPARATOR
        && operation.width === DEFAULT_COL_WIDTH * 2
        && operation.height === 1
      );
      expect(totalSeparatorLines.length).toBeGreaterThanOrEqual(2);
    });
  });

  it("updates table style options from the toolbar", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Product");
      store.setCellInput(0, 1, "Qty");
      store.setCellInput(0, 2, "Amount");
      store.setCellInput(0, 3, "Tax");
      store.setCellInput(1, 0, "Tea");
      store.setCellInput(1, 1, "3");
      store.setCellInput(1, 2, "30");
      store.setCellInput(1, 3, "3");
      store.setCellInput(2, 0, "Coffee");
      store.setCellInput(2, 1, "2");
      store.setCellInput(2, 2, "20");
      store.setCellInput(2, 3, "2");
      expect(createTableFromReference("A1:D3", true).ok).toBe(true);
      store.setActiveCell({ row: 1, col: 0 });
    });

    let tableId = "";
    await waitFor(() => {
      const table = Object.values(useSpreadsheetStore.getState().tables)[0];
      expect(table).toBeTruthy();
      tableId = table!.id;
      expect(within(container).getByTestId("filter-header-button-0")).toBeTruthy();
    });
    const canvas = getGridCanvas(container);
    await waitFor(() => {
      expect(findLastCanvasFillRectIndex(canvas, TABLE_HEADER_FILL)).toBeGreaterThanOrEqual(0);
      expect(findLastCanvasFillRectIndex(canvas, TABLE_BANDED_ROW_FILL)).toBeGreaterThanOrEqual(0);
    });

    act(() => {
      const store = useSpreadsheetStore.getState();
      expect(dispatchFilterHeaderMenuCommand({
        kind: "setFilterCriterion",
        filterTarget: { kind: "table", sheetId: store.activeSheetId, tableId },
        col: 0,
        criterion: { type: "equals", value: "Tea" },
      })).toBe(true);
    });
    await waitFor(() => {
      const state = useSpreadsheetStore.getState();
      expect(state.tables[tableId]?.filter?.criteria[0]).toEqual({ type: "equals", value: "Tea" });
      expect(state.getActiveSheet().filteredRows).toEqual({ 2: true });
    });

    await user.click(within(container).getByTestId("toolbar-table-options"));
    const tableMenu = await within(container).findByTestId("toolbar-table-menu");
    const headerRow = within(tableMenu).getByRole("checkbox", { name: "Header row" }) as HTMLInputElement;
    const bandedRows = within(tableMenu).getByRole("checkbox", { name: "Banded rows" }) as HTMLInputElement;
    const bandedColumns = within(tableMenu).getByRole("checkbox", { name: "Banded columns" }) as HTMLInputElement;
    const firstColumn = within(tableMenu).getByRole("checkbox", { name: "First column" }) as HTMLInputElement;
    const lastColumn = within(tableMenu).getByRole("checkbox", { name: "Last column" }) as HTMLInputElement;
    const filterButton = within(tableMenu).getByRole("checkbox", { name: "Filter button" }) as HTMLInputElement;

    expect(headerRow.checked).toBe(true);
    expect(bandedRows.checked).toBe(true);
    expect(bandedColumns.checked).toBe(false);
    expect(firstColumn.checked).toBe(false);
    expect(lastColumn.checked).toBe(false);
    expect(filterButton.checked).toBe(true);

    await user.click(bandedRows);
    await user.click(bandedColumns);
    await user.click(firstColumn);
    await user.click(lastColumn);
    await user.click(filterButton);
    await user.click(headerRow);

    await waitFor(() => {
      const state = useSpreadsheetStore.getState();
      const table = state.tables[tableId];
      expect(table?.style).toMatchObject({
        showHeaderRow: false,
        showFilterButtons: false,
        bandedRows: false,
        bandedColumns: true,
        firstColumn: true,
        lastColumn: true,
      });
      expect(table?.filter).toBeUndefined();
      expect(state.getActiveSheet().filteredRows).toEqual({});
    });
    expect(within(container).queryByTestId("filter-header-button-0")).toBeNull();

    await waitFor(() => {
      const fillRects = getCurrentCanvasFillRectOperations(canvas);
      expect(fillRects.some((operation) => operation.fillStyle === TABLE_HEADER_FILL)).toBe(false);
      expect(fillRects.some((operation) => operation.fillStyle === TABLE_BANDED_ROW_FILL)).toBe(false);
      expect(fillRects.some((operation) => operation.fillStyle === TABLE_BANDED_COLUMN_FILL)).toBe(true);
      expect(fillRects.some((operation) => operation.fillStyle === TABLE_EMPHASIZED_COLUMN_FILL)).toBe(true);
      expect(findLastCanvasTextOperation(canvas, "Tea")?.font).toContain("700");
      expect(findLastCanvasTextOperation(canvas, "Product")).toBeUndefined();
      expect(findLastCanvasTextOperation(canvas, "Amount")).toBeUndefined();
    });
  });

  it("fills calculated table columns from formula bar edits", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Product");
      store.setCellInput(0, 1, "Qty");
      store.setCellInput(0, 2, "Price");
      store.setCellInput(0, 3, "Amount");
      store.setCellInput(1, 0, "Tea");
      store.setCellInput(1, 1, "2");
      store.setCellInput(1, 2, "5");
      store.setCellInput(2, 0, "Coffee");
      store.setCellInput(2, 1, "3");
      store.setCellInput(2, 2, "7");
      expect(createTableFromReference("A1:D3", true).ok).toBe(true);
      store.setActiveCell({ row: 1, col: 3 });
    });

    const formulaBarInput = getFormulaBarInput(container);
    await user.click(formulaBarInput);
    fireEvent.change(formulaBarInput, {
      target: { value: "=[@Qty]*[@Price]" },
    });
    fireEvent.keyDown(formulaBarInput, { key: "Enter", code: "Enter" });

    await waitFor(() => {
      const state = useSpreadsheetStore.getState();
      const table = Object.values(state.tables)[0];
      expect(table?.columns[3]?.calculatedFormula).toBe("=[@Qty]*[@Price]");
      expect(state.getCellData(state.activeSheetId, 1, 3)?.input).toBe("=[@Qty]*[@Price]");
      expect(state.getCellData(state.activeSheetId, 2, 3)?.input).toBe("=[@Qty]*[@Price]");
      expect(unwrapCellValue(state.getCellData(state.activeSheetId, 1, 3)?.value ?? null)).toBe(10);
      expect(unwrapCellValue(state.getCellData(state.activeSheetId, 2, 3)?.value ?? null)).toBe(21);
    });
  });

  it("edits table body rows from the cell context menu", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Product");
      store.setCellInput(0, 1, "Qty");
      store.setCellInput(1, 0, "Tea");
      store.setCellInput(1, 1, "3");
      store.setCellInput(2, 0, "Coffee");
      store.setCellInput(2, 1, "4");
      expect(createTableFromReference("A1:B3", true).ok).toBe(true);
      const table = Object.values(useSpreadsheetStore.getState().tables)[0];
      expect(table).toBeTruthy();
      expect(setTableTotalRow(table!.id, true)).toBeTruthy();
      expect(store.setTableColumnTotal(table!.id, 1, "sum")).toBeTruthy();
      store.setActiveCell({ row: 1, col: 0 });
    });

    rightClickCell(container, 1, 0);
    let menu = within(document.body).getByRole("menu", { name: "Cell actions" });
    const tableTrigger = within(menu).getByRole("menuitem", { name: "Table" });
    expect(tableTrigger).toBeTruthy();
    await user.hover(tableTrigger);
    let tableMenu = await within(document.body).findByTestId("grid-context-menu-table");
    expect(tableMenu.style.minWidth).toBe("244px");
    expect(within(tableMenu).getByRole("menuitem", { name: "Insert rows above" })).toBeTruthy();
    expect(within(tableMenu).getByRole("menuitem", { name: "Insert rows below" })).toBeTruthy();
    expect(within(tableMenu).getByRole("menuitem", { name: "Delete rows" })).toBeTruthy();

    await user.click(within(tableMenu).getByRole("menuitem", { name: "Insert rows below" }));

    await waitFor(() => {
      const state = useSpreadsheetStore.getState();
      const table = Object.values(state.tables)[0];
      expect(table?.range).toEqual({
        start: { row: 0, col: 0 },
        end: { row: 4, col: 1 },
      });
      expect(state.getCellData(state.activeSheetId, 2, 0)).toBeUndefined();
      expect(state.getCellData(state.activeSheetId, 4, 1)?.input).toBe("=SUBTOTAL(109,[Qty])");
      expect(state.selection.ranges[0]).toEqual({
        start: { row: 2, col: 0 },
        end: { row: 2, col: 1 },
      });
    });

    rightClickCell(container, 2, 0);
    menu = within(document.body).getByRole("menu", { name: "Cell actions" });
    await user.hover(within(menu).getByRole("menuitem", { name: "Table" }));
    tableMenu = await within(document.body).findByTestId("grid-context-menu-table");
    await user.click(within(tableMenu).getByRole("menuitem", { name: "Delete rows" }));

    await waitFor(() => {
      const state = useSpreadsheetStore.getState();
      const table = Object.values(state.tables)[0];
      expect(table?.range).toEqual({
        start: { row: 0, col: 0 },
        end: { row: 3, col: 1 },
      });
      expect(state.getCellData(state.activeSheetId, 3, 1)?.input).toBe("=SUBTOTAL(109,[Qty])");
    });
  });

  it("edits table columns from the cell context menu", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Product");
      store.setCellInput(0, 1, "Qty");
      store.setCellInput(0, 2, "Price");
      store.setCellInput(1, 0, "Tea");
      store.setCellInput(1, 1, "2");
      store.setCellInput(1, 2, "5");
      store.setCellInput(2, 0, "Coffee");
      store.setCellInput(2, 1, "3");
      store.setCellInput(2, 2, "7");
      expect(createTableFromReference("A1:C3", true).ok).toBe(true);
      const table = Object.values(useSpreadsheetStore.getState().tables)[0];
      expect(table).toBeTruthy();
      expect(setTableTotalRow(table!.id, true)).toBeTruthy();
      expect(store.setTableColumnTotal(table!.id, 2, "sum")).toBeTruthy();
      store.setActiveCell({ row: 1, col: 1 });
    });

    rightClickCell(container, 1, 1);
    let menu = within(document.body).getByRole("menu", { name: "Cell actions" });
    await user.hover(within(menu).getByRole("menuitem", { name: "Table" }));
    let tableMenu = await within(document.body).findByTestId("grid-context-menu-table");
    expect(within(tableMenu).getByRole("menuitem", { name: "Insert columns left" })).toBeTruthy();
    expect(within(tableMenu).getByRole("menuitem", { name: "Insert columns right" })).toBeTruthy();
    expect(within(tableMenu).getByRole("menuitem", { name: "Delete columns" })).toBeTruthy();

    await user.click(within(tableMenu).getByTestId("grid-context-menu-insert-table-columns-left"));

    await waitFor(() => {
      const state = useSpreadsheetStore.getState();
      const table = Object.values(state.tables)[0];
      expect(table?.range).toEqual({
        start: { row: 0, col: 0 },
        end: { row: 3, col: 3 },
      });
      expect(table?.columns.map((column) => column.name)).toEqual([
        "Product",
        "Column2",
        "Qty",
        "Price",
      ]);
      expect(state.getCellData(state.activeSheetId, 0, 1)?.input).toBe("Column2");
      expect(state.getCellData(state.activeSheetId, 3, 3)?.input).toBe("=SUBTOTAL(109,[Price])");
      expect(state.selection.ranges[0]).toEqual({
        start: { row: 0, col: 1 },
        end: { row: 3, col: 1 },
      });
    });

    rightClickCell(container, 1, 1);
    menu = within(document.body).getByRole("menu", { name: "Cell actions" });
    await user.hover(within(menu).getByRole("menuitem", { name: "Table" }));
    tableMenu = await within(document.body).findByTestId("grid-context-menu-table");
    await user.click(within(tableMenu).getByTestId("grid-context-menu-delete-table-columns"));

    await waitFor(() => {
      const state = useSpreadsheetStore.getState();
      const table = Object.values(state.tables)[0];
      expect(table?.range).toEqual({
        start: { row: 0, col: 0 },
        end: { row: 3, col: 2 },
      });
      expect(table?.columns.map((column) => column.name)).toEqual(["Product", "Qty", "Price"]);
      expect(state.getCellData(state.activeSheetId, 3, 2)?.input).toBe("=SUBTOTAL(109,[Price])");
    });
  });

  it("uses visible table bounds for hidden-header table column context actions", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Product");
      store.setCellInput(0, 1, "Qty");
      store.setCellInput(0, 2, "Price");
      store.setCellInput(1, 0, "Tea");
      store.setCellInput(1, 1, "2");
      store.setCellInput(1, 2, "5");
      store.setCellInput(2, 0, "Coffee");
      store.setCellInput(2, 1, "3");
      store.setCellInput(2, 2, "7");
      expect(createTableFromReference("A1:C3", true).ok).toBe(true);
      const table = Object.values(useSpreadsheetStore.getState().tables)[0];
      expect(table).toBeTruthy();
      expect(setTableStyleOptions(table!.id, { showHeaderRow: false })).toBeTruthy();
      store.setActiveCell({ row: 1, col: 1 });
    });

    rightClickCell(container, 0, 1);
    let menu = within(document.body).getByRole("menu", { name: "Cell actions" });
    expect(within(menu).queryByRole("menuitem", { name: "Table" })).toBeNull();

    rightClickCell(container, 1, 1);
    menu = within(document.body).getByRole("menu", { name: "Cell actions" });
    await user.hover(within(menu).getByRole("menuitem", { name: "Table" }));
    let tableMenu = await within(document.body).findByTestId("grid-context-menu-table");
    await user.click(within(tableMenu).getByTestId("grid-context-menu-insert-table-columns-left"));

    await waitFor(() => {
      const state = useSpreadsheetStore.getState();
      const table = Object.values(state.tables)[0];
      expect(table?.range).toEqual({
        start: { row: 0, col: 0 },
        end: { row: 2, col: 3 },
      });
      expect(table?.columns.map((column) => column.name)).toEqual([
        "Product",
        "Column2",
        "Qty",
        "Price",
      ]);
      expect(state.selection.ranges[0]).toEqual({
        start: { row: 1, col: 1 },
        end: { row: 2, col: 1 },
      });
    });

    rightClickCell(container, 1, 1);
    menu = within(document.body).getByRole("menu", { name: "Cell actions" });
    await user.hover(within(menu).getByRole("menuitem", { name: "Table" }));
    tableMenu = await within(document.body).findByTestId("grid-context-menu-table");
    await user.click(within(tableMenu).getByTestId("grid-context-menu-delete-table-columns"));

    await waitFor(() => {
      const state = useSpreadsheetStore.getState();
      const table = Object.values(state.tables)[0];
      expect(table?.range).toEqual({
        start: { row: 0, col: 0 },
        end: { row: 2, col: 2 },
      });
      expect(table?.columns.map((column) => column.name)).toEqual(["Product", "Qty", "Price"]);
      expect(state.selection.ranges[0]).toEqual({
        start: { row: 1, col: 1 },
        end: { row: 2, col: 1 },
      });
    });
  });

  it("sets table total functions from the active total-row cell", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Product");
      store.setCellInput(0, 1, "Qty");
      store.setCellInput(1, 0, "Tea");
      store.setCellInput(1, 1, "3");
      expect(createTableFromReference("A1:B2", true).ok).toBe(true);
      const table = Object.values(useSpreadsheetStore.getState().tables)[0];
      expect(table).toBeTruthy();
      expect(setTableTotalRow(table!.id, true)).toMatchObject({
        showTotals: true,
      });
      store.setActiveCell({ row: 2, col: 1 });
    });

    const trigger = await within(container).findByTestId("table-total-function-button");
    expect(trigger.getAttribute("aria-expanded")).toBe("false");
    expect(Number.parseFloat(trigger.style.left)).toBeGreaterThanOrEqual((DEFAULT_COL_WIDTH * 2) - 1);

    await user.click(trigger);

    const menu = within(container).getByRole("menu", { name: "Table total function" });
    expect(within(menu).getByRole("menuitemradio", { name: "None" }).getAttribute("aria-checked"))
      .toBe("true");

    await user.click(within(menu).getByRole("menuitemradio", { name: "Average" }));

    await waitFor(() => {
      const state = useSpreadsheetStore.getState();
      const table = Object.values(state.tables)[0];
      expect(table?.columns[1].total).toEqual({ function: "average" });
      expect(state.getCellData(state.activeSheetId, 2, 1)?.input).toBe("=SUBTOTAL(101,[Qty])");
      expect(within(container).queryByTestId("table-total-function-menu")).toBeNull();
    });
  });

  it("keeps localized table total function menu labels unwrapped", async () => {
    resetSpreadsheetStore({ persistence: null, rows: 20, cols: 10, displayLanguage: "fr" });
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Produit");
      store.setCellInput(0, 1, "Quantite");
      store.setCellInput(1, 0, "P1");
      store.setCellInput(1, 1, "3");
      expect(createTableFromReference("A1:B2", true).ok).toBe(true);
      const table = Object.values(useSpreadsheetStore.getState().tables)[0];
      expect(table).toBeTruthy();
      expect(setTableTotalRow(table!.id, true)).toMatchObject({
        showTotals: true,
      });
      store.setActiveCell({ row: 2, col: 1 });
    });

    await user.click(await within(container).findByTestId("table-total-function-button"));

    const menu = within(container).getByTestId("table-total-function-menu");
    expect(menu.style.minWidth).toBe("180px");
    const countNumbersOption = within(menu).getByRole("menuitemradio", {
      name: "Nombre de nombres",
    });
    expect(countNumbersOption.className).toContain("whitespace-nowrap");
    expect(within(menu).getByRole("menuitemradio", { name: "Écart type" })).toBeTruthy();
  });

  it("filters a table from its header dropdown without creating a sheet range filter", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Status");
      store.setCellInput(0, 1, "Amount");
      store.setCellInput(1, 0, "Open");
      store.setCellInput(1, 1, "10");
      store.setCellInput(2, 0, "Closed");
      store.setCellInput(2, 1, "20");
      store.setCellInput(3, 0, "Open");
      store.setCellInput(3, 1, "30");
      expect(createTableFromReference("A1:B4", true).ok).toBe(true);
    });

    let tableId = "";
    await waitFor(() => {
      const table = Object.values(useSpreadsheetStore.getState().tables)[0];
      expect(table).toBeTruthy();
      tableId = table!.id;
      const trigger = within(container).getByTestId("filter-header-button-0");
      expect(trigger.getAttribute("data-filter-target")).toBe(
        `table:${useSpreadsheetStore.getState().activeSheetId}:${tableId}`,
      );
    });

    await user.click(within(container).getByTestId("filter-header-button-0"));
    const filterDialog = within(document.body).getByRole("dialog", { name: "Filter Status" });
    await user.click(within(filterDialog).getByRole("checkbox", { name: /Closed/ }));

    await waitFor(() => {
      const state = useSpreadsheetStore.getState();
      const table = state.tables[tableId];
      expect(table?.filter?.criteria[0]).toEqual({
        type: "equals",
        value: "Open",
      });
      expect(state.getActiveSheet().filters).toBeUndefined();
      expect(state.getActiveSheet().filteredRows).toEqual({ 2: true });
      expect(canClearRangeFilters()).toBe(false);
    });

    await user.click(within(filterDialog).getByRole("button", { name: "Clear Filter" }));
    await waitFor(() => {
      const state = useSpreadsheetStore.getState();
      expect(state.tables[tableId]?.filter).toBeUndefined();
      expect(state.getActiveSheet().filteredRows).toEqual({});
    });
  });

  it("sorts a table from its header dropdown and marks the sorted header", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Status");
      store.setCellInput(0, 1, "Amount");
      store.setCellInput(1, 0, "Pending");
      store.setCellInput(1, 1, "30");
      store.setCellInput(2, 0, "Open");
      store.setCellInput(2, 1, "10");
      store.setCellInput(3, 0, "Closed");
      store.setCellInput(3, 1, "20");
      expect(createTableFromReference("A1:B4", true).ok).toBe(true);
    });

    let tableId = "";
    await waitFor(() => {
      const table = Object.values(useSpreadsheetStore.getState().tables)[0];
      expect(table).toBeTruthy();
      tableId = table!.id;
      const amountFilterButton = within(container).getByTestId("filter-header-button-1");
      expect(amountFilterButton.getAttribute("data-sorted")).toBe("false");
      expect(amountFilterButton.className).toContain("bg-slate-100");
      expect(amountFilterButton.className).toContain("border-slate-400");
    });

    await user.click(within(container).getByTestId("filter-header-button-1"));
    const filterDialog = within(document.body).getByRole("dialog", { name: "Filter Amount" });
    await user.click(within(filterDialog).getByRole("button", { name: "Ascending" }));

    await waitFor(() => {
      const state = useSpreadsheetStore.getState();
      expect(state.getCellData(state.activeSheetId, 1, 0)?.input).toBe("Open");
      expect(state.getCellData(state.activeSheetId, 2, 0)?.input).toBe("Closed");
      expect(state.getCellData(state.activeSheetId, 3, 0)?.input).toBe("Pending");
      expect(state.tables[tableId]?.filter?.sort).toEqual({
        kind: "value",
        col: 1,
        order: "asc",
      });
      expect(state.getActiveSheet().filters).toBeUndefined();
      const amountFilterButton = within(container).getByTestId("filter-header-button-1");
      expect(amountFilterButton.getAttribute("data-sorted")).toBe("true");
      expect(amountFilterButton.className).toContain("bg-white");
      expect(amountFilterButton.className).toContain("border-blue-700");
    });

    await user.click(within(container).getByTestId("filter-header-button-1"));
    const reopenedDialog = within(document.body).getByRole("dialog", { name: "Filter Amount" });
    expect(within(reopenedDialog).getByRole("button", { name: "Ascending" }).getAttribute("aria-pressed"))
      .toBe("true");
  });

  it("resizes an active table from its bottom-right handle", () => {
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Product");
      store.setCellInput(0, 1, "Qty");
      store.setCellInput(0, 2, "Region");
      store.setCellInput(1, 0, "Tea");
      store.setCellInput(1, 1, "3");
      store.setCellInput(1, 2, "West");
      expect(createTableFromReference("A1:B2", true).ok).toBe(true);
    });

    expect(within(container).queryByTestId("table-resize-handle")).toBeNull();
    expect(hasTableResizeHandleCanvas(container)).toBe(true);
    const startX = ROW_HEADER_WIDTH + (2 * DEFAULT_COL_WIDTH);
    const startY = COL_HEADER_HEIGHT + (2 * DEFAULT_ROW_HEIGHT);
    const nearTargetX = ROW_HEADER_WIDTH + (2 * DEFAULT_COL_WIDTH) + 10;
    const nearTargetY = COL_HEADER_HEIGHT + (2 * DEFAULT_ROW_HEIGHT) + 6;
    const targetX = ROW_HEADER_WIDTH + (2 * DEFAULT_COL_WIDTH) + 60;
    const targetY = COL_HEADER_HEIGHT + (3 * DEFAULT_ROW_HEIGHT) + 18;

    pointerDownGridCanvas(container, {
      clientX: startX,
      clientY: startY,
      pointerId: 3,
    });
    fireEvent.mouseMove(document, {
      clientX: nearTargetX,
      clientY: nearTargetY,
      buttons: 1,
    });

    expect(hasTableResizePreviewCanvas(container)).toBe(true);
    expect(Object.values(useSpreadsheetStore.getState().tables)[0]?.range).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 1, col: 1 },
    });

    fireEvent.mouseUp(document, {
      clientX: nearTargetX,
      clientY: nearTargetY,
      button: 0,
    });
    expect(Object.values(useSpreadsheetStore.getState().tables)[0]?.range).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 1, col: 1 },
    });

    pointerDownGridCanvas(container, {
      clientX: startX,
      clientY: startY,
      pointerId: 4,
    });
    fireEvent.mouseMove(document, {
      clientX: targetX,
      clientY: targetY,
      buttons: 1,
    });
    fireEvent.mouseUp(document, {
      clientX: targetX,
      clientY: targetY,
      button: 0,
    });

    const table = Object.values(useSpreadsheetStore.getState().tables)[0];
    expect(table?.range).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 3, col: 2 },
    });
    expect(table?.columns.map((column) => column.name)).toEqual(["Product", "Qty", "Region"]);
    expect(hasTableResizePreviewCanvas(container)).toBe(false);
  });

  it("selects table column data from the top edge and the full table column on the second click", () => {
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Product");
      store.setCellInput(0, 1, "Qty");
      store.setCellInput(0, 2, "Region");
      store.setCellInput(1, 0, "Tea");
      store.setCellInput(1, 1, "3");
      store.setCellInput(1, 2, "West");
      store.setCellInput(2, 0, "Coffee");
      store.setCellInput(2, 1, "7");
      store.setCellInput(2, 2, "East");
      expect(createTableFromReference("A1:C3", true).ok).toBe(true);
    });

    const clientX = ROW_HEADER_WIDTH + DEFAULT_COL_WIDTH + 12;
    const clientY = COL_HEADER_HEIGHT + 2;
    clickGridCanvasPoint(container, clientX, clientY);

    expect(useSpreadsheetStore.getState().selection).toEqual({
      activeCell: { row: 1, col: 1 },
      ranges: [{
        start: { row: 1, col: 1 },
        end: { row: 2, col: 1 },
      }],
    });

    clickGridCanvasPoint(container, clientX, clientY);
    fireEvent.doubleClick(getGridCanvas(container), {
      clientX,
      clientY,
      button: 0,
      detail: 2,
    });

    expect(useSpreadsheetStore.getState().selection).toEqual({
      activeCell: { row: 0, col: 1 },
      ranges: [{
        start: { row: 0, col: 1 },
        end: { row: 2, col: 1 },
      }],
    });
    expect(useSpreadsheetStore.getState().editingCell).toBeNull();
  });

  it("keeps table edge selections on table fills instead of the normal range fill", async () => {
    const { container } = render(<Spreadsheet />);
    const canvas = getGridCanvas(container);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Product");
      store.setCellInput(0, 1, "Qty");
      store.setCellInput(0, 2, "Region");
      store.setCellInput(1, 0, "Tea");
      store.setCellInput(1, 1, "3");
      store.setCellInput(1, 2, "West");
      store.setCellInput(2, 0, "Coffee");
      store.setCellInput(2, 1, "7");
      store.setCellInput(2, 2, "East");
      expect(createTableFromReference("A1:C3", true).ok).toBe(true);
      store.setSelection({ row: 4, col: 4 }, { row: 5, col: 4 });
    });

    await waitFor(() => {
      expect(getCurrentCanvasFillRectOperations(canvas).some((operation) =>
        operation.fillStyle === NORMAL_RANGE_SELECTION_FILL
      )).toBe(true);
    });

    clickGridCanvasPoint(
      container,
      ROW_HEADER_WIDTH + DEFAULT_COL_WIDTH + 12,
      COL_HEADER_HEIGHT + 2,
    );

    await waitFor(() => {
      const fillRects = getCurrentCanvasFillRectOperations(canvas);
      expect(fillRects.some((operation) =>
        operation.fillStyle === TABLE_BANDED_ROW_FILL
        && operation.x === DEFAULT_COL_WIDTH
        && operation.y === DEFAULT_ROW_HEIGHT
        && operation.width === DEFAULT_COL_WIDTH
        && operation.height === DEFAULT_ROW_HEIGHT
      )).toBe(true);
      expect(fillRects.some((operation) =>
        operation.fillStyle === NORMAL_RANGE_SELECTION_FILL
      )).toBe(false);
    });
  });

  it("selects table rows from the left edge", () => {
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Product");
      store.setCellInput(0, 1, "Qty");
      store.setCellInput(0, 2, "Region");
      store.setCellInput(1, 0, "Tea");
      store.setCellInput(1, 1, "3");
      store.setCellInput(1, 2, "West");
      store.setCellInput(2, 0, "Coffee");
      store.setCellInput(2, 1, "7");
      store.setCellInput(2, 2, "East");
      expect(createTableFromReference("A1:C3", true).ok).toBe(true);
    });

    clickGridCanvasPoint(
      container,
      ROW_HEADER_WIDTH + 2,
      COL_HEADER_HEIGHT + (DEFAULT_ROW_HEIGHT * 2) + 8,
    );

    expect(useSpreadsheetStore.getState().selection).toEqual({
      activeCell: { row: 2, col: 0 },
      ranges: [{
        start: { row: 2, col: 0 },
        end: { row: 2, col: 2 },
      }],
    });
  });

  it("selects table data from the upper-left corner and the full table on the second click", () => {
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Product");
      store.setCellInput(0, 1, "Qty");
      store.setCellInput(0, 2, "Region");
      store.setCellInput(1, 0, "Tea");
      store.setCellInput(1, 1, "3");
      store.setCellInput(1, 2, "West");
      store.setCellInput(2, 0, "Coffee");
      store.setCellInput(2, 1, "7");
      store.setCellInput(2, 2, "East");
      expect(createTableFromReference("A1:C3", true).ok).toBe(true);
    });

    const clientX = ROW_HEADER_WIDTH + 2;
    const clientY = COL_HEADER_HEIGHT + 2;
    clickGridCanvasPoint(container, clientX, clientY);

    expect(useSpreadsheetStore.getState().selection).toEqual({
      activeCell: { row: 1, col: 0 },
      ranges: [{
        start: { row: 1, col: 0 },
        end: { row: 2, col: 2 },
      }],
    });

    clickGridCanvasPoint(container, clientX, clientY);

    expect(useSpreadsheetStore.getState().selection).toEqual({
      activeCell: { row: 0, col: 0 },
      ranges: [{
        start: { row: 0, col: 0 },
        end: { row: 2, col: 2 },
      }],
    });
  });

  it("supports Go To Special current region and last cell", async () => {
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Region");
      store.setCellInput(0, 1, "Value");
      store.setCellInput(1, 0, "North");
      store.setCellInput(1, 1, "10");
      store.setCellInput(6, 3, "Tail");
      store.setActiveCell({ row: 1, col: 1 });
    });

    fireEvent.keyDown(document, { key: "F5" });
    let dialog = within(document.body).getByRole("dialog", { name: "Go To" });
    fireEvent.click(within(dialog).getByRole("button", { name: "Special..." }));
    let specialDialog = within(document.body).getByRole("dialog", { name: "Go To Special" });
    fireEvent.click(within(specialDialog).getByLabelText("Current region"));
    fireEvent.click(within(specialDialog).getByRole("button", { name: "OK" }));

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().selection).toMatchObject({
        activeCell: { row: 0, col: 0 },
        ranges: [{ start: { row: 0, col: 0 }, end: { row: 1, col: 1 } }],
      });
    });
    expect(within(document.body).queryByRole("dialog", { name: "Go To" })).toBeNull();

    fireEvent.keyDown(document, { key: "F5" });
    dialog = within(document.body).getByRole("dialog", { name: "Go To" });
    fireEvent.click(within(dialog).getByRole("button", { name: "Special..." }));
    specialDialog = within(document.body).getByRole("dialog", { name: "Go To Special" });
    fireEvent.click(within(specialDialog).getByLabelText("Last cell"));
    fireEvent.click(within(specialDialog).getByRole("button", { name: "OK" }));

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().selection).toMatchObject({
        activeCell: { row: 6, col: 3 },
        ranges: [{ start: { row: 6, col: 3 }, end: { row: 6, col: 3 } }],
      });
    });
    expect(useSpreadsheetStore.getState().recentGoToTargets).toEqual(["D7", "A1:B2"]);
    expect((within(container).getByTestId("active-cell-label") as HTMLInputElement).value).toBe("D7");
  });

  it("uses the active cell as the current region when no data region exists", async () => {
    resetSpreadsheetStore({ persistence: null, rows: 120, cols: 20 });
    const { container } = render(<Spreadsheet />);

    act(() => {
      useSpreadsheetStore.getState().setActiveCell({ row: 99, col: 15 });
    });

    fireEvent.keyDown(document, { key: "F5" });
    const dialog = within(document.body).getByRole("dialog", { name: "Go To" });
    fireEvent.click(within(dialog).getByRole("button", { name: "Special..." }));
    const specialDialog = within(document.body).getByRole("dialog", { name: "Go To Special" });
    fireEvent.click(within(specialDialog).getByLabelText("Current region"));
    fireEvent.click(within(specialDialog).getByRole("button", { name: "OK" }));

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().selection).toMatchObject({
        activeCell: { row: 99, col: 15 },
        ranges: [{ start: { row: 99, col: 15 }, end: { row: 99, col: 15 } }],
      });
    });
    expect((within(container).getByTestId("active-cell-label") as HTMLInputElement).value).toBe("P100");
    expect(within(document.body).queryByRole("dialog", { name: "Go To" })).toBeNull();
  });

  it("supports Go To Special formula predicate selections", async () => {
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "10");
      store.setCellInput(0, 1, "=A1+5");
      store.setActiveCell({ row: 0, col: 0 });
    });

    fireEvent.keyDown(document, { key: "F5" });
    const dialog = within(document.body).getByRole("dialog", { name: "Go To" });
    fireEvent.click(within(dialog).getByRole("button", { name: "Special..." }));
    const specialDialog = within(document.body).getByRole("dialog", { name: "Go To Special" });
    fireEvent.click(within(specialDialog).getByLabelText("Formulas"));
    fireEvent.click(within(specialDialog).getByRole("button", { name: "OK" }));

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().selection).toMatchObject({
        activeCell: { row: 0, col: 1 },
        ranges: [{ start: { row: 0, col: 1 }, end: { row: 0, col: 1 } }],
      });
    });
    expect((within(container).getByTestId("active-cell-label") as HTMLInputElement).value).toBe("B1");
    expect(within(document.body).queryByRole("dialog", { name: "Go To" })).toBeNull();
  });

  it("supports multiline in-cell edits with Alt+Enter", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const grid = getGrid(container);

    (grid as HTMLDivElement).focus();
    await user.keyboard("hello");

    let editor = within(grid).getByLabelText("Cell editor") as HTMLTextAreaElement;
    expect(editor.value).toBe("hello");

    fireEvent.keyDown(editor, { key: "Enter", altKey: true });

    await waitFor(() => {
      editor = within(grid).getByLabelText("Cell editor") as HTMLTextAreaElement;
      expect(editor.value).toBe("hello\n");
      expect(useSpreadsheetStore.getState().editingCell).toEqual({ row: 0, col: 0 });
    });

    await user.keyboard("world");
    expect(editor.value).toBe("hello\nworld");

    await user.keyboard("{Enter}");

    const store = useSpreadsheetStore.getState();
    expect(store.editingCell).toBeNull();
    expect(store.getCellData(store.activeSheetId, 0, 0)?.input).toBe("hello\nworld");
    await waitFor(() => {
      const textOps = getCurrentCanvasTextOperations(getGridCanvas(container));
      expect(textOps.some((operation) => operation.text === "hello")).toBe(true);
      expect(textOps.some((operation) => operation.text === "world")).toBe(true);
    });
  });

  it("supports multiline formula-bar edits with Ctrl+Enter", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const formulaBarInput = getFormulaBarInput(container);
    const formulaBar = getFormulaBar(container);

    await user.click(formulaBarInput);
    await user.keyboard("hello");
    expect(formulaBarInput.value).toBe("hello");
    expect(formulaBar.style.height).toBe("28px");

    fireEvent.keyDown(formulaBarInput, { key: "Enter", ctrlKey: true });

    await waitFor(() => {
      expect(formulaBarInput.value).toBe("hello\n");
      expect(useSpreadsheetStore.getState().editingCell).toEqual({ row: 0, col: 0 });
      expect(formulaBar.style.height).toBe("28px");
    });

    await user.keyboard("world");
    expect(formulaBarInput.value).toBe("hello\nworld");
    expect(formulaBar.style.height).toBe("28px");

    await user.keyboard("{Enter}");

    const store = useSpreadsheetStore.getState();
    expect(store.editingCell).toBeNull();
    expect(store.selection.activeCell).toEqual({ row: 0, col: 0 });
    expect(store.getCellData(store.activeSheetId, 0, 0)?.input).toBe("hello\nworld");
  });

  it("autocompletes function names in the formula bar", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const formulaBarInput = getFormulaBarInput(container);

    await user.click(formulaBarInput);
    await user.keyboard("=su");

    await waitFor(() => {
      expect(getFormulaAutocompleteMenu()).toBeInstanceOf(HTMLDivElement);
    });
    expect(within(getFormulaAutocompleteMenu()).getByText("SUM")).toBeTruthy();

    await user.keyboard("{Enter}");

    await waitFor(() => {
      expect(formulaBarInput.value).toBe("=SUM(");
    });
    expect(within(document.body).queryByTestId("formula-autocomplete-menu")).toBeNull();
  });

  it("shows localized function parameter previews in autocomplete for decimal-comma formulas", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({
      persistence: null,
      rows: 20,
      cols: 10,
      locale: "fr-FR",
      decimalSeparator: ",",
      displayLanguage: "fr",
    });
    mockGridLayout();

    const { container } = render(<Spreadsheet />);
    const formulaBarInput = getFormulaBarInput(container);

    await user.click(formulaBarInput);
    await user.keyboard("=so");

    await waitFor(() => {
      expect(getFormulaAutocompleteMenu()).toBeInstanceOf(HTMLDivElement);
    });

    const sommeOption = within(getFormulaAutocompleteMenu())
      .getByText("SOMME")
      .closest('[role="option"]');
    expect(sommeOption?.textContent).toContain("Fonction");
    expect(sommeOption?.textContent).toContain("nombre1; [nombre2]; ...");

    await user.keyboard("{Enter}");
    await waitFor(() => {
      expect(formulaBarInput.value).toBe("=SOMME(");
      expect(getFormulaSignatureHelp().textContent).toContain("SOMME(nombre1; [nombre2]; ...)");
    });
  });

  it("shows localized name badges in autocomplete for French formulas", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({
      persistence: null,
      rows: 20,
      cols: 10,
      locale: "fr-FR",
      decimalSeparator: ",",
      displayLanguage: "fr",
    });
    mockGridLayout();

    const { container } = render(<Spreadsheet />);
    const formulaBarInput = getFormulaBarInput(container);

    act(() => {
      expect(defineNamedRange("Budget")).toBe(true);
    });

    await user.click(formulaBarInput);
    await user.keyboard("=bud");

    await waitFor(() => {
      expect(getFormulaAutocompleteMenu()).toBeInstanceOf(HTMLDivElement);
    });

    const budgetOption = within(getFormulaAutocompleteMenu())
      .getByText("Budget")
      .closest('[role="option"]');
    expect(budgetOption?.textContent).toContain("Nom");
  });

  it("uses display language for autocomplete badges independently from formula language", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({
      persistence: null,
      rows: 20,
      cols: 10,
      locale: "fr-FR",
      decimalSeparator: ",",
      displayLanguage: "en",
    });
    mockGridLayout();

    const { container } = render(<Spreadsheet />);
    const formulaBarInput = getFormulaBarInput(container);

    await user.click(formulaBarInput);
    await user.keyboard("=so");

    await waitFor(() => {
      expect(getFormulaAutocompleteMenu()).toBeInstanceOf(HTMLDivElement);
    });

    const sommeOption = within(getFormulaAutocompleteMenu())
      .getByText("SOMME")
      .closest('[role="option"]');
    expect(sommeOption?.textContent).toContain("Function");
    expect(sommeOption?.textContent).not.toContain("Fonction");
  });

  it("autocompletes workbook names while editing in-cell formulas", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const grid = getGrid(container);
    const formulaBar = getFormulaBar(container);

    act(() => {
      const store = useSpreadsheetStore.getState();
      expect(defineNamedRange("Budget")).toBe(true);
      store.setActiveCell({ row: 0, col: 1 });
    });

    grid.focus();
    await user.keyboard("=");
    await user.keyboard("bud");

    await waitFor(() => {
      expect(getFormulaAutocompleteMenu()).toBeInstanceOf(HTMLDivElement);
    });
    const autocompleteMenu = getFormulaAutocompleteMenu();
    const budgetOption = within(autocompleteMenu).getByText("Budget").closest('[role="option"]');
    expect(budgetOption?.textContent).toContain("Name");

    await user.keyboard("{Enter}");

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().editValue).toBe("=Budget");
    });
    expect((within(grid).getByLabelText("Cell editor") as HTMLTextAreaElement).value).toBe("=Budget");
    expect(formulaBar.querySelector('[data-testid="formula-autocomplete-menu"]')).toBeNull();
    expect(autocompleteMenu.className).toContain("fixed");
  });

  it("autocompletes same-row structured refs while editing in-cell formulas", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const grid = getGrid(container);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Product");
      store.setCellInput(0, 1, "Qty");
      store.setCellInput(0, 2, "Amount");
      store.setCellInput(1, 0, "Tea");
      store.setCellInput(1, 1, "3");
      expect(createTableFromReference("A1:C2", true).ok).toBe(true);
      store.setActiveCell({ row: 1, col: 2 });
      startEditing("=[@");
      setEditorSelection(3, 3);
      setFormulaAutocompleteIndex(0);
    });

    await waitFor(() => {
      expect(getFormulaAutocompleteMenu()).toBeInstanceOf(HTMLDivElement);
    });
    const autocompleteMenu = getFormulaAutocompleteMenu();
    const qtyOption = within(autocompleteMenu)
      .getByText("Qty")
      .closest('[role="option"]');
    expect(qtyOption?.textContent).toContain("Column");
    expect(qtyOption?.textContent).not.toContain("SalesData");

    await user.click(qtyOption as HTMLElement);

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().editValue).toBe("=[@Qty]");
    });
    expect((within(grid).getByLabelText("Cell editor") as HTMLTextAreaElement).value).toBe("=[@Qty]");
  });

  it("autocompletes explicit table current-row refs in two steps", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const grid = getGrid(container);
    let tableName = "Table1";

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Product");
      store.setCellInput(0, 1, "Qty");
      store.setCellInput(0, 2, "Amount");
      store.setCellInput(1, 0, "Tea");
      store.setCellInput(1, 1, "3");
      expect(createTableFromReference("A1:C2", true).ok).toBe(true);
      tableName = Object.values(useSpreadsheetStore.getState().tables)[0]?.name ?? tableName;
      store.setActiveCell({ row: 4, col: 0 });
      startEditing(`=${tableName}[`);
      setEditorSelection(tableName.length + 2, tableName.length + 2);
      setFormulaAutocompleteIndex(0);
    });

    await waitFor(() => {
      expect(getFormulaAutocompleteMenu()).toBeInstanceOf(HTMLDivElement);
    });
    const thisRowOption = within(getFormulaAutocompleteMenu())
      .getByText("@ - This Row")
      .closest('[role="option"]');
    expect(thisRowOption?.textContent).toContain("Reference");

    await user.click(thisRowOption as HTMLElement);

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().editValue).toBe(`=${tableName}[@`);
    });
    const qtyOption = within(getFormulaAutocompleteMenu())
      .getByText("Qty")
      .closest('[role="option"]');
    expect(qtyOption?.textContent).toContain("Column");
    expect(qtyOption?.textContent).not.toContain(tableName);

    await user.click(qtyOption as HTMLElement);

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().editValue).toBe(`=${tableName}[@Qty]`);
    });
    expect((within(grid).getByLabelText("Cell editor") as HTMLTextAreaElement).value)
      .toBe(`=${tableName}[@Qty]`);
  });

  it("shows function signature help in the formula bar and highlights the active argument", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const formulaBarInput = getFormulaBarInput(container);

    await user.click(formulaBarInput);
    await user.keyboard("=sum(");

    await waitFor(() => {
      expect(getFormulaSignatureHelp()).toBeInstanceOf(HTMLDivElement);
    });

    expect(getFormulaSignatureHelp().textContent).toContain("SUM(number1, [number2], ...)");
    expect(
      within(getFormulaSignatureHelp()).getByTestId("formula-signature-parameter-0").getAttribute("aria-current"),
    ).toBe("true");

    await user.keyboard("1,");

    await waitFor(() => {
      expect(getFormulaSignatureHelp().textContent).toContain("SUM(number1, [number2], ...)");
      expect(
        within(getFormulaSignatureHelp()).getByTestId("formula-signature-parameter-1").getAttribute("aria-current"),
      ).toBe("true");
    });
  });

  it("shows enum-style signature options and inserts the selected value in the formula bar", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const formulaBarInput = getFormulaBarInput(container);

    await user.click(formulaBarInput);
    await user.keyboard("=subtotal(");

    await waitFor(() => {
      expect(getFormulaSignatureOptions()).toBeInstanceOf(HTMLDivElement);
    });

    const sumOption = within(getFormulaSignatureOptions()).getByTestId("formula-signature-option-9");
    expect(sumOption.textContent).toContain("SUM");

    await user.click(sumOption);

    await waitFor(() => {
      expect(formulaBarInput.value).toBe("=subtotal(9");
    });
  });

  it("navigates enum-style signature options with the keyboard in the formula bar", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const formulaBarInput = getFormulaBarInput(container);

    await user.click(formulaBarInput);
    await user.keyboard("=subtotal(");

    await waitFor(() => {
      expect(getFormulaSignatureOptions()).toBeInstanceOf(HTMLDivElement);
    });

    const getOption = (value: string) =>
      within(getFormulaSignatureOptions()).getByTestId(`formula-signature-option-${value}`);

    expect(getOption("1").getAttribute("aria-selected")).toBe("true");

    await user.keyboard("{ArrowDown}");
    await waitFor(() => {
      expect(getOption("2").getAttribute("aria-selected")).toBe("true");
      expect(getFormulaAssistState().signatureOptionIndex).toBe(1);
    });

    await user.keyboard("{Enter}");
    await waitFor(() => {
      expect(formulaBarInput.value).toBe("=subtotal(2");
    });
    expect(document.activeElement).toBe(formulaBarInput);
  });

  it("uses tab to apply enum-style signature options while editing in-cell", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const grid = getGrid(container);

    grid.focus();
    await user.keyboard("=subtotal(");

    await waitFor(() => {
      expect(getFormulaSignatureOptions()).toBeInstanceOf(HTMLDivElement);
    });

    const editor = within(grid).getByLabelText("Cell editor") as HTMLTextAreaElement;

    await user.keyboard("{ArrowDown}");
    await waitFor(() => {
      expect(
        within(getFormulaSignatureOptions()).getByTestId("formula-signature-option-2").getAttribute("aria-selected"),
      ).toBe("true");
    });

    await user.keyboard("{Tab}");
    await waitFor(() => {
      expect(editor.value).toBe("=subtotal(2");
    });
    expect(document.activeElement).toBe(editor);
  });

  it("redisplays formulas and signature help with semicolon separators in decimal-comma mode", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const formulaBarInput = getFormulaBarInput(container);

    act(() => {
      const store = useSpreadsheetStore.getState();
      setSettings({ decimalSeparator: "," });
      store.setCellInput(0, 0, "=SUM(A1;B1)");
      store.setActiveCell({ row: 0, col: 0 });
    });

    await waitFor(() => {
      expect(formulaBarInput.value).toBe("=SUM(A1;B1)");
    });

    await user.click(formulaBarInput);

    await waitFor(() => {
      expect(getFormulaSignatureHelp().textContent).toContain("SUM(number1; [number2]; ...)");
    });
  });

  it("shows repeatable function signatures in the cell editor", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const grid = getGrid(container);

    grid.focus();
    await user.keyboard("=sumifs(");

    await waitFor(() => {
      expect(getFormulaSignatureHelp()).toBeInstanceOf(HTMLDivElement);
    });

    expect(getFormulaSignatureHelp().textContent).toContain(
      "SUMIFS(sum_range, criteria_range1, criteria1, [criteria_range2, criteria2], ...)",
    );
    expect(
      within(getFormulaSignatureHelp()).getByTestId("formula-signature-parameter-0").getAttribute("aria-current"),
    ).toBe("true");

    await user.keyboard('A1,B1,"x",C1,');

    await waitFor(() => {
      expect(
        within(getFormulaSignatureHelp()).getByTestId("formula-signature-parameter-4").getAttribute("aria-current"),
      ).toBe("true");
    });
  });

  it("shows signature help while editing an existing formula without popping autocomplete on cursor moves", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
      expect(defineNamedRange("HT")).toBe(true);
      store.setCellInput(0, 1, '=IF(HT>100, "gt 100", "lt 100")');
      doubleClickCell({ row: 0, col: 1 });
    });

    const editor = within(getGrid(container)).getByLabelText("Cell editor") as HTMLTextAreaElement;
    await user.click(editor);
    await waitFor(() => {
      expect(document.activeElement).toBe(editor);
      expect(editor.value).toBe('=IF(HT>100, "gt 100", "lt 100")');
      expect(getFormulaSignatureHelp().textContent).toContain(
        "IF(logical_test, value_if_true, [value_if_false])",
      );
    });
    expect(within(document.body).queryByTestId("formula-autocomplete-menu")).toBeNull();

    for (let index = 0; index < 25; index += 1) {
      await user.keyboard("{ArrowLeft}");
    }

    await waitFor(() => {
      expect(getFormulaSignatureHelp().textContent).toContain(
        "IF(logical_test, value_if_true, [value_if_false])",
      );
      expect(within(document.body).queryByTestId("formula-autocomplete-menu")).toBeNull();
    });
  });

  it("shows signature help when clicking the formula bar on an existing formula without popping autocomplete on cursor moves", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
      expect(defineNamedRange("HT")).toBe(true);
      store.setCellInput(0, 1, '=IF(HT>100, "gt 100", "lt 100")');
      store.setActiveCell({ row: 0, col: 1 });
    });

    const formulaBar = within(container).getByLabelText("Formula bar") as HTMLTextAreaElement;
    await user.click(formulaBar);

    await waitFor(() => {
      expect(document.activeElement).toBe(formulaBar);
      expect(formulaBar.value).toBe('=IF(HT>100, "gt 100", "lt 100")');
      expect(getFormulaSignatureHelp().textContent).toContain(
        "IF(logical_test, value_if_true, [value_if_false])",
      );
    });
    expect(within(document.body).queryByTestId("formula-autocomplete-menu")).toBeNull();

    for (let index = 0; index < 25; index += 1) {
      await user.keyboard("{ArrowLeft}");
    }

    await waitFor(() => {
      expect(getFormulaSignatureHelp().textContent).toContain(
        "IF(logical_test, value_if_true, [value_if_false])",
      );
      expect(within(document.body).queryByTestId("formula-autocomplete-menu")).toBeNull();
    });
  });

  it("navigates autocomplete suggestions with arrow keys and dismisses them with escape", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const grid = getGrid(container);

    grid.focus();
    await user.keyboard("=su");

    await waitFor(() => {
      expect(getFormulaAutocompleteMenu()).toBeInstanceOf(HTMLDivElement);
    });

    const getAutocompleteOption = (index: number) =>
      within(getFormulaAutocompleteMenu()).getByTestId(`formula-autocomplete-option-${index}`);

    expect(getAutocompleteOption(0).getAttribute("aria-selected")).toBe("true");

    await user.keyboard("{ArrowDown}");
    await waitFor(() => {
      expect(getAutocompleteOption(1).getAttribute("aria-selected")).toBe("true");
      expect(getFormulaAssistState().autocompleteIndex).toBe(1);
    });

    await user.keyboard("{ArrowDown}");
    await waitFor(() => {
      expect(getAutocompleteOption(2).getAttribute("aria-selected")).toBe("true");
      expect(getFormulaAssistState().autocompleteIndex).toBe(2);
    });

    await user.keyboard("{Escape}");
    await waitFor(() => {
      expect(within(document.body).queryByTestId("formula-autocomplete-menu")).toBeNull();
      expect(getFormulaAssistState().autocompleteIndex).toBe(-1);
    });
    expect(useSpreadsheetStore.getState().editValue).toBe("=su");
  });

  it("snaps the active autocomplete entry into view when the query narrows", async () => {
    const originalScrollIntoView = HTMLElement.prototype.scrollIntoView;
    const scrollIntoView = vi.fn();
    Object.defineProperty(HTMLElement.prototype, "scrollIntoView", {
      configurable: true,
      writable: true,
      value: scrollIntoView,
    });

    try {
      const user = userEvent.setup();
      const { container } = render(<Spreadsheet />);
      const grid = getGrid(container);

      act(() => {
        expect(defineNamedRange("Sales")).toBe(true);
      });

      grid.focus();
      await user.keyboard("=sum(s");

      await waitFor(() => {
        expect(getFormulaAutocompleteMenu()).toBeInstanceOf(HTMLDivElement);
      });

      scrollIntoView.mockClear();

      await user.keyboard("a");

      await waitFor(() => {
        const salesOption = within(getFormulaAutocompleteMenu()).getByText("Sales").closest('[role="option"]');
        expect(salesOption?.getAttribute("aria-selected")).toBe("true");
        expect(scrollIntoView).toHaveBeenCalled();
      });
    } finally {
      Object.defineProperty(HTMLElement.prototype, "scrollIntoView", {
        configurable: true,
        writable: true,
        value: originalScrollIntoView,
      });
    }
  });

  it("expands the row after committing a multiline edit", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const grid = getGrid(container);

    (grid as HTMLDivElement).focus();
    await user.keyboard("hello");

    const editor = within(grid).getByLabelText("Cell editor") as HTMLTextAreaElement;
    fireEvent.keyDown(editor, { key: "Enter", altKey: true });

    await waitFor(() => {
      expect((within(grid).getByLabelText("Cell editor") as HTMLTextAreaElement).value).toBe("hello\n");
    });

    await user.keyboard("world");
    await user.keyboard("{Enter}");

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().getActiveSheet().rowHeights[0]).toBe(44);
    });
  });

  it("shrinks a previously auto-expanded multiline row back to its base height", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const grid = getGrid(container);

    (grid as HTMLDivElement).focus();
    await user.keyboard("hello");

    let editor = within(grid).getByLabelText("Cell editor") as HTMLTextAreaElement;
    fireEvent.keyDown(editor, { key: "Enter", altKey: true });

    await waitFor(() => {
      expect((within(grid).getByLabelText("Cell editor") as HTMLTextAreaElement).value).toBe("hello\n");
    });

    await user.keyboard("world");
    await user.keyboard("{Enter}");

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().getActiveSheet().rowHeights[0]).toBe(44);
    });

    clickCell(container, 0, 0);
    await user.keyboard("x");
    editor = within(grid).getByLabelText("Cell editor") as HTMLTextAreaElement;
    expect(editor.value).toBe("x");
    await user.keyboard("{Enter}");

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().getActiveSheet().rowHeights[0]).toBe(DEFAULT_ROW_HEIGHT);
    });
  });

  it("shrinks a previously auto-expanded multiline row back to a manual base height", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const grid = getGrid(container);

    act(() => {
      useSpreadsheetStore.getState().setRowHeight(0, 40);
    });

    clickCell(container, 0, 0);
    await user.keyboard("hello");

    let editor = within(grid).getByLabelText("Cell editor") as HTMLTextAreaElement;
    fireEvent.keyDown(editor, { key: "Enter", altKey: true });

    await waitFor(() => {
      expect((within(grid).getByLabelText("Cell editor") as HTMLTextAreaElement).value).toBe("hello\n");
    });

    await user.keyboard("world");
    await user.keyboard("{Enter}");

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().getActiveSheet().rowHeights[0]).toBe(60);
    });

    clickCell(container, 0, 0);
    await user.keyboard("x");
    editor = within(grid).getByLabelText("Cell editor") as HTMLTextAreaElement;
    expect(editor.value).toBe("x");
    await user.keyboard("{Enter}");

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().getActiveSheet().rowHeights[0]).toBe(40);
    });
  });

  it("keeps cross-sheet formula editing on the formula bar when the in-cell editor is hidden", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const formulaBarInput = getFormulaBarInput(container);
    let sheet1Id = "";
    let sheet2Id = "";

    act(() => {
      const store = useSpreadsheetStore.getState();
      sheet1Id = store.activeSheetId;
      store.setCellInput(0, 0, "50");
      addSheet();
      sheet2Id = useSpreadsheetStore.getState().activeSheetId;
      useSpreadsheetStore.getState().setActiveCell({ row: 0, col: 0 });
    });

    await user.click(formulaBarInput);
    await user.keyboard("=");

    act(() => {
      setActiveSheet(sheet1Id);
    });

    await waitFor(() => {
      expect(document.activeElement).toBe(formulaBarInput);
      expect(useSpreadsheetStore.getState().editingSheetId).toBe(sheet2Id);
      expect(within(getGrid(container)).queryByLabelText("Cell editor")).toBeNull();
    });

    clickCell(container, 0, 0);

    await waitFor(() => {
      expect(document.activeElement).toBe(formulaBarInput);
      expect(formulaBarInput.value).toBe("=Sheet1!A1");
    });

    await user.keyboard("+1{Enter}");

    expect(useSpreadsheetStore.getState().editingCell).toBeNull();
    expect(useSpreadsheetStore.getState().getCellData(sheet2Id, 0, 0)?.input).toBe("=Sheet1!A1+1");
    expect(unwrapCellValue(useSpreadsheetStore.getState().getCellData(sheet2Id, 0, 0)?.value ?? null)).toBe(51);
  });

  it("activates the merge anchor when clicking a covered merged cell", async () => {
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Merged");
      store.setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
      mergeSelectedCells();
    });

    clickCell(container, 0, 1);

    expect(useSpreadsheetStore.getState().selection.activeCell).toEqual({ row: 0, col: 0 });
    expect(useSpreadsheetStore.getState().selection.ranges[0].end).toEqual({ row: 1, col: 1 });
  });

  it("toggles the merge toolbar button between merge and split modes", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      useSpreadsheetStore.getState().setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
    });

    const mergeButton = within(container).getByRole("button", { name: "Merge selected cells" });
    expect((mergeButton as HTMLButtonElement).disabled).toBe(false);
    expect((mergeButton as HTMLButtonElement).className).not.toContain("bg-blue-100");

    await user.click(mergeButton);

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().getActiveSheet().merges["0,0"]).toBeDefined();
    });

    const splitButton = within(container).getByRole("button", { name: "Split merged cells in selection" });
    expect((splitButton as HTMLButtonElement).className).toContain("bg-blue-100");
    expect((splitButton as HTMLButtonElement).className).toContain("text-blue-900");

    await user.click(splitButton);

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().getActiveSheet().merges).toEqual({});
    });

    expect((within(container).getByRole("button", { name: "Merge selected cells" }) as HTMLButtonElement).disabled).toBe(false);
  });

  it("merges the selection horizontally from the merge options menu", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      useSpreadsheetStore.getState().setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
    });

    await user.click(within(container).getByRole("button", { name: "Merge options" }));
    await user.click(within(container).getByRole("menuitem", { name: "Merge horizontally" }));

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().getActiveSheet().merges).toEqual({
        "0,0": {
          start: { row: 0, col: 0 },
          end: { row: 0, col: 1 },
        },
        "1,0": {
          start: { row: 1, col: 0 },
          end: { row: 1, col: 1 },
        },
      });
    });
    expect(useSpreadsheetStore.getState().selection.ranges[0]).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 1, col: 1 },
    });
  });

  it("merges the selection vertically from the merge options menu", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      useSpreadsheetStore.getState().setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
    });

    await user.click(within(container).getByRole("button", { name: "Merge options" }));
    await user.click(within(container).getByRole("menuitem", { name: "Merge vertically" }));

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().getActiveSheet().merges).toEqual({
        "0,0": {
          start: { row: 0, col: 0 },
          end: { row: 1, col: 0 },
        },
        "0,1": {
          start: { row: 0, col: 1 },
          end: { row: 1, col: 1 },
        },
      });
    });
    expect(useSpreadsheetStore.getState().selection.ranges[0]).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 1, col: 1 },
    });
  });

  it("extends the selection when the drag leaves the grid", () => {
    const { container } = render(<Spreadsheet />);
    const surface = getGridCanvas(container);
    const clientX = ROW_HEADER_WIDTH + 10;
    const clientY = COL_HEADER_HEIGHT + 6;

    fireEvent.pointerDown(surface, {
      clientX,
      clientY,
      button: 0,
      buttons: 1,
      isPrimary: true,
      pointerId: 1,
      pointerType: "mouse",
    });
    fireEvent.pointerMove(surface, {
      clientX: 1400,
      clientY: 850,
      button: 0,
      buttons: 1,
      isPrimary: true,
      pointerId: 1,
      pointerType: "mouse",
    });
    fireEvent.pointerUp(surface, {
      clientX: 1400,
      clientY: 850,
      button: 0,
      isPrimary: true,
      pointerId: 1,
      pointerType: "mouse",
    });

    expect(useSpreadsheetStore.getState().selection.activeCell).toEqual({ row: 0, col: 0 });
    expect(useSpreadsheetStore.getState().selection.ranges[0].end).toEqual({ row: 19, col: 9 });
  });

  it("adds a disjoint range on ctrl-click and hides the fill handle", () => {
    const { container } = render(<Spreadsheet />);
    const surface = getGridCanvas(container);

    clickCell(container, 0, 0);

    fireEvent.pointerDown(surface, {
      clientX: ROW_HEADER_WIDTH + (2 * DEFAULT_COL_WIDTH) + 10,
      clientY: COL_HEADER_HEIGHT + (2 * DEFAULT_ROW_HEIGHT) + 6,
      button: 0,
      buttons: 1,
      ctrlKey: true,
      isPrimary: true,
      pointerId: 2,
      pointerType: "mouse",
    });
    fireEvent.pointerMove(surface, {
      clientX: ROW_HEADER_WIDTH + (3 * DEFAULT_COL_WIDTH) + 10,
      clientY: COL_HEADER_HEIGHT + (3 * DEFAULT_ROW_HEIGHT) + 6,
      button: 0,
      buttons: 1,
      ctrlKey: true,
      isPrimary: true,
      pointerId: 2,
      pointerType: "mouse",
    });
    fireEvent.pointerUp(surface, {
      clientX: ROW_HEADER_WIDTH + (3 * DEFAULT_COL_WIDTH) + 10,
      clientY: COL_HEADER_HEIGHT + (3 * DEFAULT_ROW_HEIGHT) + 6,
      button: 0,
      ctrlKey: true,
      isPrimary: true,
      pointerId: 2,
      pointerType: "mouse",
    });

    expect(useSpreadsheetStore.getState().selection).toEqual({
      activeCell: { row: 2, col: 2 },
      ranges: [
        {
          start: { row: 0, col: 0 },
          end: { row: 0, col: 0 },
        },
        {
          start: { row: 2, col: 2 },
          end: { row: 3, col: 3 },
        },
      ],
    });
    expect(container.querySelectorAll("[data-selection-range-index]")).toHaveLength(0);
    expect(within(container).queryByTestId("fill-handle")).toBeNull();
    expect(getSelectionCanvasFillRects(container).some((operation) => operation.fillStyle === "#1a73e8")).toBe(false);
  });

  it("autofills from the fill handle without starting a neighboring selection", () => {
    const { container } = render(<Spreadsheet />);
    const startX = ROW_HEADER_WIDTH + DEFAULT_COL_WIDTH - 1;
    const startY = COL_HEADER_HEIGHT + DEFAULT_ROW_HEIGHT - 1;
    const targetX = startX;
    const targetY = COL_HEADER_HEIGHT + DEFAULT_ROW_HEIGHT + 6;

    act(() => {
      useSpreadsheetStore.getState().setCellInput(0, 0, "1");
      useSpreadsheetStore.getState().setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });
    expect(within(container).queryByTestId("fill-handle")).toBeNull();
    expect(getSelectionCanvasFillRects(container).some((operation) => operation.fillStyle === "#1a73e8")).toBe(true);

    pointerDownGridCanvas(container, {
      clientX: startX,
      clientY: startY,
      pointerId: 2,
    });
    fireEvent.mouseMove(document, {
      clientX: targetX,
      clientY: targetY,
      button: 0,
      buttons: 1,
    });
    fireEvent.mouseUp(document, {
      clientX: targetX,
      clientY: targetY,
      button: 0,
    });
    fireEvent.pointerUp(getGridCanvas(container), {
      clientX: targetX,
      clientY: targetY,
      button: 0,
      isPrimary: true,
      pointerId: 2,
      pointerType: "mouse",
    });

    const state = useSpreadsheetStore.getState();
    expect(state.selection.activeCell).toEqual({ row: 0, col: 0 });
    expect(state.selection.ranges[0].end).toEqual({ row: 1, col: 0 });
    expect(unwrapCellValue(state.getCellData(state.activeSheetId, 1, 0)?.value ?? null)).toBe(1);
  });

  it("shows a ghost guide for column resize and commits once on mouseup", () => {
    const { container } = render(<Spreadsheet />);
    const startX = ROW_HEADER_WIDTH + DEFAULT_COL_WIDTH;
    const nextX = startX + 40;

    mouseDownColumnResizeHandle(container, 0, {
      clientX: startX,
    });

    const overlay = within(container).getByTestId("resize-overlay") as HTMLDivElement;
    expect(overlay.style.cursor).toBe("col-resize");
    expect(document.body.style.cursor).toBe("col-resize");

    fireEvent.mouseMove(document, {
      clientX: nextX,
      clientY: COL_HEADER_HEIGHT / 2,
      buttons: 1,
    });

    expect(useSpreadsheetStore.getState().getActiveSheet().columnWidths[0]).toBeUndefined();
    expect((within(container).getByTestId("resize-ghost-line") as HTMLDivElement).style.left).toBe(`${nextX}px`);
    expect(within(container).getByTestId("resize-size-badge").textContent).toBe("140px");

    fireEvent.mouseUp(document, {
      clientX: nextX,
      clientY: COL_HEADER_HEIGHT / 2,
      button: 0,
    });

    expect(useSpreadsheetStore.getState().getActiveSheet().columnWidths[0]).toBe(140);
    expect(within(container).queryByTestId("resize-overlay")).toBeNull();
    expect(document.body.style.cursor).toBe("");
  });

  it("shows a ghost guide for row resize and commits once on mouseup", () => {
    const { container } = render(<Spreadsheet />);
    const startY = COL_HEADER_HEIGHT + DEFAULT_ROW_HEIGHT;
    const nextY = startY + 18;

    mouseDownRowResizeHandle(container, 0, {
      clientY: startY,
    });

    const overlay = within(container).getByTestId("resize-overlay") as HTMLDivElement;
    expect(overlay.style.cursor).toBe("row-resize");
    expect(document.body.style.cursor).toBe("row-resize");

    fireEvent.mouseMove(document, {
      clientX: ROW_HEADER_WIDTH / 2,
      clientY: nextY,
      buttons: 1,
    });

    expect(useSpreadsheetStore.getState().getActiveSheet().rowHeights[0]).toBeUndefined();
    expect((within(container).getByTestId("resize-ghost-line") as HTMLDivElement).style.top).toBe(`${nextY}px`);
    expect(within(container).getByTestId("resize-size-badge").textContent).toBe("42px");

    fireEvent.mouseUp(document, {
      clientX: ROW_HEADER_WIDTH / 2,
      clientY: nextY,
      button: 0,
    });

    expect(useSpreadsheetStore.getState().getActiveSheet().rowHeights[0]).toBe(42);
    expect(within(container).queryByTestId("resize-overlay")).toBeNull();
    expect(document.body.style.cursor).toBe("");
  });

  it("clamps row resize drag to the minimum row height", () => {
    const { container } = render(<Spreadsheet />);
    const startY = COL_HEADER_HEIGHT + DEFAULT_ROW_HEIGHT;
    const nextY = COL_HEADER_HEIGHT + MIN_ROW_HEIGHT - 4;

    mouseDownRowResizeHandle(container, 0, {
      clientY: startY,
    });

    fireEvent.mouseMove(document, {
      clientX: ROW_HEADER_WIDTH / 2,
      clientY: nextY,
      buttons: 1,
    });

    expect((within(container).getByTestId("resize-ghost-line") as HTMLDivElement).style.top)
      .toBe(`${COL_HEADER_HEIGHT + MIN_ROW_HEIGHT}px`);
    expect(within(container).getByTestId("resize-size-badge").textContent).toBe(`${MIN_ROW_HEIGHT}px`);

    fireEvent.mouseUp(document, {
      clientX: ROW_HEADER_WIDTH / 2,
      clientY: nextY,
      button: 0,
    });

    expect(useSpreadsheetStore.getState().getActiveSheet().rowHeights[0]).toBe(MIN_ROW_HEIGHT);
  });

  it("resizes all selected columns when dragging a selected column handle", () => {
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setSelection({ row: 0, col: 1 }, { row: 19, col: 1 });
      store.addSelectionRange({ row: 0, col: 3 }, { row: 19, col: 3 });
    });

    const startX = ROW_HEADER_WIDTH + (DEFAULT_COL_WIDTH * 4);
    const nextX = startX + 20;

    mouseDownColumnResizeHandle(container, 3, {
      clientX: startX,
    });

    fireEvent.mouseMove(document, {
      clientX: nextX,
      clientY: COL_HEADER_HEIGHT / 2,
      buttons: 1,
    });
    fireEvent.mouseUp(document, {
      clientX: nextX,
      clientY: COL_HEADER_HEIGHT / 2,
      button: 0,
    });

    const sheet = useSpreadsheetStore.getState().getActiveSheet();
    expect(sheet.columnWidths[1]).toBe(120);
    expect(sheet.columnWidths[3]).toBe(120);
    expect(sheet.columnWidths[2]).toBeUndefined();
  });

  it("resizes all selected rows when dragging a selected row handle", () => {
    const { container } = render(<Spreadsheet />);

    act(() => {
      useSpreadsheetStore.getState().setSelection({ row: 1, col: 0 }, { row: 3, col: 9 });
    });

    const startY = COL_HEADER_HEIGHT + (DEFAULT_ROW_HEIGHT * 4);
    const nextY = startY + 18;

    mouseDownRowResizeHandle(container, 3, {
      clientY: startY,
    });

    fireEvent.mouseMove(document, {
      clientX: ROW_HEADER_WIDTH / 2,
      clientY: nextY,
      buttons: 1,
    });
    fireEvent.mouseUp(document, {
      clientX: ROW_HEADER_WIDTH / 2,
      clientY: nextY,
      button: 0,
    });

    const sheet = useSpreadsheetStore.getState().getActiveSheet();
    expect(sheet.rowHeights[1]).toBe(42);
    expect(sheet.rowHeights[2]).toBe(42);
    expect(sheet.rowHeights[3]).toBe(42);
    expect(sheet.rowHeights[0]).toBeUndefined();
  });

  it("double-click auto-fits a column to the natural content width", () => {
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "A somewhat longer value");
      store.setColumnWidth(0, 260);
    });

    doubleClickColumnResizeHandle(container, 0);

    expect(useSpreadsheetStore.getState().getActiveSheet().columnWidths[0]).toBe(196);
  });

  it("double-click auto-fits a column narrower than the default width", () => {
    const { container } = render(<Spreadsheet />);

    act(() => {
      useSpreadsheetStore.getState().setCellInput(0, 0, "B");
    });

    doubleClickColumnResizeHandle(container, 0);

    expect(useSpreadsheetStore.getState().getActiveSheet().columnWidths[0]).toBe(30);
  });

  it("double-click auto-fits all selected columns", () => {
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setSelection({ row: 0, col: 1 }, { row: 19, col: 2 });
      store.setCellInput(0, 1, "ABCDEFGHIJKLM");
      store.setCellInput(0, 2, "ABCDEFGHIJKLMNOPQRST");
      store.setColumnWidth(1, 260);
      store.setColumnWidth(2, 260);
    });

    doubleClickColumnResizeHandle(container, 1);

    const sheet = useSpreadsheetStore.getState().getActiveSheet();
    expect(sheet.columnWidths[1]).toBe(116);
    expect(sheet.columnWidths[2]).toBe(172);
  });

  it("double-click auto-fits a row to the natural content height", () => {
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Row content");
      store.setRowHeight(0, 60);
    });

    doubleClickRowResizeHandle(container, 0);

    expect(useSpreadsheetStore.getState().getActiveSheet().rowHeights[0]).toBe(32);
  });

  it("double-click auto-fits all selected rows", () => {
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setSelection({ row: 1, col: 0 }, { row: 2, col: 9 });
      store.setCellInput(1, 0, "Row content");
      store.setCellInput(2, 0, "line1\nline2");
      store.setRowHeight(1, 60);
      store.setRowHeight(2, 60);
    });

    doubleClickRowResizeHandle(container, 1);

    const sheet = useSpreadsheetStore.getState().getActiveSheet();
    expect(sheet.rowHeights[1]).toBe(32);
    expect(sheet.rowHeights[2]).toBe(72);
  });

  it("selects an entire column from the header and shift-extends across columns", () => {
    const { container } = render(<Spreadsheet />);

    mouseDownColumnHeader(container, 1);

    expect(useSpreadsheetStore.getState().selection.activeCell).toEqual({ row: 0, col: 1 });
    expect(useSpreadsheetStore.getState().selection.ranges[0]).toEqual({
      start: { row: 0, col: 1 },
      end: { row: 19, col: 1 },
    });

    mouseDownColumnHeader(container, 3, {
      shiftKey: true,
    });

    expect(useSpreadsheetStore.getState().selection.activeCell).toEqual({ row: 0, col: 1 });
    expect(useSpreadsheetStore.getState().selection.ranges[0]).toEqual({
      start: { row: 0, col: 1 },
      end: { row: 19, col: 3 },
    });
  });

  it("selects an entire row from the header and shift-extends across rows", () => {
    const { container } = render(<Spreadsheet />);

    mouseDownRowHeader(container, 2);

    expect(useSpreadsheetStore.getState().selection.activeCell).toEqual({ row: 2, col: 0 });
    expect(useSpreadsheetStore.getState().selection.ranges[0]).toEqual({
      start: { row: 2, col: 0 },
      end: { row: 2, col: 9 },
    });

    mouseDownRowHeader(container, 4, {
      shiftKey: true,
    });

    expect(useSpreadsheetStore.getState().selection.activeCell).toEqual({ row: 2, col: 0 });
    expect(useSpreadsheetStore.getState().selection.ranges[0]).toEqual({
      start: { row: 2, col: 0 },
      end: { row: 4, col: 9 },
    });
  });

  it("drags across column headers to select multiple entire columns", () => {
    const { container } = render(<Spreadsheet />);

    mouseDownColumnHeader(container, 1);
    fireEvent.mouseMove(document, {
      clientX: ROW_HEADER_WIDTH + (DEFAULT_COL_WIDTH * 3) + 10,
      clientY: COL_HEADER_HEIGHT / 2,
      buttons: 1,
    });
    fireEvent.mouseUp(document, { button: 0 });

    expect(useSpreadsheetStore.getState().selection.activeCell).toEqual({ row: 0, col: 1 });
    expect(useSpreadsheetStore.getState().selection.ranges[0]).toEqual({
      start: { row: 0, col: 1 },
      end: { row: 19, col: 3 },
    });
  });

  it("drags across row headers to select multiple entire rows", () => {
    const { container } = render(<Spreadsheet />);

    mouseDownRowHeader(container, 2);
    fireEvent.mouseMove(document, {
      clientX: ROW_HEADER_WIDTH / 2,
      clientY: COL_HEADER_HEIGHT + (DEFAULT_ROW_HEIGHT * 4) + 6,
      buttons: 1,
    });
    fireEvent.mouseUp(document, { button: 0 });

    expect(useSpreadsheetStore.getState().selection.activeCell).toEqual({ row: 2, col: 0 });
    expect(useSpreadsheetStore.getState().selection.ranges[0]).toEqual({
      start: { row: 2, col: 0 },
      end: { row: 4, col: 9 },
    });
  });

  it("adds entire columns on ctrl-click from the header", () => {
    const { container } = render(<Spreadsheet />);

    mouseDownColumnHeader(container, 1);
    mouseDownColumnHeader(container, 3, {
      ctrlKey: true,
    });

    expect(useSpreadsheetStore.getState().selection).toEqual({
      activeCell: { row: 0, col: 3 },
      ranges: [
        {
          start: { row: 0, col: 1 },
          end: { row: 19, col: 1 },
        },
        {
          start: { row: 0, col: 3 },
          end: { row: 19, col: 3 },
        },
      ],
    });
  });

  it("adds entire row ranges on ctrl-drag from the header", () => {
    const { container } = render(<Spreadsheet />);

    mouseDownRowHeader(container, 1);
    mouseDownRowHeader(container, 3, {
      ctrlKey: true,
    });
    fireEvent.mouseMove(document, {
      clientX: ROW_HEADER_WIDTH / 2,
      clientY: COL_HEADER_HEIGHT + (DEFAULT_ROW_HEIGHT * 4) + 6,
      buttons: 1,
    });
    fireEvent.mouseUp(document, { button: 0 });

    expect(useSpreadsheetStore.getState().selection).toEqual({
      activeCell: { row: 3, col: 0 },
      ranges: [
        {
          start: { row: 1, col: 0 },
          end: { row: 1, col: 9 },
        },
        {
          start: { row: 3, col: 0 },
          end: { row: 4, col: 9 },
        },
      ],
    });
  });

  it("selects the full sheet from the corner header", () => {
    const { container } = render(<Spreadsheet />);

    act(() => {
      useSpreadsheetStore.getState().setSelection({ row: 2, col: 2 }, { row: 4, col: 4 });
    });

    fireEvent.mouseDown(getGrid(container), {
      clientX: ROW_HEADER_WIDTH / 2,
      clientY: COL_HEADER_HEIGHT / 2,
      button: 0,
    });

    expect(useSpreadsheetStore.getState().selection).toEqual({
      activeCell: { row: 0, col: 0 },
      ranges: [
        {
          start: { row: 0, col: 0 },
          end: { row: 19, col: 9 },
        },
      ],
    });
  });

  it("applies border presets from the toolbar", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    clickCell(container, 0, 0);

    await user.click(within(container).getByRole("button", { name: "Borders" }));
    await user.click(within(container).getByRole("menuitem", { name: "All Borders" }));

    const sheet = useSpreadsheetStore.getState().getActiveSheet();
    expect(getCellBorderStyle(sheet.borderEdges, 0, 0, "top")).toMatchObject({ color: "#111827", width: 1 });
    expect(getCellBorderStyle(sheet.borderEdges, 0, 0, "right")).toMatchObject({ color: "#111827", width: 1 });
    expect(getCellBorderStyle(sheet.borderEdges, 0, 0, "bottom")).toMatchObject({ color: "#111827", width: 1 });
    expect(getCellBorderStyle(sheet.borderEdges, 0, 0, "left")).toMatchObject({ color: "#111827", width: 1 });
  });

  it("applies inner horizontal borders from the toolbar", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      useSpreadsheetStore.getState().setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
    });

    await user.click(within(container).getByRole("button", { name: "Borders" }));
    await user.click(within(container).getByRole("menuitem", { name: "Inner Horizontal Borders" }));

    const sheet = useSpreadsheetStore.getState().getActiveSheet();
    expect(getCellBorderStyle(sheet.borderEdges, 0, 0, "bottom")).toMatchObject({ color: "#111827", width: 1 });
    expect(getCellBorderStyle(sheet.borderEdges, 0, 1, "bottom")).toMatchObject({ color: "#111827", width: 1 });
    expect(getCellBorderStyle(sheet.borderEdges, 1, 0, "top")).toMatchObject({ color: "#111827", width: 1 });
    expect(getCellBorderStyle(sheet.borderEdges, 1, 1, "top")).toMatchObject({ color: "#111827", width: 1 });
    expect(getCellBorderStyle(sheet.borderEdges, 0, 0, "top")).toBeUndefined();
    expect(getCellBorderStyle(sheet.borderEdges, 1, 1, "bottom")).toBeUndefined();
  });

  it("uses the pending border color and thickness from the toolbar", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    clickCell(container, 0, 0);

    await user.click(within(container).getByRole("button", { name: "Borders" }));
    fireEvent.change(within(container).getByLabelText("Border Color"), {
      target: { value: "#ff0000" },
    });
    await chooseBorderStroke(container, user, "Thick");
    await user.click(within(container).getByRole("menuitem", { name: "All Borders" }));

    const sheet = useSpreadsheetStore.getState().getActiveSheet();
    expect(getCellBorderStyle(sheet.borderEdges, 0, 0, "top")).toMatchObject({ color: "#ff0000", width: 3, lineStyle: "solid" });
    expect(getCellBorderStyle(sheet.borderEdges, 0, 0, "right")).toMatchObject({ color: "#ff0000", width: 3, lineStyle: "solid" });
    expect(getCellBorderStyle(sheet.borderEdges, 0, 0, "bottom")).toMatchObject({ color: "#ff0000", width: 3, lineStyle: "solid" });
    expect(getCellBorderStyle(sheet.borderEdges, 0, 0, "left")).toMatchObject({ color: "#ff0000", width: 3, lineStyle: "solid" });
  });

  it("uses dashed border strokes from the toolbar menu", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    clickCell(container, 1, 1);

    await user.click(within(container).getByRole("button", { name: "Borders" }));
    fireEvent.change(within(container).getByLabelText("Border Color"), {
      target: { value: "#ff0000" },
    });
    await chooseBorderStroke(container, user, "Dashed");
    await user.click(within(container).getByRole("menuitem", { name: "All Borders" }));

    const sheet = useSpreadsheetStore.getState().getActiveSheet();
    expect(getCellBorderStyle(sheet.borderEdges, 1, 1, "top")).toMatchObject({ color: "#ff0000", width: 1, lineStyle: "dashed" });

    const redSegments = getBorderCanvasFillRects(container).filter((operation) =>
      operation.fillStyle === "#ff0000" && operation.y === 24 && operation.height === 1
    );
    expect(redSegments.length).toBeGreaterThan(1);
    expect(redSegments[0]).toMatchObject({ x: 99.5, y: 24, width: 4, height: 1 });
  });

  it("keeps existing inner border styles when outside borders are restyled from the toolbar", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
      applyBorderPreset("all");
    });

    await user.click(within(container).getByRole("button", { name: "Borders" }));
    fireEvent.change(within(container).getByLabelText("Border Color"), {
      target: { value: "#ff0000" },
    });
    await chooseBorderStroke(container, user, "Thick");
    await user.click(within(container).getByRole("menuitem", { name: "Outside Borders" }));

    const sheet = useSpreadsheetStore.getState().getActiveSheet();
    expect(getCellBorderStyle(sheet.borderEdges, 0, 0, "top")).toMatchObject({ color: "#ff0000", width: 3, lineStyle: "solid" });
    expect(getCellBorderStyle(sheet.borderEdges, 0, 0, "left")).toMatchObject({ color: "#ff0000", width: 3, lineStyle: "solid" });
    expect(getCellBorderStyle(sheet.borderEdges, 0, 0, "right")).toMatchObject({ color: "#111827", width: 1, lineStyle: "solid" });
    expect(getCellBorderStyle(sheet.borderEdges, 0, 0, "bottom")).toMatchObject({ color: "#111827", width: 1, lineStyle: "solid" });
  });

  it("joins thick border corners into a clean centered overlay frame", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    clickCell(container, 1, 1);

    await user.click(within(container).getByRole("button", { name: "Borders" }));
    fireEvent.change(within(container).getByLabelText("Border Color"), {
      target: { value: "#ff0000" },
    });
    await chooseBorderStroke(container, user, "Thick");
    await user.click(within(container).getByRole("menuitem", { name: "All Borders" }));

    const redRects = getBorderCanvasFillRects(container).filter((operation) =>
      operation.fillStyle === "#ff0000"
    );

    expect(container.querySelector('[data-row="1"][data-col="1"]')).toBeNull();
    expect(redRects).toEqual(expect.arrayContaining([
      expect.objectContaining({ x: 98.5, y: 22.5, width: 103, height: 3 }),
      expect.objectContaining({ x: 198.5, y: 22.5, width: 3, height: 27 }),
      expect.objectContaining({ x: 98.5, y: 46.5, width: 103, height: 3 }),
      expect.objectContaining({ x: 98.5, y: 22.5, width: 3, height: 27 }),
    ]));
  });

  it("hides internal border overlay seams inside merged cells", () => {
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
      applyBorderPreset("all");
      mergeSelectedCells();
    });

    const sheet = useSpreadsheetStore.getState().getActiveSheet();
    expect(getCellBorderStyle(sheet.borderEdges, 0, 0, "bottom")).toMatchObject({
      color: "#111827",
      width: 1,
      lineStyle: "solid",
    });
    expect(getCellBorderStyle(sheet.borderEdges, 0, 0, "right")).toMatchObject({
      color: "#111827",
      width: 1,
      lineStyle: "solid",
    });

    const blackRects = getBorderCanvasFillRects(container).filter((operation) =>
      operation.fillStyle === "#111827"
    );
    expect(blackRects).not.toEqual(expect.arrayContaining([
      expect.objectContaining({ x: 0, y: 24, width: 101, height: 1 }),
      expect.objectContaining({ x: 100, y: 24, width: 101, height: 1 }),
      expect.objectContaining({ x: 100, y: 0, width: 1, height: 25 }),
      expect.objectContaining({ x: 100, y: 24, width: 1, height: 25 }),
    ]));
    expect(blackRects.length).toBeGreaterThan(0);
  });

  it("drops a collapsed column seam when the hidden column owns the border", async () => {
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setActiveCell({ row: 1, col: 2 });
      applyBorderPreset("right");
    });

    expect(findBorderCanvasFillRect(container, {
      fillStyle: "#111827",
      height: 25,
      width: 1,
      x: 300,
      y: 24,
    })).toBeTruthy();

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setSelection({ row: 0, col: 2 }, { row: 19, col: 2 });
      store.hideColumns();
    });

    await waitFor(() => {
      expect(getBorderCanvasFillRects(container).filter((operation) =>
        operation.fillStyle === "#111827"
      )).toHaveLength(0);
    });
  });

  it("keeps a collapsed column seam when the visible column owns the border", async () => {
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setActiveCell({ row: 1, col: 3 });
      applyBorderPreset("left");
      store.setSelection({ row: 0, col: 2 }, { row: 19, col: 2 });
      store.hideColumns();
    });

    await waitFor(() => {
      expect(findBorderCanvasFillRect(container, {
        fillStyle: "#111827",
        height: 25,
        width: 1,
        x: 200,
        y: 24,
      })).toBeTruthy();
    });
  });

  it("drops a collapsed row seam when the hidden row owns the border", async () => {
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setActiveCell({ row: 2, col: 1 });
      applyBorderPreset("bottom");
    });

    expect(findBorderCanvasFillRect(container, {
      fillStyle: "#111827",
      height: 1,
      width: 101,
      x: 100,
      y: 72,
    })).toBeTruthy();

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setSelection({ row: 2, col: 0 }, { row: 2, col: 9 });
      store.hideRows();
    });

    await waitFor(() => {
      expect(getBorderCanvasFillRects(container).filter((operation) =>
        operation.fillStyle === "#111827"
      )).toHaveLength(0);
    });
  });

  it("keeps a collapsed row seam when the visible row owns the border", async () => {
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setActiveCell({ row: 3, col: 1 });
      applyBorderPreset("top");
      store.setSelection({ row: 2, col: 0 }, { row: 2, col: 9 });
      store.hideRows();
    });

    await waitFor(() => {
      expect(findBorderCanvasFillRect(container, {
        fillStyle: "#111827",
        height: 1,
        width: 101,
        x: 100,
        y: 48,
      })).toBeTruthy();
    });
  });

  it("renders the active selection outline as a centered overlay", () => {
    const { container } = render(<Spreadsheet />);

    clickCell(container, 0, 0);

    expect(container.querySelector('[data-row="0"][data-col="0"]')).toBeNull();
    expect(within(container).queryByTestId("selection-hit-region")).toBeNull();
    expect(getSelectionCanvasFillRects(container)).toEqual(expect.arrayContaining([
      expect.objectContaining({ fillStyle: "#2563eb", x: -0, y: -1, width: 101, height: 2 }),
      expect.objectContaining({ fillStyle: "#2563eb", x: -1, y: -0, width: 2, height: 25 }),
    ]));
  });

  it("keeps spill children active while showing the spill footprint outline", () => {
    const { container } = render(<Spreadsheet />);
    const grid = getGrid(container);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(5, 3, "1");
      store.setCellInput(6, 3, "2");
      store.setCellInput(7, 3, "3");
      store.setCellInput(8, 3, "4");
      store.setCellInput(9, 3, "5");
      store.setCellInput(10, 3, "6");
      store.setCellInput(11, 3, "7");
      store.setCellInput(13, 3, "=FILTER(D6:D12,D6:D12>0)");
    });

    clickCell(container, 15, 3);

    expect((within(container).getByTestId("active-cell-label") as HTMLInputElement).value).toBe("D16");
    expect(getFormulaBarInput(container).value).toBe("3");
    expect(useSpreadsheetStore.getState().selection.activeCell).toEqual({ row: 15, col: 3 });
    expect(
      useSpreadsheetStore.getState().sheets[
        useSpreadsheetStore.getState().activeSheetId
      ]?.cells["13,3"]?.spill,
    ).toEqual({
      kind: "anchor",
      width: 1,
      height: 7,
    });

    expect(within(container).queryByTestId("selection-hit-region")).toBeNull();
    expect(getSelectionCanvasFillRects(container)).toEqual(expect.arrayContaining([
      expect.objectContaining({ fillStyle: "#10b981", width: 1, height: 169 }),
      expect.objectContaining({ fillStyle: "#10b981", width: 101, height: 1 }),
    ]));

    grid.focus();
    fireEvent.keyDown(grid, { key: "ArrowDown" });

    expect((within(container).getByTestId("active-cell-label") as HTMLInputElement).value).toBe("D17");
    expect(useSpreadsheetStore.getState().selection.activeCell).toEqual({ row: 16, col: 3 });
    expect(within(container).queryByTestId("selection-hit-region")).toBeNull();
    expect(findSelectionCanvasFillRect(container, {
      fillStyle: "#10b981",
      height: 1,
      width: 101,
      x: 300,
      y: 312,
    })).toBeTruthy();
  });

  it("omits redundant top and left baseline seams while keeping internal strokes aligned", async () => {
    const { container } = render(<Spreadsheet />);

    await waitFor(() => {
      const gridOps = getCurrentCanvasFillRectOperations(getGridCanvas(container)).filter(
        (operation) => operation.fillStyle === "#e5e7eb",
      );

      expect(gridOps.some((operation) =>
        Object.is(operation.x, -0) &&
        Object.is(operation.y, -0) &&
        operation.width === 101 &&
        operation.height === 1,
      )).toBe(false);
      expect(gridOps.some((operation) =>
        operation.x === 100 &&
        Object.is(operation.y, -0) &&
        operation.width === 1 &&
        operation.height === 25,
      )).toBe(true);
      expect(gridOps.some((operation) =>
        Object.is(operation.x, -0) &&
        operation.y === 24 &&
        operation.width === 101 &&
        operation.height === 1,
      )).toBe(true);
      expect(gridOps.some((operation) =>
        Object.is(operation.x, -0) &&
        Object.is(operation.y, -0) &&
        operation.width === 1 &&
        operation.height === 25,
      )).toBe(false);
    });
  });

  it("renders formula reference highlights on the same centered edge geometry", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const grid = getGrid(container);

    act(() => {
      useSpreadsheetStore.getState().setActiveCell({ row: 0, col: 2 });
    });

    grid.focus();
    await user.keyboard("=");
    clickCell(container, 0, 0);

    await waitFor(() => {
      expectFormulaReferenceCanvas(container);
    });

    expect(findFormulaReferenceCanvasFillRect(container, {
      height: 2,
      width: 6,
      x: -0,
      y: -1,
    })).toBeTruthy();
    expect(findFormulaReferenceCanvasFillRect(container, {
      height: 6,
      width: 2,
      x: -1,
      y: -0,
    })).toBeTruthy();
  });

  it("renders formula reference highlights for named refs inserted while editing", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const grid = getGrid(container);

    act(() => {
      const store = useSpreadsheetStore.getState();
      expect(defineNamedRange("Revenue")).toBe(true);
      store.setActiveCell({ row: 0, col: 2 });
    });

    grid.focus();
    await user.keyboard("=");
    clickCell(container, 0, 0);

    await waitFor(() => {
      expectFormulaReferenceCanvas(container);
      expect(useSpreadsheetStore.getState().editValue).toBe("=Revenue");
    });

    expect(findFormulaReferenceCanvasFillRect(container, {
      height: 2,
      width: 6,
      x: -0,
      y: -1,
    })).toBeTruthy();
    expect(findFormulaReferenceCanvasFillRect(container, {
      height: 6,
      width: 2,
      x: -1,
      y: -0,
    })).toBeTruthy();
  });

  it("renders formula reference highlights for same-row structured refs", async () => {
    const user = userEvent.setup();

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Product");
      store.setCellInput(0, 1, "Qty");
      store.setCellInput(0, 2, "Amount");
      store.setCellInput(1, 0, "Tea");
      store.setCellInput(1, 1, "3");
      expect(createTableFromReference("A1:C2", true).ok).toBe(true);
      store.setActiveCell({ row: 1, col: 2 });
    });

    const { container } = render(<Spreadsheet />);
    const grid = getGrid(container);

    grid.focus();
    await user.keyboard("=");
    clickCell(container, 1, 1);

    await waitFor(() => {
      expectFormulaReferenceCanvas(container);
      expect(useSpreadsheetStore.getState().editValue).toBe("=[@Qty]");
    });

    expect(findFormulaReferenceCanvasFillRect(container, {
      height: 2,
      width: 6,
      x: 100,
      y: 23,
    })).toBeTruthy();
    expect(findFormulaReferenceCanvasFillRect(container, {
      height: 6,
      width: 2,
      x: 99,
      y: 24,
    })).toBeTruthy();
  });

  it("virtualizes offscreen cells and mounts them after scrolling into view", async () => {
    resetSpreadsheetStore({ persistence: null, rows: 100, cols: 40 });

    act(() => {
      useSpreadsheetStore.getState().setCellInput(50, 20, "FarCell");
    });

    const { container } = render(<Spreadsheet />);
    const grid = getGrid(container);
    const canvas = getGridCanvas(container);

    expect(
      getCurrentCanvasTextOperations(canvas).some(
        (operation) => operation.text === "FarCell",
      ),
    ).toBe(false);

    fireEvent.wheel(grid, {
      deltaMode: 0,
      deltaX: 1900,
      deltaY: 1150,
    });

    await waitFor(() => {
      expect(
        getCurrentCanvasTextOperations(canvas).some(
          (operation) => operation.text === "FarCell",
        ),
      ).toBe(true);
    });
  });

  it("virtualizes offscreen headers on the canvas after scrolling into view", async () => {
    resetSpreadsheetStore({ persistence: null, rows: 100, cols: 40 });
    const { container } = render(<Spreadsheet />);
    const grid = getGrid(container);
    const columnCanvas = getColumnHeaderCanvas(container);
    const rowCanvas = getRowHeaderCanvas(container);

    expect(within(container).queryByTestId("column-header-cell-20")).toBeNull();
    expect(within(container).queryByTestId("row-header-cell-50")).toBeNull();
    expect(getCurrentCanvasTextOperations(columnCanvas).some((operation) => operation.text === "U")).toBe(false);
    expect(getCurrentCanvasTextOperations(rowCanvas).some((operation) => operation.text === "51")).toBe(false);

    fireEvent.wheel(grid, {
      deltaMode: 0,
      deltaX: 1900,
      deltaY: 1150,
    });

    await waitFor(() => {
      expect(within(container).queryByTestId("column-header-cell-0")).toBeNull();
      expect(within(container).queryByTestId("row-header-cell-0")).toBeNull();
      expect(getCurrentCanvasTextOperations(columnCanvas).some((operation) => operation.text === "U")).toBe(true);
      expect(getCurrentCanvasTextOperations(rowCanvas).some((operation) => operation.text === "51")).toBe(true);
    });
  });

  it("renders header chrome and labels on canvas", async () => {
    const { container } = render(<Spreadsheet />);
    const columnCanvas = getColumnHeaderCanvas(container);
    const rowCanvas = getRowHeaderCanvas(container);
    const cornerCanvas = getCornerHeaderCanvas(container);

    await waitFor(() => {
      expect(
        getCurrentCanvasTextOperations(columnCanvas).some((operation) => operation.text === "A"),
      ).toBe(true);
      expect(
        getCurrentCanvasTextOperations(rowCanvas).some((operation) => operation.text === "1"),
      ).toBe(true);
      expect(
        getCurrentCanvasFillRectOperations(cornerCanvas).some(
          (operation) => operation.fillStyle === "#e5e7eb" && operation.width === 1,
        ),
      ).toBe(true);
    });
  });

  it("highlights the selected row and column headers on canvas", () => {
    const { container } = render(<Spreadsheet />);

    act(() => {
      useSpreadsheetStore.getState().setSelection({ row: 1, col: 1 }, { row: 2, col: 3 });
    });

    const columnCanvas = getColumnHeaderCanvas(container);
    const rowCanvas = getRowHeaderCanvas(container);

    expect(
      getCurrentCanvasFillRectOperations(columnCanvas).some((operation) =>
        operation.fillStyle === "#dbeafe" &&
        operation.x === 100 &&
        operation.y === 0 &&
        operation.width === 100 &&
        operation.height === COL_HEADER_HEIGHT
      ),
    ).toBe(true);
    expect(
      getCurrentCanvasFillRectOperations(columnCanvas).some((operation) =>
        operation.fillStyle === "#dbeafe" &&
        operation.x === 300 &&
        operation.y === 0 &&
        operation.width === 100 &&
        operation.height === COL_HEADER_HEIGHT
      ),
    ).toBe(true);
    expect(findLastCanvasTextOperation(columnCanvas, "A")?.fillStyle).toBe("#4b5563");
    expect(findLastCanvasTextOperation(columnCanvas, "B")?.fillStyle).toBe("#1d4ed8");
    expect(findLastCanvasTextOperation(columnCanvas, "D")?.fillStyle).toBe("#1d4ed8");

    expect(
      getCurrentCanvasFillRectOperations(rowCanvas).some((operation) =>
        operation.fillStyle === "#dbeafe" &&
        operation.x === 0 &&
        operation.y === 24 &&
        operation.width === ROW_HEADER_WIDTH &&
        operation.height === DEFAULT_ROW_HEIGHT
      ),
    ).toBe(true);
    expect(
      getCurrentCanvasFillRectOperations(rowCanvas).some((operation) =>
        operation.fillStyle === "#dbeafe" &&
        operation.x === 0 &&
        operation.y === 48 &&
        operation.width === ROW_HEADER_WIDTH &&
        operation.height === DEFAULT_ROW_HEIGHT
      ),
    ).toBe(true);
    expect(findLastCanvasTextOperation(rowCanvas, "1")?.fillStyle).toBe("#4b5563");
    expect(findLastCanvasTextOperation(rowCanvas, "2")?.fillStyle).toBe("#1d4ed8");
    expect(findLastCanvasTextOperation(rowCanvas, "3")?.fillStyle).toBe("#1d4ed8");
  });

  it("copies and pastes through the toolbar clipboard commands", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      useSpreadsheetStore.getState().setCellInput(0, 0, "Hello");
    });

    clickCell(container, 0, 0);
    await user.click(within(container).getByTitle("Copy"));

    clickCell(container, 2, 2);
    await user.click(within(container).getByTitle("Paste"));

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().getActiveSheet().cells["2,2"]?.input).toBe("Hello");
    });
  });

  it("runs paste special values from the toolbar menu", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "10");
      store.setCellInput(0, 1, "=A1*2");
    });

    clickCell(container, 0, 1);
    await user.click(within(container).getByTitle("Copy"));

    act(() => {
      useSpreadsheetStore.getState().setCellInput(0, 0, "30");
    });

    clickCell(container, 2, 2);
    await user.click(within(container).getByTitle("Paste special"));
    await user.click(within(container).getByRole("menuitem", { name: "Values" }));

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().getActiveSheet().cells["2,2"]?.input).toBe("20");
    });
  });

  it("runs paste special values from formulas using localized frozen numbers", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({ persistence: null, rows: 20, cols: 10, locale: "fr-FR", decimalSeparator: "," });
    mockGridLayout();

    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "120000");
      store.setCellInput(1, 0, "=A1/1,3");
      store.setSelection({ row: 1, col: 0 }, { row: 1, col: 0 });
      formatSelectedCells({ displayFormat: "#,##0.00" });
    });

    clickCell(container, 1, 0);
    await user.click(within(container).getByTitle("Copy"));

    clickCell(container, 3, 0);
    await user.click(within(container).getByTitle("Paste special"));
    await user.click(within(container).getByRole("menuitem", { name: "Values" }));

    await waitFor(() => {
      const pasted = useSpreadsheetStore.getState().getActiveSheet().cells["3,0"];
      expect(pasted?.input).toBe("92307,69");
      expect(unwrapCellValue(pasted?.value ?? null)).toBe(92307.69);
    });
  });

  it("dismisses toolbar dropdowns when clicking outside", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    await user.click(within(container).getByRole("button", { name: "Number format: Automatic" }));
    expect(within(container).getByRole("menu", { name: "Number format options" })).toBeTruthy();

    clickCell(container, 0, 0);

    expect(within(container).queryByRole("menu", { name: "Number format options" })).toBeNull();
  });

  it("creates and clears filters from the toolbar toggle using the current region", async () => {
    const user = userEvent.setup();
    mockGridLayout();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Status");
      store.setCellInput(0, 1, "Amount");
      store.setCellInput(1, 0, "Open");
      store.setCellInput(1, 1, "10");
      store.setCellInput(2, 0, "Closed");
      store.setCellInput(2, 1, "20");
      store.setCellInput(3, 0, "Pending");
      store.setCellInput(3, 1, "30");
      store.setSelection({ row: 2, col: 1 }, { row: 2, col: 1 });
    });

    const createButton = within(container).getByTestId("toolbar-filter-toggle");
    expect(createButton.getAttribute("aria-label")).toBe("Create filter");
    await user.click(createButton);

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.filters?.range).toEqual({
        start: { row: 0, col: 0 },
        end: { row: 3, col: 1 },
      });
      expect(within(container).getByTestId("filter-header-button-0")).toBeTruthy();
      expect(within(container).getByTestId("filter-header-button-1")).toBeTruthy();
    });

    const clearButton = within(container).getByTestId("toolbar-filter-toggle");
    expect(clearButton.getAttribute("aria-label")).toBe("Clear filter");
    expect(clearButton.className).toContain("bg-blue-100");
    await user.click(clearButton);

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.filters).toBeUndefined();
      expect(sheet.filteredRows).toEqual({});
    });
  });

  it("applies horizontal alignment from the toolbar", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const canvas = getGridCanvas(container);

    act(() => {
      useSpreadsheetStore.getState().setCellInput(0, 0, "Hello");
    });

    clickCell(container, 0, 0);
    await user.click(within(container).getByTitle("Align Center"));
    await waitFor(() => {
      expect(findLastCanvasTextOperation(canvas, "Hello")?.textAlign).toBe("center");
    });

    await user.click(within(container).getByTitle("Align Right"));
    await waitFor(() => {
      expect(findLastCanvasTextOperation(canvas, "Hello")?.textAlign).toBe("right");
    });
  });

  it("applies font family presets from the toolbar", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const canvas = getGridCanvas(container);

    act(() => {
      useSpreadsheetStore.getState().setCellInput(0, 0, "Hello");
    });

    clickCell(container, 0, 0);
    await user.click(within(container).getByRole("button", { name: "Font family: Default" }));
    await user.click(within(container).getByRole("menuitemradio", { name: "Font family option: Georgia" }));
    await waitFor(() => {
      expect(findLastCanvasTextOperation(canvas, "Hello")?.font).toContain("Georgia, serif");
      expect(useSpreadsheetStore.getState().getActiveSheet().cells["0,0"]?.format?.fontFamily).toBe("Georgia, serif");
      expect(within(container).getByRole("button", { name: "Font family: Georgia" })).toBeTruthy();
    });

    await user.click(within(container).getByRole("button", { name: "Font family: Georgia" }));
    await user.click(within(container).getByRole("menuitemradio", { name: "Font family option: Default" }));
    await waitFor(() => {
      expect(useSpreadsheetStore.getState().getActiveSheet().cells["0,0"]?.format?.fontFamily).toBeUndefined();
      expect(findLastCanvasTextOperation(canvas, "Hello")?.font).toContain(CELL_FONT_FAMILY);
      expect(within(container).getByRole("button", { name: "Font family: Default" })).toBeTruthy();
    });
  });

  it("redraws canvas text when document fonts finish loading", async () => {
    const fontFaceSet = createMockFontFaceSetController();
    const originalFonts = Object.getOwnPropertyDescriptor(document, "fonts");
    Object.defineProperty(document, "fonts", {
      configurable: true,
      value: fontFaceSet.fontFaceSet,
    });

    try {
      const { container } = render(<Spreadsheet />);
      const canvas = getGridCanvas(container);

      act(() => {
        const store = useSpreadsheetStore.getState();
        store.setCellInput(0, 0, "Hello");
        formatSelectedCells({ fontFamily: "Montserrat, sans-serif" });
      });

      await waitFor(() => {
        expect(findLastCanvasTextOperation(canvas, "Hello")?.font).toContain("Montserrat, sans-serif");
      });

      const clearRectCountBefore = (canvasOperations.get(canvas) ?? []).filter(
        (operation) => operation.type === "clearRect",
      ).length;

      await act(async () => {
        fontFaceSet.dispatch("loadingdone");
        await fontFaceSet.resolveReady();
      });

      await waitFor(() => {
        const clearRectCountAfter = (canvasOperations.get(canvas) ?? []).filter(
          (operation) => operation.type === "clearRect",
        ).length;
        expect(clearRectCountAfter).toBeGreaterThan(clearRectCountBefore);
      });
    } finally {
      if (originalFonts) {
        Object.defineProperty(document, "fonts", originalFonts);
      } else {
        Reflect.deleteProperty(document, "fonts");
      }
    }
  });

  it("applies font size controls from the toolbar", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const canvas = getGridCanvas(container);

    act(() => {
      useSpreadsheetStore.getState().setCellInput(0, 0, "Hello");
    });

    clickCell(container, 0, 0);
    const fontSizeInput = within(container).getByLabelText("Font size");
    await user.clear(fontSizeInput);
    await user.type(fontSizeInput, "18{enter}");
    await waitFor(() => {
      expect(findLastCanvasTextOperation(canvas, "Hello")?.font).toContain("18px");
      expect(useSpreadsheetStore.getState().getActiveSheet().cells["0,0"]?.format?.fontSize).toBe(18);
    });

    await user.click(within(container).getByTitle("Decrease font size"));
    await waitFor(() => {
      expect(findLastCanvasTextOperation(canvas, "Hello")?.font).toContain("17px");
      expect(useSpreadsheetStore.getState().getActiveSheet().cells["0,0"]?.format?.fontSize).toBe(17);
    });

    await user.clear(fontSizeInput);
    await user.type(fontSizeInput, "13{enter}");
    await waitFor(() => {
      expect(findLastCanvasTextOperation(canvas, "Hello")?.font).toContain("13px");
      expect(useSpreadsheetStore.getState().getActiveSheet().cells["0,0"]?.format?.fontSize).toBeUndefined();
    });
  });

  it("applies display format presets from the toolbar menu", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const canvas = getGridCanvas(container);

    act(() => {
      useSpreadsheetStore.getState().setCellInput(0, 0, "1000.12");
    });

    clickCell(container, 0, 0);
    await user.click(within(container).getByRole("button", { name: "Number format: Automatic" }));

    const automaticOption = within(container).getByRole("menuitemradio", { name: /Automatic/ });
    expect(automaticOption.getAttribute("aria-checked")).toBe("true");

    await user.click(within(container).getByRole("menuitemradio", { name: /Scientific/ }));
    await waitFor(() => {
      expect(findLastCanvasTextOperation(canvas, "1.00E+03")).toBeDefined();
      expect(useSpreadsheetStore.getState().getActiveSheet().cells["0,0"]?.format?.displayFormat).toBe("0.00E+00");
      expect(within(container).getByRole("button", { name: "Number format: Scientific" })).toBeTruthy();
    });
  });

  it("renders display format menu previews with workbook formatting settings", async () => {
    resetSpreadsheetStore({
      persistence: null,
      rows: 20,
      cols: 10,
      locale: "en-US",
      dateOrderPreference: "dmy",
      decimalSeparator: ",",
      thousandsSeparator: ".",
      currencySymbol: "€",
    });
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    await user.click(within(container).getByRole("button", { name: "Number format: Automatic" }));

    const menuItems = within(container).getAllByRole("menuitemradio");
    const getMenuItemText = (label: string) => {
      const item = menuItems.find((button) => button.textContent?.replace("✓", "").trim().startsWith(label));
      expect(item).toBeDefined();
      return item?.textContent ?? "";
    };

    expect(getMenuItemText("Number")).toContain("1.000,12");
    expect(getMenuItemText("Percent")).toContain("10,12%");
    expect(getMenuItemText("Currency")).toContain("€1.000,12");
    expect(getMenuItemText("Date")).toContain("26/9/2008");
  });

  it("uses locale defaults for empty currency and whitespace grouping settings", async () => {
    resetSpreadsheetStore({
      persistence: null,
      rows: 20,
      cols: 10,
      locale: "fr-FR",
      displayLanguage: "en",
      currencySymbol: "",
      decimalSeparator: "",
      thousandsSeparator: "",
    });
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    await user.click(within(container).getByRole("button", { name: "Settings" }));
    const dialog = within(container).getByRole("dialog", { name: "Global settings" });
    const currencyInput = within(dialog).getByLabelText("Default currency") as HTMLInputElement;
    const thousandsInput = within(dialog).getByLabelText("Thousands separator") as HTMLInputElement;

    expect(currencyInput.value).toBe("");
    expect(currencyInput.placeholder).toBe("€");
    expect(thousandsInput.value).toBe("");
    expect(thousandsInput.placeholder).toBe("Auto (currently space)");

    await user.click(within(dialog).getByRole("button", { name: "Close" }));
    await user.click(within(container).getByRole("button", { name: "Number format: Automatic" }));

    const menuItems = within(container).getAllByRole("menuitemradio");
    const getMenuItemText = (label: string) => {
      const item = menuItems.find((button) => button.textContent?.replace("✓", "").trim().startsWith(label));
      expect(item).toBeDefined();
      return item?.textContent ?? "";
    };

    expect(getMenuItemText("Number")).toContain("1\u00a0000,12");
    expect(getMenuItemText("Currency")).toContain("€1\u00a0000,12");
  });

  it("applies quick percent format buttons from the toolbar", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const canvas = getGridCanvas(container);

    act(() => {
      useSpreadsheetStore.getState().setCellInput(0, 0, "0.1012");
    });

    clickCell(container, 0, 0);
    await user.click(within(container).getByTitle("Percent format"));
    await waitFor(() => {
      expect(findLastCanvasTextOperation(canvas, "10.12%")).toBeDefined();
      expect(useSpreadsheetStore.getState().getActiveSheet().cells["0,0"]?.format?.displayFormat).toBe("0.00%");
    });

    await user.click(within(container).getByTitle("Increase decimal places"));
    await waitFor(() => {
      expect(findLastCanvasTextOperation(canvas, "10.120%")).toBeDefined();
      expect(useSpreadsheetStore.getState().getActiveSheet().cells["0,0"]?.format?.displayFormat).toBe("0.000%");
    });
  });

  it("applies date-time display formats from the toolbar menu", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const canvas = getGridCanvas(container);

    act(() => {
      useSpreadsheetStore.getState().setCellInput(0, 0, "39717.665972222225");
    });

    clickCell(container, 0, 0);
    await user.click(within(container).getByRole("button", { name: "Number format: Automatic" }));
    await user.click(within(container).getByRole("menuitemradio", { name: /Date time/ }));

    await waitFor(() => {
      expect(findLastCanvasTextOperation(canvas, "9/26/2008 3:59:00 PM")).toBeDefined();
      expect(useSpreadsheetStore.getState().getActiveSheet().cells["0,0"]?.format?.displayFormat).toBe("m/d/yyyy h:mm:ss AM/PM");
    });
  });

  it("applies a custom display format from the toolbar modal", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const canvas = getGridCanvas(container);

    act(() => {
      useSpreadsheetStore.getState().setCellInput(0, 0, "1000.12");
    });

    clickCell(container, 0, 0);
    await user.click(within(container).getByRole("button", { name: "Number format: Automatic" }));
    await user.click(within(container).getByRole("menuitem", { name: /Custom format/ }));

    const dialog = within(container).getByRole("dialog", { name: "Custom number format" });
    expect(within(dialog).getByTestId("custom-format-preview").textContent).toBe("1000.12");
    const input = within(dialog).getByLabelText("Format pattern");
    await user.clear(input);
    await user.type(input, "#,##0.0000");
    await waitFor(() => {
      expect(within(dialog).getByTestId("custom-format-preview").textContent).toBe("1,000.1200");
    });
    await user.click(within(dialog).getByRole("button", { name: "Apply" }));

    await waitFor(() => {
      expect(findLastCanvasTextOperation(canvas, "1,000.1200")).toBeDefined();
      expect(useSpreadsheetStore.getState().getActiveSheet().cells["0,0"]?.format?.displayFormat).toBe("#,##0.0000");
      expect(within(container).getByRole("button", { name: "Number format: Custom" })).toBeTruthy();
    });

    expect(within(container).queryByRole("dialog", { name: "Custom number format" })).toBeNull();
  });

  it("updates global settings from the toolbar modal", async () => {
    resetSpreadsheetStore({ persistence: null, rows: 20, cols: 10, locale: "en-US" });
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const canvas = getGridCanvas(container);
    const formulaBarInput = getFormulaBarInput(container);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "2/1/2024");
      store.setCellInput(0, 1, "1.234,5");
      store.setCellInput(0, 2, "=SUM(1,2)");
    });

    clickCell(container, 0, 0);
    await user.click(within(container).getByRole("button", { name: "Settings" }));

    const dialog = within(container).getByRole("dialog", { name: "Global settings" });
    await user.selectOptions(within(dialog).getByLabelText("Locale"), "fr-FR");
    await user.clear(within(dialog).getByLabelText("Default currency"));
    await user.type(within(dialog).getByLabelText("Default currency"), "€");
    await user.clear(within(dialog).getByLabelText("Decimal separator"));
    await user.type(within(dialog).getByLabelText("Decimal separator"), ",");
    await user.clear(within(dialog).getByLabelText("Thousands separator"));
    await user.type(within(dialog).getByLabelText("Thousands separator"), ".");
    await user.click(within(dialog).getByRole("button", { name: "Apply" }));

    await waitFor(() => {
      const store = useSpreadsheetStore.getState();
      expect(store.locale).toBe("fr-FR");
      expect(store.functionLanguage).toBe("");
      expect(store.currencySymbol).toBe("€");
      expect(store.dateOrderPreference).toBe("browser");
      expect(store.decimalSeparator).toBe(",");
      expect(store.thousandsSeparator).toBe(".");
      expect(
        unwrapCellValue(
          store.getActiveSheet().cells["0,0"]?.value ?? null,
        ),
      ).toBe(buildDateSerial(2024, 2, 1));
      expect(
        unwrapCellValue(
          store.getActiveSheet().cells["0,1"]?.value ?? null,
        ),
      ).toBe("1.234,5");
      expect(findLastCanvasTextOperation(canvas, "01/02/2024")).toBeDefined();
      expect(findLastCanvasTextOperation(canvas, "1.234,5")).toBeDefined();
    });

    clickCell(container, 0, 2);
    await waitFor(() => {
      expect(formulaBarInput.value).toBe("=SOMME(1;2)");
    });

    expect(within(container).queryByRole("dialog", { name: "Global settings" })).toBeNull();
  });

  it("allows function language to stay English while spreadsheet locale switches to French", async () => {
    resetSpreadsheetStore({ persistence: null, rows: 20, cols: 10, locale: "en-US" });
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const canvas = getGridCanvas(container);
    const formulaBarInput = getFormulaBarInput(container);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "2/1/2024");
      store.setCellInput(0, 1, "TRUE");
      store.setCellInput(0, 2, "=SUM(1,2)");
    });

    clickCell(container, 0, 0);
    await user.click(within(container).getByRole("button", { name: "Settings" }));

    const dialog = within(container).getByRole("dialog", { name: "Global settings" });
    await user.selectOptions(within(dialog).getByLabelText("Locale"), "fr-FR");
    await user.selectOptions(within(dialog).getByLabelText("Function language"), "en");
    await user.clear(within(dialog).getByLabelText("Decimal separator"));
    await user.type(within(dialog).getByLabelText("Decimal separator"), ",");
    await user.clear(within(dialog).getByLabelText("Thousands separator"));
    await user.type(within(dialog).getByLabelText("Thousands separator"), ".");
    await user.click(within(dialog).getByRole("button", { name: "Apply" }));

    await waitFor(() => {
      const store = useSpreadsheetStore.getState();
      expect(store.locale).toBe("fr-FR");
      expect(store.functionLanguage).toBe("en");
      expect(findLastCanvasTextOperation(canvas, "01/02/2024")).toBeDefined();
    });

    clickCell(container, 0, 1);
    await waitFor(() => {
      expect(formulaBarInput.value).toBe("TRUE");
    });

    clickCell(container, 0, 2);
    await waitFor(() => {
      expect(formulaBarInput.value).toBe("=SUM(1;2)");
    });
  });

  it("updates display language from settings and localizes toolbar chrome", async () => {
    resetSpreadsheetStore({
      persistence: null,
      rows: 20,
      cols: 10,
      locale: "en-US",
      displayLanguage: "en",
    });
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    expect(within(container).getByRole("button", { name: "Settings" })).toBeTruthy();
    expect(within(container).getByRole("button", { name: "Copy" })).toBeTruthy();

    await user.click(within(container).getByRole("button", { name: "Settings" }));

    let dialog = within(container).getByRole("dialog", { name: "Global settings" });
    await user.selectOptions(within(dialog).getByLabelText("Display language"), "fr");
    await waitFor(() => {
      expect(within(container).getByRole("dialog", { name: "Paramètres globaux" })).toBeTruthy();
    });

    dialog = within(container).getByRole("dialog", { name: "Paramètres globaux" });
    await user.click(within(dialog).getByRole("button", { name: "Appliquer" }));

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().displayLanguage).toBe("fr");
      expect(within(container).getByRole("button", { name: "Paramètres" })).toBeTruthy();
      expect(within(container).getByRole("button", { name: "Copier" })).toBeTruthy();
      expect(within(container).getByRole("button", { name: "Police : Par défaut" })).toBeTruthy();
      expect(within(container).getByRole("button", { name: "Format numérique : Automatique" })).toBeTruthy();
      expect(within(container).getByRole("button", { name: "Bordures" })).toBeTruthy();
    });

    await user.click(within(container).getByRole("button", { name: "Police : Par défaut" }));
    expect(within(container).getByRole("menuitemradio", { name: "Option de police : Par défaut" })).toBeTruthy();
    fireEvent.keyDown(document, { key: "Escape" });

    act(() => {
      useSpreadsheetStore.getState().setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
    });

    expect(within(container).getByRole("button", { name: "Fusionner les cellules sélectionnées" })).toBeTruthy();
    await user.click(within(container).getByRole("button", { name: "Options de fusion" }));
    expect(within(container).getByRole("menuitem", { name: "Fusionner horizontalement" })).toBeTruthy();
    expect(within(container).getByRole("menuitem", { name: "Fusionner verticalement" })).toBeTruthy();
    fireEvent.keyDown(document, { key: "Escape" });

    await user.click(within(container).getByRole("button", { name: "Paramètres" }));
    dialog = within(container).getByRole("dialog", { name: "Paramètres globaux" });
    expect(within(dialog).getByLabelText("Langue d'affichage")).toBeTruthy();
    expect(within(dialog).getByLabelText("Langue des fonctions")).toBeTruthy();
  });

  it("uses the configured default currency for toolbar presets", async () => {
    resetSpreadsheetStore({ persistence: null, rows: 20, cols: 10, locale: "en-US" });
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const canvas = getGridCanvas(container);

    act(() => {
      const store = useSpreadsheetStore.getState();
      setSettings({ currencySymbol: "€" });
      store.setCellInput(0, 0, "1000.12");
    });

    clickCell(container, 0, 0);
    await user.click(within(container).getByTitle("Currency format"));

    await waitFor(() => {
      expect(findLastCanvasTextOperation(canvas, "€1,000.12")).toBeDefined();
      expect(useSpreadsheetStore.getState().getActiveSheet().cells["0,0"]?.format?.displayFormat).toBe("\"€\"#,##0.00");
      expect(within(container).getByRole("button", { name: "Number format: Currency" })).toBeTruthy();
    });
  });

  it("shows the leading digits when a right-aligned numeric overflow is blocked on the left", async () => {
    const { container } = render(<Spreadsheet />);
    const canvas = getGridCanvas(container);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 1, "95.3846153846154");
      store.setActiveCell({ row: 0, col: 0 });
    });

    await waitFor(() => {
      const op = findLastCanvasTextOperation(canvas, "95.3846153846154");
      expect(op).toBeDefined();
      expect(op?.textAlign).toBe("left");
      expect(op?.x).toBe(DEFAULT_COL_WIDTH + CELL_PADDING_X);
    });
  });

  it("applies vertical alignment from the toolbar", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const canvas = getGridCanvas(container);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Hello");
      store.setRowHeight(0, 60);
    });

    clickCell(container, 0, 0);
    await user.click(within(container).getByTitle("Align Top"));
    await waitFor(() => {
      expect(findLastCanvasTextOperation(canvas, "Hello")?.y).toBe(15);
    });

    await user.click(within(container).getByTitle("Align Bottom"));
    await waitFor(() => {
      expect(findLastCanvasTextOperation(canvas, "Hello")?.y).toBe(51);
    });
  });

  it("applies underline and strikethrough from the toolbar", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const canvas = getGridCanvas(container);

    act(() => {
      useSpreadsheetStore.getState().setCellInput(0, 0, "Hello");
    });

    clickCell(container, 0, 0);
    await user.click(within(container).getByTitle("Underline (Ctrl+U)"));
    await waitFor(() => {
      const decorations = getCanvasDecorationOperations(canvas, "Hello");
      expect(decorations).toHaveLength(1);
      expect(useSpreadsheetStore.getState().getActiveSheet().cells["0,0"]?.format?.underline).toBe(true);
    });

    await user.click(within(container).getByTitle("Strikethrough"));
    await waitFor(() => {
      const decorations = getCanvasDecorationOperations(canvas, "Hello");
      expect(decorations).toHaveLength(2);
      expect(useSpreadsheetStore.getState().getActiveSheet().cells["0,0"]?.format?.strikethrough).toBe(true);
    });
  });

  it("keeps color and border controls next to font styling", () => {
    const { container } = render(<Spreadsheet />);
    const buttons = within(container).getAllByRole("button");
    const labels = buttons.map((button) => button.getAttribute("aria-label") ?? "");

    expect(labels.indexOf("Text color")).toBe(labels.indexOf("Strikethrough") + 1);
    expect(labels.indexOf("Background color")).toBe(labels.indexOf("Text color") + 1);
    expect(labels.indexOf("Conditional formatting")).toBe(labels.indexOf("Background color") + 1);
    expect(labels.indexOf("Borders")).toBe(labels.indexOf("Conditional formatting") + 1);
    expect(labels.indexOf("Align Left")).toBe(labels.indexOf("Borders") + 1);
  });

  it("creates a greater-than conditional format from the toolbar", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const canvas = getGridCanvas(container);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "4");
      store.setCellInput(1, 0, "8");
      store.setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    expect(within(panel).queryByRole("textbox", { name: "Apply to range" })).toBeNull();
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    const applyRange = within(panel).getByRole("textbox", { name: "Apply to range" }) as HTMLInputElement;
    expect(applyRange.value).toBe("A1:A2");
    const threshold = within(panel).getByRole("textbox", { name: "Threshold" }) as HTMLInputElement;
    await user.clear(threshold);
    await user.type(threshold, "5");
    await setConditionalFormatColor(
      user,
      panel,
      "Fill color",
      "conditional-format-fill-color-more-input",
      "#d7f4df",
    );
    await setConditionalFormatColor(
      user,
      panel,
      "Text color",
      "conditional-format-text-color-more-input",
      "#0b8043",
    );
    await user.click(within(panel).getByRole("button", { name: "Bold" }));
    await user.click(within(panel).getByRole("button", { name: "Underline" }));
    await user.click(within(panel).getByRole("checkbox", { name: "Stop if true" }));
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.conditionalFormats).toHaveLength(1);
      expect(sheet.conditionalFormats?.[0]?.stopIfTrue).toBe(true);
      expect(sheet.conditionalFormats?.[0]?.format).toMatchObject({
        bgColor: "#d7f4df",
        textColor: "#0b8043",
        bold: true,
        underline: true,
      });
      expect(within(panel).getByText("Greater than 5")).toBeTruthy();
      expect(sheet.cells["1,0"]?.format).toBeUndefined();
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBeUndefined();
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)).toMatchObject({
        bgColor: "#d7f4df",
        textColor: "#0b8043",
        bold: true,
        underline: true,
      });
      expect(findLastCanvasFillRectIndex(canvas, "#d7f4df")).toBeGreaterThanOrEqual(0);
      expect(findLastCanvasTextOperation(canvas, "8")?.fillStyle).toBe("#0b8043");
      expect(within(panel).queryByRole("textbox", { name: "Apply to range" })).toBeNull();
    });
  });

  it("uses the active argument separator for conditional format multi-ranges", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setSettings({ locale: "fr-FR", decimalSeparator: "," });
      useSpreadsheetStore.setState({
        selection: {
          activeCell: { row: 0, col: 2 },
          ranges: [
            { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
            { start: { row: 0, col: 2 }, end: { row: 0, col: 2 } },
          ],
        },
      });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));

    const applyRange = within(panel).getByRole("textbox", { name: "Apply to range" }) as HTMLInputElement;
    expect(applyRange.value).toBe("A1; C1");

    const threshold = within(panel).getByRole("textbox", { name: "Threshold" }) as HTMLInputElement;
    await user.clear(threshold);
    await user.type(threshold, "5");
    await user.click(within(panel).getByRole("button", { name: "Bold" }));
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().getActiveSheet().conditionalFormats?.[0]?.ranges).toEqual([
        { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
        { start: { row: 0, col: 2 }, end: { row: 0, col: 2 } },
      ]);
      expect(within(panel).getByText("Range A1; C1")).toBeTruthy();
    });
  });

  it("creates a bold-only conditional format from the side panel", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "4");
      store.setCellInput(1, 0, "8");
      store.setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    const threshold = within(panel).getByRole("textbox", { name: "Threshold" }) as HTMLInputElement;
    await user.clear(threshold);
    await user.type(threshold, "5");

    await resetConditionalFormatColor(user, panel, "Fill color");
    await resetConditionalFormatColor(user, panel, "Text color");
    const addRule = within(panel).getByRole("button", { name: "Add rule" }) as HTMLButtonElement;
    expect(addRule.disabled).toBe(true);
    expect(within(panel).getByText("Choose at least one style.")).toBeTruthy();

    await user.click(within(panel).getByRole("button", { name: "Bold" }));
    expect(addRule.disabled).toBe(false);
    await user.click(addRule);

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.format).toEqual({ bold: true });
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bold).toBeUndefined();
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)).toMatchObject({
        bold: true,
      });
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)?.bgColor).toBeUndefined();
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)?.textColor).toBeUndefined();
    });
  });

  it("creates conditional format number format and alignment output from the side panel", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "4");
      store.setCellInput(1, 0, "8");
      store.setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    const threshold = within(panel).getByRole("textbox", { name: "Threshold" }) as HTMLInputElement;
    await user.clear(threshold);
    await user.type(threshold, "5");

    await resetConditionalFormatColor(user, panel, "Fill color");
    await resetConditionalFormatColor(user, panel, "Text color");
    expect((within(panel).getByRole("button", { name: "Add rule" }) as HTMLButtonElement).disabled).toBe(true);

    await chooseConditionalFormatDisplayFormat(user, panel, "Percent");
    await user.click(within(panel).getByRole("button", { name: "Align Right" }));
    await user.click(within(panel).getByRole("button", { name: "Align Bottom" }));
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.format).toEqual({
        displayFormat: DISPLAY_FORMAT_PERCENT_VALUE,
        align: "right",
        verticalAlign: "bottom",
      });
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.displayFormat).toBeUndefined();
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)).toMatchObject({
        displayFormat: DISPLAY_FORMAT_PERCENT_VALUE,
        align: "right",
        verticalAlign: "bottom",
      });
    });
  });

  it("creates conditional format font and wrapping output from the side panel", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "4");
      store.setCellInput(1, 0, "8");
      store.setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    const threshold = within(panel).getByRole("textbox", { name: "Threshold" }) as HTMLInputElement;
    await user.clear(threshold);
    await user.type(threshold, "5");

    await resetConditionalFormatColor(user, panel, "Fill color");
    await resetConditionalFormatColor(user, panel, "Text color");
    expect((within(panel).getByRole("button", { name: "Add rule" }) as HTMLButtonElement).disabled).toBe(true);

    await chooseConditionalFormatFontFamily(user, panel, "Georgia");
    const fontSize = within(panel).getByLabelText("Font size") as HTMLInputElement;
    await user.clear(fontSize);
    await user.type(fontSize, "18{enter}");
    await chooseConditionalFormatTextWrapping(user, panel, "Wrap");
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.format).toEqual({
        fontFamily: "Georgia, serif",
        fontSize: 18,
        wrapStyle: "wrap",
      });
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.fontFamily).toBeUndefined();
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)).toMatchObject({
        fontFamily: "Georgia, serif",
        fontSize: 18,
        wrapStyle: "wrap",
      });
    });
  });

  it("creates a comparison conditional format with a formula operand", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "3");
      store.setCellInput(1, 0, "7");
      store.setCellInput(0, 1, "4");
      store.setCellInput(1, 1, "6");
      store.setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    const threshold = within(panel).getByRole("textbox", { name: "Threshold" }) as HTMLInputElement;
    fireEvent.change(threshold, {
      target: { value: "=$B1" },
    });
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "cellValue",
        operator: "greaterThan",
        value: { kind: "formula", formula: "=$B1" },
      });
      expect(within(panel).getByText("Greater than =$B1")).toBeTruthy();
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBeUndefined();
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)?.bgColor).toBe("#fce8e6");
    });
  });

  it("validates formula operands before adding a conditional format rule", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "7");
      store.setCellInput(0, 1, "5");
      store.setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));

    const threshold = within(panel).getByRole("textbox", { name: "Threshold" }) as HTMLInputElement;
    const addButton = within(panel).getByRole("button", { name: "Add rule" }) as HTMLButtonElement;

    fireEvent.change(threshold, {
      target: { value: "=B1+" },
    });
    expect(addButton.disabled).toBe(true);
    expect(threshold.getAttribute("aria-invalid")).toBe("true");
    expect(within(panel).getByText("Enter a number or valid formula")).toBeTruthy();

    fireEvent.change(threshold, {
      target: { value: "=B1" },
    });
    await waitFor(() => {
      expect(addButton.disabled).toBe(false);
      expect(within(panel).queryByText("Enter a number or valid formula")).toBeNull();
    });
    await user.click(addButton);

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "cellValue",
        operator: "greaterThan",
        value: { kind: "formula", formula: "=B1" },
      });
      expect(within(panel).getByText("Greater than =B1")).toBeTruthy();
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBe("#fce8e6");
    });
  });

  it("creates and edits a between conditional format from the side panel", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "7");
      store.setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Between");
    const threshold = within(panel).getByRole("textbox", { name: "Threshold" }) as HTMLInputElement;
    const threshold2 = within(panel).getByRole("textbox", { name: "Second threshold" }) as HTMLInputElement;
    await user.clear(threshold);
    await user.type(threshold, "5");
    await user.clear(threshold2);
    await user.type(threshold2, "10");
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "cellValue",
        operator: "between",
        value: 5,
        value2: 10,
      });
      expect(within(panel).getByText("Between 5 and 10")).toBeTruthy();
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBe("#fce8e6");
    });

    await user.click(within(panel).getByRole("button", { name: "Edit rule Between 5 and 10" }));
    await chooseConditionalFormatRule(user, panel, "Less than or equal to");
    expect(within(panel).queryByRole("textbox", { name: "Second threshold" })).toBeNull();
    const editThreshold = within(panel).getByRole("textbox", { name: "Threshold" }) as HTMLInputElement;
    await user.clear(editThreshold);
    await user.type(editThreshold, "6");
    await user.click(within(panel).getByRole("button", { name: "Save rule" }));

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "cellValue",
        operator: "lessThanOrEqual",
        value: 6,
      });
      expect(within(panel).getByText("Less than or equal to 6")).toBeTruthy();
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBeUndefined();
    });
  });

  it("shows conditional format rule families inline and scopes visible variants to the selected family", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      useSpreadsheetStore.getState().setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));

    const chooser = within(panel).getByTestId("conditional-format-rule-chooser");
    const familyButton = within(chooser).getByTestId("conditional-format-rule-family-select");
    const optionButton = within(chooser).getByTestId("conditional-format-rule-option-select");

    await user.click(familyButton);
    const familyMenu = await within(document.body).findByTestId("conditional-format-rule-family-menu");
    expect(
      within(familyMenu).getAllByRole("menuitemradio").map((option) => option.textContent),
    ).toEqual([
      "Cell state",
      "Visual",
      "Top / bottom & average",
      "Numbers",
      "Text",
      "Dates",
      "Formula",
    ]);
    await user.click(within(familyMenu).getByRole("menuitemradio", { name: "Numbers" }));

    await user.click(optionButton);
    let optionMenu = await within(document.body).findByTestId("conditional-format-rule-option-menu");
    expect(within(optionMenu).getAllByRole("menuitemradio").map((option) => option.textContent)).toContain("Greater than");
    expect(within(optionMenu).queryByRole("menuitemradio", { name: "Date is" })).toBeNull();

    await user.click(familyButton);
    await user.click(within(await within(document.body).findByTestId("conditional-format-rule-family-menu")).getByRole("menuitemradio", { name: "Dates" }));
    await user.click(optionButton);
    optionMenu = await within(document.body).findByTestId("conditional-format-rule-option-menu");
    expect(within(optionMenu).getAllByRole("menuitemradio").map((option) => option.textContent)).toContain("Date is");
    expect(within(optionMenu).queryByRole("menuitemradio", { name: "Greater than" })).toBeNull();

    await user.click(familyButton);
    await user.click(within(await within(document.body).findByTestId("conditional-format-rule-family-menu")).getByRole("menuitemradio", { name: "Top / bottom & average" }));
    await user.click(optionButton);
    optionMenu = await within(document.body).findByTestId("conditional-format-rule-option-menu");
    expect(within(optionMenu).getAllByRole("menuitemradio").map((option) => option.textContent)).toContain("Above average");
    expect(within(optionMenu).getAllByRole("menuitemradio").map((option) => option.textContent)).toContain("Top values");
    expect(within(optionMenu).queryByRole("menuitemradio", { name: "Date is" })).toBeNull();

    await user.click(familyButton);
    await user.click(within(await within(document.body).findByTestId("conditional-format-rule-family-menu")).getByRole("menuitemradio", { name: "Formula" }));
    await user.click(optionButton);
    optionMenu = await within(document.body).findByTestId("conditional-format-rule-option-menu");
    expect(within(optionMenu).getAllByRole("menuitemradio").map((option) => option.textContent)).toEqual(["Custom formula is"]);
  });

  it("creates text and blank conditional formats from the side panel", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Project Alpha");
      store.setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Text contains");
    const textValue = within(panel).getByRole("textbox", { name: "Text" }) as HTMLInputElement;
    await user.type(textValue, "alpha");
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "text",
        operator: "contains",
        value: "alpha",
      });
      expect(within(panel).getByText("Text contains alpha")).toBeTruthy();
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBe("#fce8e6");
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)?.bgColor).toBeUndefined();
    });

    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Is empty");
    expect(within(panel).queryByRole("textbox", { name: "Text" })).toBeNull();
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "blank",
        operator: "blank",
      });
      expect(within(panel).getByText("Is empty")).toBeTruthy();
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)?.bgColor).toBe("#fce8e6");
    });
  });

  it("uses grid-picked references for text conditional format operands", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Project Alpha");
      store.setCellInput(0, 1, "Alpha");
      store.setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Text contains");

    const applyRange = within(panel).getByRole("textbox", { name: "Apply to range" }) as HTMLInputElement;
    const textValue = within(panel).getByRole("textbox", { name: "Text" }) as HTMLInputElement;
    await user.click(textValue);
    clickCell(container, 0, 1);

    await waitFor(() => {
      expect(textValue.value).toBe("=B1");
      expectFormulaReferenceCanvas(container);
    });
    expect(applyRange.value).toBe("A1");

    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "text",
        operator: "contains",
        value: { kind: "formula", formula: "=B1" },
      });
      expect(within(panel).getByText("Text contains =B1")).toBeTruthy();
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBe("#fce8e6");
    });
  });

  it("uses named ranges when grid-picking conditional format operands", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const canvas = getGridCanvas(container);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Project Alpha");
      store.setCellInput(0, 1, "Alpha");
      store.setSelection({ row: 0, col: 1 }, { row: 0, col: 1 });
      expect(defineNamedRange("Needle")).toBe(true);
      store.setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Text contains");

    const applyRange = within(panel).getByRole("textbox", { name: "Apply to range" }) as HTMLInputElement;
    const textValue = within(panel).getByRole("textbox", { name: "Text" }) as HTMLInputElement;
    await user.click(textValue);
    clickCell(container, 0, 1);

    await waitFor(() => {
      expect(textValue.value).toBe("=Needle");
      expectFormulaReferenceCanvas(container);
    });
    expect(applyRange.value).toBe("A1");

    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "text",
        operator: "contains",
        value: { kind: "formula", formula: "=Needle" },
      });
      expect(findLastCanvasFillRectIndex(canvas, "#fce8e6")).toBeGreaterThanOrEqual(0);
    });
  });

  it("creates a between conditional format with formula operands", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "5");
      store.setCellInput(1, 0, "9");
      store.setCellInput(0, 1, "4");
      store.setCellInput(1, 1, "6");
      store.setCellInput(0, 2, "10");
      store.setCellInput(1, 2, "8");
      store.setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Between");

    const threshold = within(panel).getByRole("textbox", { name: "Threshold" }) as HTMLInputElement;
    const threshold2 = within(panel).getByRole("textbox", { name: "Second threshold" }) as HTMLInputElement;
    fireEvent.change(threshold, {
      target: { value: "=B1" },
    });
    fireEvent.change(threshold2, {
      target: { value: "=C1" },
    });
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "cellValue",
        operator: "between",
        value: { kind: "formula", formula: "=B1" },
        value2: { kind: "formula", formula: "=C1" },
      });
    });
  });

  it("creates duplicate and unique value conditional formats from the side panel", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Alpha");
      store.setCellInput(1, 0, "alpha");
      store.setCellInput(2, 0, "Beta");
      store.setSelection({ row: 0, col: 0 }, { row: 3, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Duplicate values");
    expect(within(panel).queryByRole("textbox", { name: "Threshold" })).toBeNull();
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "duplicateValues",
        operator: "duplicate",
      });
      expect(within(panel).getByText("Duplicate values")).toBeTruthy();
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBe("#fce8e6");
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)?.bgColor).toBe("#fce8e6");
      expect(getEffectiveCellFormat(sheet, { row: 2, col: 0 }, sheet.cells["2,0"]?.format)?.bgColor).toBeUndefined();
      expect(getEffectiveCellFormat(sheet, { row: 3, col: 0 }, sheet.cells["3,0"]?.format)?.bgColor).toBeUndefined();
    });

    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Unique values");
    await setConditionalFormatColor(
      user,
      panel,
      "Fill color",
      "conditional-format-fill-color-more-input",
      "#d7f4df",
    );
    await setConditionalFormatColor(
      user,
      panel,
      "Text color",
      "conditional-format-text-color-more-input",
      "#0b8043",
    );
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "duplicateValues",
        operator: "unique",
      });
      expect(within(panel).getByText("Unique values")).toBeTruthy();
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBe("#fce8e6");
      expect(getEffectiveCellFormat(sheet, { row: 2, col: 0 }, sheet.cells["2,0"]?.format)?.textColor).toBe("#0b8043");
      expect(getEffectiveCellFormat(sheet, { row: 2, col: 0 }, sheet.cells["2,0"]?.format)?.bgColor).toBe("#d7f4df");
      expect(getEffectiveCellFormat(sheet, { row: 3, col: 0 }, sheet.cells["3,0"]?.format)?.textColor).toBeUndefined();
    });
  });

  it("creates error and no-error conditional formats from the side panel", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "=1/0");
      store.setCellInput(1, 0, "Done");
      store.setCellInput(2, 0, "=2+2");
      store.setSelection({ row: 0, col: 0 }, { row: 2, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Errors");
    expect(within(panel).queryByRole("textbox", { name: "Threshold" })).toBeNull();
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "error",
        operator: "error",
      });
      expect(within(panel).getByText("Errors")).toBeTruthy();
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBe("#fce8e6");
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)?.bgColor).toBeUndefined();
      expect(getEffectiveCellFormat(sheet, { row: 2, col: 0 }, sheet.cells["2,0"]?.format)?.bgColor).toBeUndefined();
    });

    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "No errors");
    await setConditionalFormatColor(
      user,
      panel,
      "Fill color",
      "conditional-format-fill-color-more-input",
      "#d7f4df",
    );
    await setConditionalFormatColor(
      user,
      panel,
      "Text color",
      "conditional-format-text-color-more-input",
      "#0b8043",
    );
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "error",
        operator: "nonError",
      });
      expect(within(panel).getByText("No errors")).toBeTruthy();
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.textColor).toBe("#a50e0e");
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBe("#fce8e6");
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)?.textColor).toBe("#0b8043");
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)?.bgColor).toBe("#d7f4df");
      expect(getEffectiveCellFormat(sheet, { row: 2, col: 0 }, sheet.cells["2,0"]?.format)?.textColor).toBe("#0b8043");
    });
  });

  it("creates a two-color scale conditional format from the side panel", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "0");
      store.setCellInput(1, 0, "50");
      store.setCellInput(2, 0, "100");
      store.setCellInput(3, 0, "Text");
      store.setSelection({ row: 0, col: 0 }, { row: 3, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Color scale");
    expect(within(panel).queryByLabelText("Fill color")).toBeNull();
    fireEvent.change(within(panel).getByLabelText("Min color"), {
      target: { value: "#000000" },
    });
    fireEvent.change(within(panel).getByLabelText("Max color"), {
      target: { value: "#ffffff" },
    });
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "colorScale",
        minColor: "#000000",
        maxColor: "#ffffff",
      });
      expect(within(panel).getByText("Color scale")).toBeTruthy();
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBe("#000000");
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)?.bgColor).toBe("#808080");
      expect(getEffectiveCellFormat(sheet, { row: 2, col: 0 }, sheet.cells["2,0"]?.format)?.bgColor).toBe("#ffffff");
      expect(getEffectiveCellFormat(sheet, { row: 3, col: 0 }, sheet.cells["3,0"]?.format)?.bgColor).toBeUndefined();
    });
  });

  it("creates a two-color scale conditional format with formula stop values from the side panel", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "0");
      store.setCellInput(1, 0, "50");
      store.setCellInput(2, 0, "100");
      store.setCellInput(0, 1, "25");
      store.setCellInput(0, 2, "75");
      store.setSelection({ row: 0, col: 0 }, { row: 2, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Color scale");
    fireEvent.change(within(panel).getByLabelText("Min value type"), {
      target: { value: "formula" },
    });
    fireEvent.change(within(panel).getByLabelText("Max value type"), {
      target: { value: "formula" },
    });
    fireEvent.change(within(panel).getByLabelText("Min value"), {
      target: { value: "=B1" },
    });
    fireEvent.change(within(panel).getByLabelText("Max value"), {
      target: { value: "=C1" },
    });
    fireEvent.change(within(panel).getByLabelText("Min color"), {
      target: { value: "#000000" },
    });
    fireEvent.change(within(panel).getByLabelText("Max color"), {
      target: { value: "#ffffff" },
    });
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "colorScale",
        minColor: "#000000",
        min: { type: "formula", value: { kind: "formula", formula: "=B1" } },
        maxColor: "#ffffff",
        max: { type: "formula", value: { kind: "formula", formula: "=C1" } },
      });
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBe("#000000");
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)?.bgColor).toBe("#808080");
      expect(getEffectiveCellFormat(sheet, { row: 2, col: 0 }, sheet.cells["2,0"]?.format)?.bgColor).toBe("#ffffff");
    });
  });

  it("creates a two-color scale conditional format with percent stop values from the side panel", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "0");
      store.setCellInput(1, 0, "25");
      store.setCellInput(2, 0, "50");
      store.setCellInput(3, 0, "75");
      store.setCellInput(4, 0, "100");
      store.setSelection({ row: 0, col: 0 }, { row: 4, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Color scale");
    fireEvent.change(within(panel).getByLabelText("Min value type"), {
      target: { value: "percent" },
    });
    fireEvent.change(within(panel).getByLabelText("Max value type"), {
      target: { value: "percentile" },
    });
    fireEvent.change(within(panel).getByLabelText("Min value"), {
      target: { value: "25" },
    });
    fireEvent.change(within(panel).getByLabelText("Max value"), {
      target: { value: "75" },
    });
    fireEvent.change(within(panel).getByLabelText("Min color"), {
      target: { value: "#000000" },
    });
    fireEvent.change(within(panel).getByLabelText("Max color"), {
      target: { value: "#ffffff" },
    });
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "colorScale",
        minColor: "#000000",
        min: { type: "percent", value: 25 },
        maxColor: "#ffffff",
        max: { type: "percentile", value: 75 },
      });
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBe("#000000");
      expect(getEffectiveCellFormat(sheet, { row: 2, col: 0 }, sheet.cells["2,0"]?.format)?.bgColor).toBe("#808080");
      expect(getEffectiveCellFormat(sheet, { row: 4, col: 0 }, sheet.cells["4,0"]?.format)?.bgColor).toBe("#ffffff");
    });
  });

  it("creates a three-color scale conditional format from the side panel", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "0");
      store.setCellInput(1, 0, "25");
      store.setCellInput(2, 0, "50");
      store.setCellInput(3, 0, "75");
      store.setCellInput(4, 0, "100");
      store.setSelection({ row: 0, col: 0 }, { row: 4, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Color scale");
    await user.click(within(panel).getByRole("button", { name: "3-color" }));
    fireEvent.change(within(panel).getByLabelText("Min color"), {
      target: { value: "#000000" },
    });
    fireEvent.change(within(panel).getByLabelText("Mid color"), {
      target: { value: "#ff0000" },
    });
    fireEvent.change(within(panel).getByLabelText("Max color"), {
      target: { value: "#ffffff" },
    });
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "colorScale",
        minColor: "#000000",
        midColor: "#ff0000",
        maxColor: "#ffffff",
      });
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBe("#000000");
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)?.bgColor).toBe("#800000");
      expect(getEffectiveCellFormat(sheet, { row: 2, col: 0 }, sheet.cells["2,0"]?.format)?.bgColor).toBe("#ff0000");
      expect(getEffectiveCellFormat(sheet, { row: 3, col: 0 }, sheet.cells["3,0"]?.format)?.bgColor).toBe("#ff8080");
      expect(getEffectiveCellFormat(sheet, { row: 4, col: 0 }, sheet.cells["4,0"]?.format)?.bgColor).toBe("#ffffff");
    });

    await user.click(within(panel).getByRole("button", { name: "Edit rule Color scale" }));
    expect(within(panel).getByRole("button", { name: "3-color" }).getAttribute("aria-pressed")).toBe("true");
    expect((within(panel).getByLabelText("Mid color") as HTMLInputElement).value).toBe("#ff0000");
  });

  it("creates a three-color scale conditional format with a formula midpoint from the side panel", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "0");
      store.setCellInput(1, 0, "25");
      store.setCellInput(2, 0, "50");
      store.setCellInput(3, 0, "75");
      store.setCellInput(4, 0, "100");
      store.setCellInput(0, 1, "25");
      store.setSelection({ row: 0, col: 0 }, { row: 4, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Color scale");
    await user.click(within(panel).getByRole("button", { name: "3-color" }));
    fireEvent.change(within(panel).getByLabelText("Midpoint value type"), {
      target: { value: "formula" },
    });
    fireEvent.change(within(panel).getByLabelText("Midpoint value"), {
      target: { value: "=B1" },
    });
    fireEvent.change(within(panel).getByLabelText("Min color"), {
      target: { value: "#000000" },
    });
    fireEvent.change(within(panel).getByLabelText("Mid color"), {
      target: { value: "#ff0000" },
    });
    fireEvent.change(within(panel).getByLabelText("Max color"), {
      target: { value: "#ffffff" },
    });
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "colorScale",
        minColor: "#000000",
        midColor: "#ff0000",
        mid: { type: "formula", value: { kind: "formula", formula: "=B1" } },
        maxColor: "#ffffff",
      });
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBe("#000000");
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)?.bgColor).toBe("#ff0000");
      expect(getEffectiveCellFormat(sheet, { row: 4, col: 0 }, sheet.cells["4,0"]?.format)?.bgColor).toBe("#ffffff");
    });
  });

  it("creates a data bar conditional format from the side panel", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "0");
      store.setCellInput(1, 0, "50");
      store.setCellInput(2, 0, "100");
      store.setSelection({ row: 0, col: 0 }, { row: 2, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Data bar");
    fireEvent.change(within(panel).getByLabelText("Min value type"), {
      target: { value: "number" },
    });
    fireEvent.change(within(panel).getByLabelText("Max value type"), {
      target: { value: "number" },
    });
    fireEvent.change(within(panel).getByLabelText("Min value"), {
      target: { value: "0" },
    });
    fireEvent.change(within(panel).getByLabelText("Max value"), {
      target: { value: "100" },
    });
    fireEvent.change(within(panel).getByLabelText("Bar color"), {
      target: { value: "#4f86f7" },
    });
    await user.click(within(panel).getByLabelText("Show value"));
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      const canvas = getGridCanvas(container);
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "dataBar",
        color: "#4f86f7",
        min: { type: "number", value: 0 },
        max: { type: "number", value: 100 },
        showValue: false,
      });
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)?.dataBar).toEqual({
        color: "#4f86f7",
        ratio: 0.5,
        axisRatio: 0,
        axisColor: "#6b7280",
        direction: "positive",
        showValue: false,
      });
      expect(getEffectiveCellFormat(sheet, { row: 2, col: 0 }, sheet.cells["2,0"]?.format)?.dataBar).toEqual({
        color: "#4f86f7",
        ratio: 1,
        axisRatio: 0,
        axisColor: "#6b7280",
        direction: "positive",
        showValue: false,
      });
      expect(findLastCanvasFillRectIndex(canvas, "#4f86f7")).toBeGreaterThanOrEqual(0);
      expect(findLastCanvasTextOperation(canvas, "50")).toBeUndefined();
    });
  });

  it("creates a mixed-sign data bar conditional format from the side panel", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "-100");
      store.setCellInput(1, 0, "-50");
      store.setCellInput(2, 0, "0");
      store.setCellInput(3, 0, "50");
      store.setCellInput(4, 0, "100");
      store.setSelection({ row: 0, col: 0 }, { row: 4, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Data bar");
    fireEvent.change(within(panel).getByLabelText("Bar color"), {
      target: { value: "#4f86f7" },
    });
    fireEvent.change(within(panel).getByLabelText("Negative color"), {
      target: { value: "#fbbc04" },
    });
    fireEvent.change(within(panel).getByLabelText("Axis color"), {
      target: { value: "#111827" },
    });
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      const canvas = getGridCanvas(container);
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "dataBar",
        color: "#4f86f7",
        negativeColor: "#fbbc04",
        axisColor: "#111827",
      });
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)?.dataBar).toEqual({
        color: "#fbbc04",
        ratio: 0.5,
        axisRatio: 0.5,
        axisColor: "#111827",
        direction: "negative",
        showValue: true,
      });
      expect(getEffectiveCellFormat(sheet, { row: 3, col: 0 }, sheet.cells["3,0"]?.format)?.dataBar).toEqual({
        color: "#4f86f7",
        ratio: 0.5,
        axisRatio: 0.5,
        axisColor: "#111827",
        direction: "positive",
        showValue: true,
      });
      expect(findLastCanvasFillRectIndex(canvas, "#fbbc04")).toBeGreaterThanOrEqual(0);
      expect(findLastCanvasFillRectIndex(canvas, "#4f86f7")).toBeGreaterThanOrEqual(0);
      expect(findLastCanvasFillRectIndex(canvas, "#111827")).toBeGreaterThanOrEqual(0);
    });
  });

  it("creates ranked value conditional formats from the side panel", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "1");
      store.setCellInput(1, 0, "2");
      store.setCellInput(2, 0, "2");
      store.setCellInput(3, 0, "3");
      store.setCellInput(4, 0, "4");
      store.setCellInput(5, 0, "Text");
      store.setSelection({ row: 0, col: 0 }, { row: 5, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Bottom values");
    await user.click(within(panel).getByRole("button", { name: "%" }));
    const valueInput = within(panel).getByRole("spinbutton", { name: "Value" });
    await user.clear(valueInput);
    await user.type(valueInput, "40");
    await setConditionalFormatColor(
      user,
      panel,
      "Fill color",
      "conditional-format-fill-color-more-input",
      "#d7f4df",
    );
    await setConditionalFormatColor(
      user,
      panel,
      "Text color",
      "conditional-format-text-color-more-input",
      "#0b8043",
    );
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "rankedValues",
        direction: "bottom",
        mode: "percent",
        value: 40,
      });
      expect(within(panel).getByText("Bottom 40%")).toBeTruthy();
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBe("#d7f4df");
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)?.bgColor).toBe("#d7f4df");
      expect(getEffectiveCellFormat(sheet, { row: 2, col: 0 }, sheet.cells["2,0"]?.format)?.textColor).toBe("#0b8043");
      expect(getEffectiveCellFormat(sheet, { row: 3, col: 0 }, sheet.cells["3,0"]?.format)?.bgColor).toBeUndefined();
      expect(getEffectiveCellFormat(sheet, { row: 5, col: 0 }, sheet.cells["5,0"]?.format)?.bgColor).toBeUndefined();
    });
  });

  it("creates average value conditional formats from the side panel", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "1");
      store.setCellInput(1, 0, "2");
      store.setCellInput(2, 0, "3");
      store.setCellInput(3, 0, "4");
      store.setCellInput(4, 0, "Text");
      store.setSelection({ row: 0, col: 0 }, { row: 4, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Above average");
    expect(within(panel).queryByRole("spinbutton", { name: "Value" })).toBeNull();
    await setConditionalFormatColor(
      user,
      panel,
      "Fill color",
      "conditional-format-fill-color-more-input",
      "#fff4cc",
    );
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "averageValues",
        operator: "aboveAverage",
      });
      expect(within(panel).getByText("Above average")).toBeTruthy();
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBeUndefined();
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)?.bgColor).toBeUndefined();
      expect(getEffectiveCellFormat(sheet, { row: 2, col: 0 }, sheet.cells["2,0"]?.format)?.bgColor).toBe("#fff4cc");
      expect(getEffectiveCellFormat(sheet, { row: 3, col: 0 }, sheet.cells["3,0"]?.format)?.bgColor).toBe("#fff4cc");
      expect(getEffectiveCellFormat(sheet, { row: 4, col: 0 }, sheet.cells["4,0"]?.format)?.bgColor).toBeUndefined();
    });
  });

  it("creates a custom formula conditional format from the side panel", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "4");
      store.setCellInput(1, 0, "8");
      store.setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Custom formula is");
    const formula = within(panel).getByRole("textbox", { name: "Formula" }) as HTMLInputElement;
    const addButton = within(panel).getByRole("button", { name: "Add rule" }) as HTMLButtonElement;
    fireEvent.change(formula, {
      target: { value: "=A1>" },
    });
    expect(addButton.disabled).toBe(true);
    expect(formula.getAttribute("aria-invalid")).toBe("true");
    expect(within(panel).getByText("Enter a valid formula")).toBeTruthy();

    await user.clear(formula);
    await user.type(formula, "=A1>5");
    await user.click(addButton);

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "formula",
        formula: "=A1>5",
      });
      expect(within(panel).getByText("Formula =A1>5")).toBeTruthy();
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBeUndefined();
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)?.bgColor).toBe("#fce8e6");
    });
  });

  it("localizes stored conditional format formula operands in the side panel", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      setSettings({ locale: "fr-FR", functionLanguage: "en", decimalSeparator: "," });
      store.setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
      addConditionalFormatRule(
        {
          type: "cellValue",
          operator: "greaterThan",
          value: { kind: "formula", formula: "=SUM(B1,C1)" },
        },
        { bgColor: "#fce8e6" },
      );
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    expect(within(panel).getByText("Greater than =SUM(B1;C1)")).toBeTruthy();

    await user.click(within(panel).getByRole("button", { name: "Edit rule Greater than =SUM(B1;C1)" }));
    const threshold = within(panel).getByRole("textbox", { name: "Threshold" }) as HTMLInputElement;
    expect(threshold.value).toBe("=SUM(B1;C1)");

    await user.click(within(panel).getByRole("button", { name: "Save rule" }));

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().getActiveSheet().conditionalFormats?.[0]?.condition).toEqual({
        type: "cellValue",
        operator: "greaterThan",
        value: { kind: "formula", formula: "=SUM(B1,C1)" },
      });
    });
  });

  it("localizes stored custom conditional formulas in the side panel", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      setSettings({ locale: "fr-FR", functionLanguage: "en", decimalSeparator: "," });
      store.setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
      addConditionalFormatRule(
        {
          type: "formula",
          formula: "=SUM(A1,B1)>1.5",
        },
        { bgColor: "#fce8e6" },
      );
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    expect(within(panel).getByText("Formula =SUM(A1;B1)>1,5")).toBeTruthy();

    await user.click(within(panel).getByRole("button", { name: "Edit rule Formula =SUM(A1;B1)>1,5" }));
    const formula = within(panel).getByRole("textbox", { name: "Formula" }) as HTMLInputElement;
    expect(formula.value).toBe("=SUM(A1;B1)>1,5");

    await user.click(within(panel).getByRole("button", { name: "Save rule" }));

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().getActiveSheet().conditionalFormats?.[0]?.condition).toEqual({
        type: "formula",
        formula: "=SUM(A1,B1)>1.5",
      });
    });
  });

  it("replaces the active custom formula reference while grid-picking ranges", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Custom formula is");

    const applyRange = within(panel).getByRole("textbox", { name: "Apply to range" }) as HTMLInputElement;
    const formula = within(panel).getByRole("textbox", { name: "Formula" }) as HTMLInputElement;
    await user.click(formula);
    formula.setSelectionRange(0, 0);
    fireEvent.select(formula);

    dragCells(container, 0, 1, 1, 2);
    await waitFor(() => {
      expect(formula.value).toBe("=B1:C2");
      expectFormulaReferenceCanvas(container);
    });
    expect(applyRange.value).toBe("A1");

    dragCells(container, 0, 0, 1, 0);
    await waitFor(() => {
      expect(formula.value).toBe("=A1:A2");
    });
    expect(applyRange.value).toBe("A1");
  });

  it("creates a date conditional format from the side panel", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "2026-04-28");
      store.setCellInput(1, 0, "2026-04-29");
      store.setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Date is");
    fireEvent.change(within(panel).getByLabelText("Date"), {
      target: { value: "2026-04-28" },
    });
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "date",
        operator: "dateIs",
        value: buildDateSerial(2026, 4, 28),
      });
      expect(within(panel).getByText(/Date is/)).toBeTruthy();
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBe("#fce8e6");
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)?.bgColor).toBeUndefined();
    });
  });

  it("creates a relative date preset conditional format from the side panel", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const today = new Date();
    const eightDaysAgo = new Date(today.getFullYear(), today.getMonth(), today.getDate() - 8);
    const sixDaysAgo = new Date(today.getFullYear(), today.getMonth(), today.getDate() - 6);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, String(buildDateSerialFromDate(eightDaysAgo)));
      store.setCellInput(1, 0, String(buildDateSerialFromDate(sixDaysAgo)));
      store.setCellInput(2, 0, String(buildDateSerialFromDate(today)));
      store.setSelection({ row: 0, col: 0 }, { row: 2, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "In the last 7 days");
    expect(within(panel).queryByRole("textbox", { name: "Date" })).toBeNull();
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "date",
        operator: "last7Days",
      });
      expect(within(panel).getByText("In the last 7 days")).toBeTruthy();
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBeUndefined();
      expect(getEffectiveCellFormat(sheet, { row: 1, col: 0 }, sheet.cells["1,0"]?.format)?.bgColor).toBe("#fce8e6");
      expect(getEffectiveCellFormat(sheet, { row: 2, col: 0 }, sheet.cells["2,0"]?.format)?.bgColor).toBe("#fce8e6");
    });
  });

  it("uses grid-picked references for date conditional format operands", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "2026-04-28");
      store.setCellInput(0, 1, "2026-04-28");
      store.setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Date is");

    const applyRange = within(panel).getByRole("textbox", { name: "Apply to range" }) as HTMLInputElement;
    const dateValue = within(panel).getByRole("textbox", { name: "Date" }) as HTMLInputElement;
    await user.click(dateValue);
    clickCell(container, 0, 1);

    await waitFor(() => {
      expect(dateValue.value).toBe("=B1");
      expectFormulaReferenceCanvas(container);
    });
    expect(applyRange.value).toBe("A1");

    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.condition).toEqual({
        type: "date",
        operator: "dateIs",
        value: { kind: "formula", formula: "=B1" },
      });
      expect(within(panel).getByText("Date is =B1")).toBeTruthy();
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBe("#fce8e6");
    });
  });

  it("keeps the conditional format panel passive during unrelated selection changes", () => {
    let renderCount = 0;
    render(
      <Profiler
        id="conditional-format-panel"
        onRender={() => {
          renderCount += 1;
        }}
      >
        <ConditionalFormatPanel onClose={() => {}} />
      </Profiler>,
    );

    const renderCountAfterMount = renderCount;
    act(() => {
      useSpreadsheetStore.getState().setSelection({ row: 0, col: 1 }, { row: 0, col: 1 });
    });

    expect(renderCount).toBe(renderCountAfterMount);
  });

  it("filters conditional format rules by current selection or worksheet", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "9");
      store.setCellInput(0, 1, "9");
      addGreaterThanConditionalFormatRule(
        5,
        { bgColor: "#fce8e6" },
        [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      );
      addGreaterThanConditionalFormatRule(
        7,
        { bgColor: "#d7f4df" },
        [{ start: { row: 0, col: 1 }, end: { row: 0, col: 1 } }],
      );
      store.setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    const scope = within(panel).getByRole("combobox", { name: "Show formatting rules for" });

    expect(within(panel).getByText("Greater than 5")).toBeTruthy();
    expect(within(panel).getByText("Greater than 7")).toBeTruthy();

    await user.selectOptions(scope, "selection");
    expect(within(panel).getByText("Greater than 5")).toBeTruthy();
    expect(within(panel).queryByText("Greater than 7")).toBeNull();

    act(() => {
      useSpreadsheetStore.getState().setSelection({ row: 0, col: 1 }, { row: 0, col: 1 });
    });

    await waitFor(() => {
      expect(within(panel).queryByText("Greater than 5")).toBeNull();
      expect(within(panel).getByText("Greater than 7")).toBeTruthy();
    });

    await user.selectOptions(scope, "worksheet");
    expect(within(panel).getByText("Greater than 5")).toBeTruthy();
    expect(within(panel).getByText("Greater than 7")).toBeTruthy();
  });

  it("routes grid selection to the focused conditional format field", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "9");
      store.setCellInput(0, 1, "4");
      store.setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
      addGreaterThanConditionalFormatRule(5, {
        bgColor: "#fce8e6",
        textColor: "#a50e0e",
      });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "Edit rule Greater than 5" }));

    const applyRange = within(panel).getByRole("textbox", { name: "Apply to range" }) as HTMLInputElement;
    const threshold = within(panel).getByRole("textbox", { name: "Threshold" }) as HTMLInputElement;
    expect(applyRange.value).toBe("A1");
    expect(threshold.value).toBe("5");

    clickCell(container, 0, 1);
    await waitFor(() => {
      expect(useSpreadsheetStore.getState().selection.activeCell).toEqual({ row: 0, col: 1 });
    });
    expect(applyRange.value).toBe("A1");
    expect(threshold.value).toBe("5");

    await user.click(threshold);
    clickCell(container, 0, 0);

    await waitFor(() => {
      expect(threshold.value).toBe("=A1");
      expectFormulaReferenceCanvas(container);
    });
    expect(applyRange.value).toBe("A1");

    clickCell(container, 0, 1);
    await waitFor(() => {
      expect(threshold.value).toBe("=B1");
    });
    expect(applyRange.value).toBe("A1");
  });

  it("edits the apply range for a conditional format rule", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "9");
      store.setCellInput(0, 1, "9");
      store.setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
      addGreaterThanConditionalFormatRule(5, {
        bgColor: "#fce8e6",
        textColor: "#a50e0e",
      });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "Edit rule Greater than 5" }));

    const applyRange = within(panel).getByRole("textbox", { name: "Apply to range" }) as HTMLInputElement;
    expect(applyRange.value).toBe("A1");
    await user.click(applyRange);
    clickCell(container, 0, 1);
    await waitFor(() => {
      expect(applyRange.value).toBe("B1");
    });
    clickCell(container, 0, 0);
    await waitFor(() => {
      expect(applyRange.value).toBe("A1");
    });
    await user.clear(applyRange);
    await user.type(applyRange, "A0");
    const saveButton = within(panel).getByRole("button", { name: "Save rule" }) as HTMLButtonElement;
    expect(saveButton.disabled).toBe(true);
    expect(within(panel).getByText("Enter a valid range")).toBeTruthy();

    await user.clear(applyRange);
    await user.type(applyRange, "B1");
    expect(saveButton.disabled).toBe(false);
    await user.click(saveButton);

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.ranges).toEqual([
        { start: { row: 0, col: 1 }, end: { row: 0, col: 1 } },
      ]);
      expect(within(panel).getByText("Range B1")).toBeTruthy();
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBeUndefined();
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 1 }, sheet.cells["0,1"]?.format)?.bgColor).toBe("#fce8e6");
    });
  });

  it("edits, deletes, and reorders conditional format rules from the side panel", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const canvas = getGridCanvas(container);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "9");
      store.setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
      addGreaterThanConditionalFormatRule(5, {
        bgColor: "#fce8e6",
        textColor: "#a50e0e",
        italic: true,
        fontFamily: "Georgia, serif",
        fontSize: 18,
        wrapStyle: "wrap",
      });
      addGreaterThanConditionalFormatRule(3, {
        bgColor: "#d7f4df",
        textColor: "#0b8043",
      });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });

    expect(within(panel).getByText("Greater than 3")).toBeTruthy();
    expect(within(panel).getByText("Greater than 5")).toBeTruthy();
    expect(findLastCanvasFillRectIndex(canvas, "#d7f4df")).toBeGreaterThanOrEqual(0);

    await user.click(within(panel).getByRole("button", { name: "Move rule down Greater than 3" }));

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.conditionalFormats?.map((rule) => (
        rule.condition.type === "cellValue" ? rule.condition.value : null
      ))).toEqual([5, 3]);
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBe("#fce8e6");
      expect(findLastCanvasFillRectIndex(canvas, "#fce8e6")).toBeGreaterThanOrEqual(0);
    });

    await user.click(within(panel).getByRole("button", { name: "Edit rule Greater than 5" }));
    const threshold = within(panel).getByRole("textbox", { name: "Threshold" }) as HTMLInputElement;
    await user.clear(threshold);
    await user.type(threshold, "10");
    await setConditionalFormatColor(
      user,
      panel,
      "Fill color",
      "conditional-format-fill-color-more-input",
      "#fff4cc",
    );
    await user.click(within(panel).getByRole("button", { name: "Underline" }));
    await user.click(within(panel).getByRole("button", { name: "Save rule" }));

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.conditionalFormats?.map((rule) => (
        rule.condition.type === "cellValue" ? rule.condition.value : null
      ))).toEqual([10, 3]);
      expect(sheet.conditionalFormats?.[0]?.format).toMatchObject({
        bgColor: "#fff4cc",
        textColor: "#a50e0e",
        italic: true,
        underline: true,
        fontFamily: "Georgia, serif",
        fontSize: 18,
        wrapStyle: "wrap",
      });
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBe("#d7f4df");
    });

    await user.click(within(panel).getByRole("button", { name: "Delete rule Greater than 3" }));

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.conditionalFormats?.map((rule) => (
        rule.condition.type === "cellValue" ? rule.condition.value : null
      ))).toEqual([10]);
      expect(within(panel).queryByText("Greater than 3")).toBeNull();
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBeUndefined();
    });
  });

  it("clears conditional format rules from the selected range in the side panel", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "9");
      store.setCellInput(0, 1, "9");
      store.setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
      addGreaterThanConditionalFormatRule(5, {
        bgColor: "#fce8e6",
      });
      store.setSelection({ row: 0, col: 1 }, { row: 0, col: 1 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    expect(within(panel).getByText("Greater than 5")).toBeTruthy();

    await user.click(within(panel).getByRole("button", { name: "Rule actions" }));
    expect((within(panel).getByRole("menuitem", {
      name: "Clear rules from selected range",
    }) as HTMLButtonElement).disabled).toBe(true);
    fireEvent.keyDown(document, { key: "Escape" });

    act(() => {
      useSpreadsheetStore.getState().setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });
    await user.click(within(panel).getByRole("button", { name: "Rule actions" }));
    await user.click(within(panel).getByRole("menuitem", { name: "Clear rules from selected range" }));

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.conditionalFormats ?? []).toEqual([]);
      expect(within(panel).getByText("No conditional format rules")).toBeTruthy();
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBeUndefined();
    });
  });

  it("confirms before clearing all conditional format rules from the side panel", async () => {
    const user = userEvent.setup();
    const confirm = vi.spyOn(window, "confirm")
      .mockReturnValueOnce(false)
      .mockReturnValueOnce(true);
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "9");
      store.setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
      addGreaterThanConditionalFormatRule(5, {
        bgColor: "#fce8e6",
      });
      addGreaterThanConditionalFormatRule(3, {
        textColor: "#0b8043",
      });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    expect(within(panel).getByText("Greater than 5")).toBeTruthy();
    expect(within(panel).getByText("Greater than 3")).toBeTruthy();

    await user.click(within(panel).getByRole("button", { name: "Rule actions" }));
    await user.click(within(panel).getByRole("menuitem", { name: "Clear all rules on this sheet" }));
    expect(confirm).toHaveBeenCalledWith("Clear all conditional format rules on this sheet?");
    expect(useSpreadsheetStore.getState().getActiveSheet().conditionalFormats).toHaveLength(2);

    await user.click(within(panel).getByRole("button", { name: "Rule actions" }));
    await user.click(within(panel).getByRole("menuitem", { name: "Clear all rules on this sheet" }));

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().getActiveSheet().conditionalFormats ?? []).toEqual([]);
      expect(within(panel).getByText("No conditional format rules")).toBeTruthy();
    });
  });

  it("preserves regular conditional format fields that the side panel does not edit", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "9");
      store.setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
      addGreaterThanConditionalFormatRule(5, {
        bold: true,
        fontFamily: "Georgia, serif",
        fontSize: 18,
        wrapStyle: "wrap",
        displayFormat: DISPLAY_FORMAT_PERCENT_VALUE,
        align: "right",
        verticalAlign: "bottom",
      });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });

    await user.click(within(panel).getByRole("button", { name: "Edit rule Greater than 5" }));
    await user.click(within(panel).getByRole("button", { name: "Save rule" }));

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.format).toEqual({
        bold: true,
        fontFamily: "Georgia, serif",
        fontSize: 18,
        wrapStyle: "wrap",
        displayFormat: DISPLAY_FORMAT_PERCENT_VALUE,
        align: "right",
        verticalAlign: "bottom",
      });
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)).toMatchObject({
        bold: true,
        fontFamily: "Georgia, serif",
        fontSize: 18,
        wrapStyle: "wrap",
        displayFormat: DISPLAY_FORMAT_PERCENT_VALUE,
        align: "right",
        verticalAlign: "bottom",
      });
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.bgColor).toBeUndefined();
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.textColor).toBeUndefined();
    });
  });

  it("clears conditional format fill and text colors from the side panel", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "9");
      store.setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
      addGreaterThanConditionalFormatRule(5, {
        bgColor: "#fce8e6",
        textColor: "#a50e0e",
        bold: true,
      });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "Edit rule Greater than 5" }));

    await resetConditionalFormatColor(user, panel, "Fill color");
    await resetConditionalFormatColor(user, panel, "Text color");
    await user.click(within(panel).getByRole("button", { name: "Save rule" }));

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.format).toEqual({ bold: true });
      const effective = getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format);
      expect(effective?.bold).toBe(true);
      expect(effective?.bgColor).toBeUndefined();
      expect(effective?.textColor).toBeUndefined();
    });
  });

  it("duplicates conditional format rules and edits stop-if-true from the side panel", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "9");
      store.setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
      addGreaterThanConditionalFormatRule(5, {
        bgColor: "#fce8e6",
        textColor: "#a50e0e",
      }, undefined, true);
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });

    await user.click(within(panel).getByRole("button", { name: "Edit rule Greater than 5" }));
    const stopIfTrue = within(panel).getByRole("checkbox", { name: "Stop if true" }) as HTMLInputElement;
    expect(stopIfTrue.checked).toBe(true);
    await user.click(stopIfTrue);
    await user.click(within(panel).getByRole("button", { name: "Save rule" }));

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.stopIfTrue).toBeUndefined();
    });

    await user.click(within(panel).getByRole("button", { name: "Duplicate rule Greater than 5" }));

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.conditionalFormats).toHaveLength(2);
      expect(sheet.conditionalFormats?.[0]?.id).not.toBe(sheet.conditionalFormats?.[1]?.id);
      expect(sheet.conditionalFormats?.[1]?.condition).toEqual(sheet.conditionalFormats?.[0]?.condition);
      expect(sheet.conditionalFormats?.[1]?.format).toEqual(sheet.conditionalFormats?.[0]?.format);
      expect(sheet.conditionalFormats?.[1]?.stopIfTrue).toBeUndefined();
    });
  });

  it("applies preset text and background colors from the toolbar and can reset them", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const canvas = getGridCanvas(container);

    act(() => {
      useSpreadsheetStore.getState().setCellInput(0, 0, "Hello");
    });

    clickCell(container, 0, 0);

    await user.click(within(container).getByRole("button", { name: "Text color" }));
    await user.click(within(container).getByRole("menuitemradio", { name: "Use text color #34a853" }));

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().getActiveSheet().cells["0,0"]?.format?.textColor).toBe("#34a853");
      expect(findLastCanvasTextOperation(canvas, "Hello")?.fillStyle).toBe("#34a853");
    });

    await user.click(within(container).getByRole("button", { name: "Background color" }));
    await user.click(within(container).getByRole("menuitemradio", { name: "Use background color #fbbc04" }));

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().getActiveSheet().cells["0,0"]?.format?.bgColor).toBe("#fbbc04");
      expect(findLastCanvasFillRectIndex(canvas, "#fbbc04")).toBeGreaterThanOrEqual(0);
    });

    await user.click(within(container).getByRole("button", { name: "Text color" }));
    await user.click(within(container).getByRole("button", { name: "Reset" }));

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().getActiveSheet().cells["0,0"]?.format?.textColor).toBeUndefined();
      expect(findLastCanvasTextOperation(canvas, "Hello")?.fillStyle).toBe("#000");
    });

    await user.click(within(container).getByRole("button", { name: "Background color" }));
    await user.click(within(container).getByRole("button", { name: "Reset" }));

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().getActiveSheet().cells["0,0"]?.format?.bgColor).toBeUndefined();
    });
  });

  it("remembers more-colors picks at the document level and shows them as custom colors", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      useSpreadsheetStore.getState().setCellInput(0, 0, "Hello");
    });

    clickCell(container, 0, 0);

    await user.click(within(container).getByRole("button", { name: "Text color" }));
    fireEvent.change(within(container).getByTestId("text-color-more-input"), {
      target: { value: "#123456" },
    });

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().getActiveSheet().cells["0,0"]?.format?.textColor).toBe("#123456");
      expect(useSpreadsheetStore.getState().customColors).toEqual(["#123456"]);
    });

    await user.click(within(container).getByRole("button", { name: "Background color" }));
    expect(within(container).getByText("Custom colors")).toBeTruthy();
    await user.click(within(container).getByRole("menuitemradio", { name: "Use background color #123456" }));

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().getActiveSheet().cells["0,0"]?.format?.bgColor).toBe("#123456");
    });
  });

  it("localizes color picker content with the display language", async () => {
    resetSpreadsheetStore({ persistence: null, rows: 20, cols: 10, displayLanguage: "fr" });
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      useSpreadsheetStore.getState().setCellInput(0, 0, "Bonjour");
    });

    clickCell(container, 0, 0);

    await user.click(within(container).getByRole("button", { name: "Couleur du texte" }));
    expect(within(container).getByRole("menu", { name: "Options de couleur du texte" })).toBeTruthy();
    expect(within(container).getByRole("menuitemradio", { name: "Utiliser la couleur du texte #34a853" })).toBeTruthy();
    expect(within(container).getByRole("button", { name: "Autres couleurs" })).toBeTruthy();
    expect(within(container).getByRole("button", { name: "Réinitialiser" })).toBeTruthy();

    fireEvent.change(within(container).getByTestId("text-color-more-input"), {
      target: { value: "#123456" },
    });

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().customColors).toEqual(["#123456"]);
    });

    await user.click(within(container).getByRole("button", { name: "Couleur d'arrière-plan" }));
    expect(within(container).getByRole("menu", { name: "Options de couleur d'arrière-plan" })).toBeTruthy();
    expect(within(container).getByText("Couleurs personnalisées")).toBeTruthy();
    expect(
      within(container).getByRole("menuitemradio", { name: "Utiliser la couleur d'arrière-plan #123456" }),
    ).toBeTruthy();
  });

  it("clears selected formatting from the toolbar", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const canvas = getGridCanvas(container);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "1000.12");
      formatSelectedCells({
        bold: true,
        bgColor: "#ff00ff",
        displayFormat: "0.00E+00",
      });
      applyBorderPreset("all");
      addGreaterThanConditionalFormatRule(500, { textColor: "#0b8043" });
    });

    clickCell(container, 0, 0);
    await user.click(within(container).getByTestId("toolbar-clear-options"));
    const clearOptions = within(container).getByRole("menu", { name: "Clear options" });
    expect(within(clearOptions).getByRole("menuitem", { name: "Clear content" })).toBeTruthy();
    expect(within(clearOptions).getByRole("menuitem", { name: "Clear formatting" })).toBeTruthy();
    expect(within(clearOptions).getByRole("menuitem", { name: "Clear all" })).toBeTruthy();
    await user.keyboard("{Escape}");
    await user.click(within(container).getByTestId("toolbar-clear-formatting"));

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.cells["0,0"]?.input).toBe("1000.12");
      expect(sheet.cells["0,0"]?.format).toBeUndefined();
      expect(sheet.conditionalFormats ?? []).toEqual([]);
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.textColor)
        .toBeUndefined();
      expect(getCellBorderStyle(sheet.borderEdges, 0, 0, "top")).toBeUndefined();
      expect(findLastCanvasTextOperation(canvas, "1000.12")).toBeDefined();
    });
  });

  it("clears selected content and formatting from the toolbar menu", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "1000.12");
      formatSelectedCells({
        bold: true,
        bgColor: "#ff00ff",
      });
      applyBorderPreset("all");
      addGreaterThanConditionalFormatRule(500, { textColor: "#0b8043" });
    });

    clickCell(container, 0, 0);
    await user.click(within(container).getByTestId("toolbar-clear-options"));
    await user.click(within(container).getByTestId("toolbar-clear-all"));

    await waitFor(() => {
      const sheet = useSpreadsheetStore.getState().getActiveSheet();
      expect(sheet.cells["0,0"]?.input).toBe("");
      expect(sheet.cells["0,0"]?.format).toBeUndefined();
      expect(sheet.conditionalFormats ?? []).toEqual([]);
      expect(getCellBorderStyle(sheet.borderEdges, 0, 0, "top")).toBeUndefined();
    });
  });

  it("renders selection shading beneath baseline grid strokes", async () => {
    const { container } = render(<Spreadsheet />);
    const canvas = getGridCanvas(container);

    act(() => {
      useSpreadsheetStore.getState().setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
    });

    await waitFor(() => {
      const selectionFillIndex = findLastCanvasFillRectIndex(canvas, "#e8f0fe");
      const gridStrokeIndex = findLastCanvasFillRectIndex(canvas, "#e5e7eb");

      expect(selectionFillIndex).toBeGreaterThanOrEqual(0);
      expect(gridStrokeIndex).toBeGreaterThan(selectionFillIndex);
    });
  });

  it("renders formatted cell fills above baseline grid strokes", async () => {
    const { container } = render(<Spreadsheet />);
    const canvas = getGridCanvas(container);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
      formatSelectedCells({ bgColor: "#ff00ff" });
      store.setSelection({ row: 0, col: 1 }, { row: 0, col: 1 });
    });

    await waitFor(() => {
      const formattedFillIndex = findLastCanvasFillRectIndex(canvas, "#ff00ff");
      const gridStrokeIndex = findLastCanvasFillRectIndex(canvas, "#e5e7eb");

      expect(formattedFillIndex).toBeGreaterThan(gridStrokeIndex);
    });
  });

  it("keeps the active formatted cell background instead of forcing white", async () => {
    const { container } = render(<Spreadsheet />);
    const canvas = getGridCanvas(container);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
      formatSelectedCells({ bgColor: "#ff00ff" });
    });

    await waitFor(() => {
      expect(findCanvasFillRect(canvas, {
        x: 0,
        y: 0,
        width: DEFAULT_COL_WIDTH,
        height: DEFAULT_ROW_HEIGHT,
        fillStyle: "#ff00ff",
      })).toBeDefined();
    });
  });

  it("defaults text wrapping to overflow and lets the toolbar switch wrap styles", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const canvas = getGridCanvas(container);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "hello world");
      store.setColumnWidth(0, 72);
    });

    clickCell(container, 0, 0);
    await waitFor(() => {
      expect(findLastCanvasTextOperation(canvas, "hello world")).toBeTruthy();
    });

    const wrapButton = within(container).getByTitle("Text wrapping");
    await user.click(wrapButton);

    const overflowOption = within(container).getByRole("menuitemradio", { name: "Overflow" });
    expect(overflowOption.getAttribute("aria-checked")).toBe("true");

    await user.click(within(container).getByRole("menuitemradio", { name: "Wrap" }));
    await waitFor(() => {
      const wrappedOps = getCurrentCanvasTextOperations(canvas)
        .filter((operation) => operation.text === "hello " || operation.text === "world");
      expect(wrappedOps).toHaveLength(2);
      expect(findLastCanvasTextOperation(canvas, "hello world")).toBeUndefined();
      expect(useSpreadsheetStore.getState().getActiveSheet().cells["0,0"]?.format?.wrapStyle).toBe("wrap");
    });

    await user.click(wrapButton);
    await user.click(within(container).getByRole("menuitemradio", { name: "Clip" }));
    expect(useSpreadsheetStore.getState().getActiveSheet().cells["0,0"]?.format?.wrapStyle).toBe("clip");
  });

  it("auto-expands the row immediately when switching a long cell to wrap", async () => {
    render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "hello world");
      store.setColumnWidth(0, 72);
      store.setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });

    expect(useSpreadsheetStore.getState().getActiveSheet().rowHeights[0]).toBeUndefined();

    act(() => {
      formatSelectedCells({ wrapStyle: "wrap" });
    });

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().getActiveSheet().rowHeights[0]).toBe(52);
    });
  });

  it("recomputes wrapped row height when the column width changes", async () => {
    render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "hello world");
      store.setColumnWidth(0, 48);
      store.setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
      formatSelectedCells({ wrapStyle: "wrap" });
    });

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().getActiveSheet().rowHeights[0]).toBe(72);
    });

    act(() => {
      useSpreadsheetStore.getState().setColumnWidth(0, 72);
    });

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().getActiveSheet().rowHeights[0]).toBe(52);
    });
  });

  it("recomputes wrapped row height when the font size changes", async () => {
    render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "hello world");
      store.setColumnWidth(0, 72);
      store.setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
      formatSelectedCells({ wrapStyle: "wrap" });
    });

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().getActiveSheet().rowHeights[0]).toBe(52);
    });

    act(() => {
      formatSelectedCells({ fontSize: 18 });
    });

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().getActiveSheet().rowHeights[0]).toBe(68);
    });
  });

  it("recomputes row height for larger single-line font sizes", async () => {
    render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Hello");
      store.setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });

    expect(useSpreadsheetStore.getState().getActiveSheet().rowHeights[0]).toBeUndefined();

    act(() => {
      formatSelectedCells({ fontSize: 24 });
    });

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().getActiveSheet().rowHeights[0]).toBe(41);
    });
  });

  it("matches in-cell editor text metrics to the rendered cell text", () => {
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Hello");
      store.setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
      formatSelectedCells({
        align: "right",
        bold: true,
        italic: true,
        underline: true,
        strikethrough: true,
        fontFamily: "Georgia, serif",
        fontSize: 18,
        textColor: "#123456",
      });
      doubleClickCell({ row: 0, col: 0 });
    });

    const editor = within(getGrid(container)).getByLabelText("Cell editor") as HTMLTextAreaElement;
    expect(editor.style.textAlign).toBe("right");
    expect(editor.style.fontFamily).toBe("Georgia, serif");
    expect(editor.style.fontSize).toBe("18px");
    expect(editor.style.lineHeight).toBe(`${getCellLineHeightForSize(18)}px`);
    expect(editor.style.fontWeight).toBe("700");
    expect(editor.style.fontStyle).toBe("italic");
    expect(editor.style.textDecorationLine).toBe("underline line-through");
    expect(editor.style.color).toBe("rgb(18, 52, 86)");
    expect(Number.parseInt(editor.style.paddingLeft, 10) + CELL_EDITOR_BORDER_WIDTH).toBe(CELL_PADDING_X);
    expect(Number.parseInt(editor.style.paddingTop, 10) + CELL_EDITOR_BORDER_WIDTH).toBe(CELL_PADDING_Y);
  });

  it("keeps the in-cell editor unwrapped and expands it horizontally while editing", async () => {
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "hello world again");
      doubleClickCell({ row: 0, col: 0 });
    });

    const editor = within(getGrid(container)).getByLabelText("Cell editor") as HTMLTextAreaElement;
    await waitFor(() => {
      expect(editor.getAttribute("wrap")).toBe("off");
      expect(editor.style.whiteSpace).toBe("pre");
      expect(editor.style.height).toBe(`${DEFAULT_ROW_HEIGHT}px`);
      expect(Number.parseInt(editor.style.width, 10)).toBeGreaterThan(DEFAULT_COL_WIDTH);
    });
  });

  it("positions editor text at the top or bottom of taller rows", async () => {
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "salut");
      store.setRowHeight(0, 60);
      store.setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
      formatSelectedCells({ verticalAlign: "top" });
      doubleClickCell({ row: 0, col: 0 });
    });

    let editor = within(getGrid(container)).getByLabelText("Cell editor") as HTMLTextAreaElement;
    await waitFor(() => {
      expect(editor.style.paddingTop).toBe("0px");
      expect(editor.style.paddingBottom).toBe("36px");
    });

    act(() => {
      commitEdit();
      formatSelectedCells({ verticalAlign: "bottom" });
      doubleClickCell({ row: 0, col: 0 });
    });

    editor = within(getGrid(container)).getByLabelText("Cell editor") as HTMLTextAreaElement;
    await waitFor(() => {
      expect(editor.style.paddingTop).toBe("36px");
      expect(editor.style.paddingBottom).toBe("0px");
    });
  });

  it("vertically centers single-line editor text in taller rows", async () => {
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "salut");
      store.setRowHeight(0, 60);
      doubleClickCell({ row: 0, col: 0 });
    });

    const editor = within(getGrid(container)).getByLabelText("Cell editor") as HTMLTextAreaElement;
    await waitFor(() => {
      expect(editor.style.height).toBe("60px");
      expect(editor.style.paddingTop).toBe("18px");
      expect(editor.style.paddingBottom).toBe("18px");
    });
  });

  it("expands the row after committing a wrapped long edit", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const grid = getGrid(container);

    act(() => {
      useSpreadsheetStore.getState().setColumnWidth(0, 72);
      formatSelectedCells({ wrapStyle: "wrap" });
    });

    (grid as HTMLDivElement).focus();
    await user.keyboard("hello world");
    await user.keyboard("{Enter}");

    await waitFor(() => {
      expect(useSpreadsheetStore.getState().getActiveSheet().rowHeights[0]).toBe(52);
    });
  });

  it("centers single-line canvas text vertically within the cell line box", async () => {
    const { container } = render(<Spreadsheet />);
    const canvas = getGridCanvas(container);

    act(() => {
      useSpreadsheetStore.getState().setCellInput(0, 0, "Hello");
    });

    await waitFor(() => {
      const op = findLastCanvasTextOperation(canvas, "Hello");
      expect(op).toBeDefined();
      expect(op?.y).toBe(15);
    });
  });

  it("uses a consistent canvas baseline across glyph shapes", async () => {
    const { container } = render(<Spreadsheet />);
    const canvas = getGridCanvas(container);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Hello");
      store.setCellInput(0, 1, "yyy");
    });

    await waitFor(() => {
      const hello = findLastCanvasTextOperation(canvas, "Hello");
      const yyy = findLastCanvasTextOperation(canvas, "yyy");
      expect(hello).toBeDefined();
      expect(yyy).toBeDefined();
      expect(hello?.y).toBe(yyy?.y);
    });
  });
});

// @vitest-environment jsdom

import { afterEach, beforeAll, beforeEach, describe, expect, it, vi } from "vitest";
import { act, cleanup, fireEvent, render, waitFor, within } from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import { Profiler, useState } from "react";
import { Spreadsheet } from "../Spreadsheet";
import { ConditionalFormatPanel } from "../ConditionalFormatPanel";
import { PivotTableGridFieldMenu } from "../PivotTableGridFieldMenu";
import {
  parseNativeWorkbook,
  parseXlsxWorkbook,
  type SpreadsheetPivotTableAxisFieldReadModel,
} from "../spreadsheet-ui-session";
import { startEditing as startEditingFromUi } from "../spreadsheet-editor-actions";
import { initializeSpreadsheetStore, resetSpreadsheetStore } from "../../store/spreadsheet-store";
import { getSpreadsheetRuntime } from "../../store/spreadsheet-runtime";
import {
  getSpreadsheetSessionRuntimeBinding,
} from "../../store/spreadsheet-session-runtime-binding";
import { getSpreadsheetStoreDebugSnapshot } from "../../../tests/spreadsheet-store-debug";
import {
  addConditionalFormatRule,
  addGreaterThanConditionalFormatRule,
  addSelectionRange,
  commitNameBoxValue,
  commitEdit,
  copy as copyClipboard,
  createToolbarActionsViewModel,
  doubleClickCell,
  dispatchCreateTableCommand,
  dispatchFilterHeaderMenuCommand,
  dispatchSheetTabCommand,
  dispatchToolbarBorderCommand,
  dispatchToolbarFormattingCommand,
  dispatchToolbarFreezePaneCommand,
  dispatchToolbarMergeCommand,
  dispatchToolbarTableCommand,
  getActiveSheet,
  getCellData,
  getClipboardPayload,
  hideColumns,
  hideRows,
  redo,
  undo,
  setActiveCell,
  setCellInput,
  setColumnWidth,
  setEditorSelection,
  setFormulaAutocompleteIndex,
  setRowHeight,
  setSettings,
  setSelection,
  setTableColumnTotal,
  startEditing,
  getActiveReferenceHighlights,
  getFormulaAssistState,
} from "../../test-utils/spreadsheet-test-commands";
import { DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT, MIN_ROW_HEIGHT } from "@msheet/core/spreadsheet-defaults";
import type { DataValidationRule } from "@msheet/core";
import type { PersistenceAdapter, PersistedState } from "@msheet/workbook";
import { getEffectiveCellFormat } from "@msheet/conditional-formatting";
import {
  DISPLAY_FORMAT_PERCENT_VALUE,
  type BorderPreset,
  type CellFormat,
} from "@msheet/session";
import { getCellBorderStyle } from "@msheet/core/borders";
import { cellKey } from "@msheet/core/cell-address";
import { buildDateSerial, buildDateSerialFromDate } from "@msheet/core/temporal";
import { unwrapCellValue } from "../../test-utils/cell-values";
import { setDisplayLanguage } from "../../store/display-language-model";
import { getShowFormulaBar } from "../formula-bar-visibility-model";
import { getShowFormulas } from "../show-formulas-model";
import { getShowHeadings } from "../worksheet-headings-visibility-model";
import { getWorksheetViewMode } from "../worksheet-view-mode-model";
import {
  CELL_EDITOR_BORDER_WIDTH,
  CELL_FONT_FAMILY,
  CELL_LINE_HEIGHT,
  CELL_PADDING_X,
  CELL_PADDING_Y,
  CELL_TEXT_SIZE,
  getCellLineHeightForSize,
} from "../cell-text-layout";

const NORMAL_RANGE_SELECTION_FILL = "#e8f0fe";
const GRID_TEST_EDGE_FUZZ = 4;
const HEADER_TEST_STROKE_FUZZ = 1;
const COL_HEADER_HEIGHT = 24;
const ROW_HEADER_WIDTH = 50;

function openAppSubmenu(
  container: HTMLElement,
  category: string,
  submenu: string,
): HTMLElement {
  let rootMenu = within(container).queryByRole("menu", { name: category });
  if (!rootMenu) {
    fireEvent.click(within(container).getByRole("menuitem", { name: category }));
    rootMenu = within(container).getByRole("menu", { name: category });
  }
  fireEvent.mouseEnter(within(rootMenu).getByRole("menuitem", { name: submenu }));
  return within(document.body).getByRole("menu", { name: submenu });
}

function openPageSetupSubmenu(container: HTMLElement, submenu: string): HTMLElement {
  const pageSetupMenu = openAppSubmenu(container, "File", "Page setup");
  fireEvent.mouseEnter(within(pageSetupMenu).getByRole("menuitem", { name: submenu }));
  return within(document.body).getByRole("menu", { name: submenu });
}

function createAutomaticPivot() {
  return getSpreadsheetSessionRuntimeBinding()
    .session.pivotTables.createFromSelection(undefined, {
      initialFieldPlacement: "automatic",
    });
}

function populateActivePivotWithAutomaticFields(): void {
  const pivotTables = getSpreadsheetSessionRuntimeBinding().session.pivotTables;
  const model = pivotTables.getFieldListReadModel();
  if (!model) throw new Error("Expected an active PivotTable field list");
  for (const field of model.fields) {
    const area = field.isNumeric ? "values" : "rows";
    const command = field.addCommands.find(
      (option) => option.area === area,
    )?.command;
    if (!command || !pivotTables.dispatchFieldCommand(command).ok) {
      throw new Error(`Expected ${field.name} to be added to ${area}`);
    }
  }
}

function defineNamedRange(name: string): boolean {
  return commitNameBoxValue(name).ok;
}

function getListCondition(rule: DataValidationRule | null) {
  if (!rule || rule.condition.kind !== "list") throw new Error("Expected a list validation rule");
  return rule.condition;
}

function formatSelectedCells(format: Partial<CellFormat>): void {
  if ("displayFormat" in format) {
    dispatchToolbarFormattingCommand({
      kind: "setDisplayFormat",
      displayFormat: format.displayFormat,
    });
  }
  if ("bgColor" in format) {
    dispatchToolbarFormattingCommand({
      kind: "setBackgroundColor",
      color: format.bgColor,
    });
  }
  if ("fontFamily" in format) {
    dispatchToolbarFormattingCommand({
      kind: "setFontFamily",
      fontFamily: format.fontFamily,
    });
  }
  if ("fontSize" in format) {
    dispatchToolbarFormattingCommand({
      kind: "setFontSize",
      fontSize: format.fontSize,
    });
  }
  if ("align" in format && format.align) {
    dispatchToolbarFormattingCommand({
      kind: "setHorizontalAlign",
      align: format.align,
    });
  }
  if ("verticalAlign" in format && format.verticalAlign) {
    dispatchToolbarFormattingCommand({
      kind: "setVerticalAlign",
      verticalAlign: format.verticalAlign,
    });
  }
  if ("wrapStyle" in format && format.wrapStyle) {
    dispatchToolbarFormattingCommand({
      kind: "setWrapStyle",
      wrapStyle: format.wrapStyle,
    });
  }
  if ("textColor" in format) {
    dispatchToolbarFormattingCommand({
      kind: "setTextColor",
      color: format.textColor,
    });
  }
  if (format.bold) {
    dispatchToolbarFormattingCommand({ kind: "toggleTextStyle", style: "bold" });
  }
  if (format.italic) {
    dispatchToolbarFormattingCommand({ kind: "toggleTextStyle", style: "italic" });
  }
  if (format.underline) {
    dispatchToolbarFormattingCommand({ kind: "toggleTextStyle", style: "underline" });
  }
  if (format.strikethrough) {
    dispatchToolbarFormattingCommand({ kind: "toggleTextStyle", style: "strikethrough" });
  }
}

function applyBorderPreset(preset: BorderPreset): void {
  dispatchToolbarBorderCommand({ kind: "applyBorderPreset", preset });
}

function addSheet(): void {
  dispatchSheetTabCommand({ kind: "addSheet" });
}

function renameSheet(sheetId: string, name: string): void {
  dispatchSheetTabCommand({ kind: "renameSheet", sheetId, name });
}

function setActiveSheet(sheetId: string): void {
  dispatchSheetTabCommand({ kind: "setActiveSheet", sheetId });
}

function createTableFromReference(reference: string, hasHeaders: boolean) {
  return dispatchCreateTableCommand({
    kind: "createTableFromReference",
    reference,
    hasHeaders,
  });
}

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
const canvasOperationRegions = new WeakMap<
  HTMLCanvasElement,
  "column" | "corner" | "grid" | "row" | "surface"
>();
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
      moveTo: vi.fn(),
      lineTo: vi.fn(),
      rect: vi.fn(),
      stroke: vi.fn(),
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
  const overlayCanvas = within(container).queryByTestId("grid-viewport-overlay-canvas");
  const canvas = overlayCanvas instanceof HTMLCanvasElement
    ? overlayCanvas
    : getGridCanvas(container);
  return createCanvasOperationView(canvas, "column");
}

function getRowHeaderCanvas(container: HTMLElement) {
  const overlayCanvas = within(container).queryByTestId("grid-viewport-overlay-canvas");
  const canvas = overlayCanvas instanceof HTMLCanvasElement
    ? overlayCanvas
    : getGridCanvas(container);
  return createCanvasOperationView(canvas, "row");
}

function getCornerHeaderCanvas(container: HTMLElement) {
  const overlayCanvas = within(container).queryByTestId("grid-viewport-overlay-canvas");
  const canvas = overlayCanvas instanceof HTMLCanvasElement
    ? overlayCanvas
    : getGridCanvas(container);
  return createCanvasOperationView(canvas, "corner");
}

function createCanvasOperationView(
  canvas: HTMLCanvasElement,
  region: "corner" | "column" | "row" | "surface",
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

async function expectTabFocusContained(
  user: ReturnType<typeof userEvent.setup>,
  firstControl: HTMLElement,
  lastControl: HTMLElement,
) {
  lastControl.focus();
  await user.tab();
  expect(document.activeElement).toBe(firstControl);

  await user.tab({ shift: true });
  expect(document.activeElement).toBe(lastControl);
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
  const sheet = getActiveSheet();
  let left = ROW_HEADER_WIDTH;
  for (let index = 0; index < col; index += 1) {
    if (sheet.hiddenColumns?.[index]) continue;
    left += sheet.columnWidths[index] ?? DEFAULT_COL_WIDTH;
  }

  const width = sheet.hiddenColumns?.[col] ? 0 : (sheet.columnWidths[col] ?? DEFAULT_COL_WIDTH);
  return edge === "resize" ? left + width : left + (width / 2);
}

function getRowHeaderClientY(row: number, edge: "center" | "resize" = "center") {
  const sheet = getActiveSheet();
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

  const viewportOverlayCanvas = within(container)
    .queryByTestId("grid-viewport-overlay-canvas");
  if (viewportOverlayCanvas instanceof HTMLCanvasElement) {
    return getCurrentCanvasFillRectOperations(viewportOverlayCanvas);
  }

  return getCurrentCanvasFillRectOperations(
    createCanvasOperationView(getGridCanvas(container), "surface"),
  );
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

function getOverlayCanvasTextOperations(container: HTMLElement, testId: string) {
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

function clickCellWithChrome(
  container: HTMLElement,
  row: number,
  col: number,
  rowHeaderWidth: number,
  columnHeaderHeight: number,
) {
  const surface = getGridCanvas(container);
  const clientX = rowHeaderWidth + (col * DEFAULT_COL_WIDTH) + 10;
  const clientY = columnHeaderHeight + (row * DEFAULT_ROW_HEIGHT) + 6;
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

function dragPivotField(
  source: HTMLElement,
  target: HTMLElement,
  clientY = 10,
) {
  const pointer = {
    clientX: 100,
    clientY,
    button: 0,
    isPrimary: true,
    pointerId: 42,
    pointerType: "mouse",
  };
  fireEvent.pointerDown(source, {
    ...pointer,
    buttons: 1,
  });
  fireEvent.pointerMove(target, {
    ...pointer,
    buttons: 1,
  });
  fireEvent.pointerUp(target, {
    ...pointer,
    buttons: 0,
  });
}

async function openPivotFieldActions(
  user: ReturnType<typeof userEvent.setup>,
  scope: HTMLElement,
  itemId: string,
) {
  await user.click(within(scope).getByTestId(`pivot-actions-${itemId}`));
  return within(document.body).getByTestId(
    `pivot-field-actions-menu-${itemId}`,
  );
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

function installMockBrowserClipboard() {
  const originalClipboardDescriptor = Object.getOwnPropertyDescriptor(navigator, "clipboard");
  const clipboard = {
    readText: vi.fn<() => Promise<string>>().mockResolvedValue(""),
    writeText: vi.fn<(text: string) => Promise<void>>().mockResolvedValue(undefined),
  };

  Object.defineProperty(navigator, "clipboard", {
    configurable: true,
    value: clipboard,
  });

  return {
    clipboard,
    restore() {
      if (originalClipboardDescriptor) {
        Object.defineProperty(navigator, "clipboard", originalClipboardDescriptor);
        return;
      }
      Reflect.deleteProperty(navigator, "clipboard");
    },
  };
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
    vi.unstubAllGlobals();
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

  it("shows spreadsheet-style selection summaries in the status bar", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "10");
      setCellInput(1, 0, "20");
      setCellInput(2, 0, "North");
      setSelection({ row: 0, col: 0 }, { row: 2, col: 0 });
    });

    const statusBar = within(container).getByTestId("status-bar");
    await waitFor(() => {
      expect(statusBar.textContent).toContain("Count Nonblank: 3");
      expect(statusBar.textContent).toContain("Average: 15");
      expect(statusBar.textContent).toContain("Sum: 30");
    });

    const trigger = within(statusBar).getByTestId("status-primary-summary");
    await user.click(trigger);
    const picker = within(statusBar).getByRole("menu", { name: "Choose primary calculation" });
    expect(within(picker).getAllByRole("menuitemradio")).toHaveLength(6);
    expect(within(picker).getAllByRole("menuitemcheckbox")).toHaveLength(6);
    expect(within(picker).getByRole("menuitemradio", { name: "Minimum: 10" })).toBeTruthy();
    expect(within(picker).getByRole("menuitemradio", { name: "Maximum: 20" })).toBeTruthy();

    await user.keyboard("{Escape}");
    expect(within(statusBar).queryByRole("menu", { name: "Choose primary calculation" }))
      .toBeNull();
    expect(document.activeElement).toBe(trigger);
  });

  it("configures and persists the primary and visible status summaries", async () => {
    const user = userEvent.setup();
    const firstRender = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "10");
      setCellInput(1, 0, "20");
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
    });

    const statusBar = within(firstRender.container).getByTestId("status-bar");
    const primary = within(statusBar).getByTestId("status-primary-summary");
    await waitFor(() => expect(primary.textContent).toBe("Sum: 30"));
    await user.click(primary);
    await user.click(within(statusBar).getByRole("menuitemradio", { name: "Maximum: 20" }));
    expect(primary.textContent).toBe("Maximum: 20");

    await user.click(primary);
    await user.click(within(statusBar).getByRole("menuitemcheckbox", { name: "Average" }));
    expect(within(statusBar).queryByText("Average: 15")).toBeNull();
    expect(JSON.parse(localStorage.getItem("msheet-status-bar-preferences") ?? "null"))
      .toEqual({
        primarySummary: "maximum",
        visibleSummaries: ["countNonBlank", "sum", "maximum"],
      });

    firstRender.unmount();
    const secondRender = render(<Spreadsheet />);
    await waitFor(() => {
      expect(within(secondRender.container).getByTestId("status-primary-summary").textContent)
        .toBe("Maximum: 20");
    });
  });

  it("formats status summaries with the spreadsheet locale", async () => {
    resetSpreadsheetStore({ persistence: null, rows: 20, cols: 10, locale: "fr-FR" });
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "1234,5");
      setCellInput(1, 0, "1000");
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
    });

    await waitFor(() => {
      expect(within(container).getByTestId("status-primary-summary").textContent)
        .toBe(`Sum: ${new Intl.NumberFormat("fr-FR").format(2234.5)}`);
    });
  });

  it("formats status aggregates with a shared workbook number format", async () => {
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "0.125");
      setCellInput(1, 0, "0.375");
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
      formatSelectedCells({ displayFormat: "0.00%" });
    });

    const statusBar = within(container).getByTestId("status-bar");
    await waitFor(() => {
      expect(within(statusBar).getByTestId("status-primary-summary").textContent)
        .toBe("Sum: 50.00%");
      expect(statusBar.textContent).toContain("Average: 25.00%");
      expect(statusBar.textContent).toContain("Count Nonblank: 2");
    });
  });

  it("zooms the renderer from status-bar controls", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const statusBar = within(container).getByTestId("status-bar");

    expect(within(statusBar).getByRole("button", { name: "Reset zoom to 100%" }).textContent)
      .toBe("100%");
    await user.click(within(statusBar).getByRole("button", { name: "Zoom in" }));

    await waitFor(() => {
      expect(within(statusBar).getByRole("button", { name: "Reset zoom to 100%" }).textContent)
        .toBe("110%");
      expect(Number.parseFloat(within(container).getByTestId("grid-interaction-layer").style.top))
        .toBeCloseTo(26.4);
      expect(Number.parseFloat(within(container).getByTestId("grid-interaction-layer").style.left))
        .toBeCloseTo(55);
    });

    await user.click(within(statusBar).getByRole("button", { name: "Reset zoom to 100%" }));
    await waitFor(() => {
      expect(within(container).getByTestId("grid-interaction-layer").style.top).toBe("24px");
    });
  });

  it("exposes toolbar groups and keyboard arrow navigation", async () => {
    const { container } = render(<Spreadsheet />);
    const toolbar = within(container).getByRole("toolbar", { name: "Spreadsheet toolbar" });
    expect(within(toolbar).getByRole("group", { name: "History and clipboard" })).toBeTruthy();
    expect(within(toolbar).getByRole("group", { name: "Number and font" })).toBeTruthy();

    const undoButton = within(toolbar).getByRole("button", { name: "Undo (Ctrl+Z)" });
    undoButton.focus();
    fireEvent.keyDown(undoButton, { key: "ArrowRight" });
    expect(within(toolbar).getByRole("button", { name: "Redo (Ctrl+Shift+Z)" }))
      .toBe(document.activeElement);
  });

  it("progressively condenses the toolbar from measured content width", async () => {
    let notifyResize = () => {};
    class ToolbarResizeObserver {
      private readonly callback: ResizeObserverCallback;

      constructor(callback: ResizeObserverCallback) {
        this.callback = callback;
        notifyResize = () => this.callback([], this as unknown as ResizeObserver);
      }

      observe() {}
      unobserve() {}
      disconnect() {}
    }
    vi.stubGlobal("ResizeObserver", ToolbarResizeObserver);

    const { container } = render(<Spreadsheet />);
    const toolbar = within(container).getByRole("toolbar", { name: "Spreadsheet toolbar" });
    const content = within(toolbar).getByTestId("toolbar-content");
    let availableWidth = 1_400;

    Object.defineProperties(content, {
      clientWidth: {
        configurable: true,
        get: () => availableWidth,
      },
      scrollWidth: {
        configurable: true,
        get: () => {
          switch (toolbar.getAttribute("data-layout-mode")) {
            case "full":
              return 1_900;
            case "compact":
              return 980;
            default:
              return 700;
          }
        },
      },
    });

    act(() => notifyResize());
    await waitFor(() => expect(toolbar.getAttribute("data-layout-mode")).toBe("compact"));
    expect(within(toolbar).getByRole("button", { name: "Search commands (Alt+/)" }))
      .toBeTruthy();

    availableWidth = 760;
    act(() => notifyResize());
    await waitFor(() => expect(toolbar.getAttribute("data-layout-mode")).toBe("condensed"));
    expect(within(toolbar).queryByRole("button", { name: /Current font/ })).toBeNull();
    expect(within(toolbar).getByRole("button", { name: "More tools" })).toBeTruthy();

    availableWidth = 2_000;
    act(() => notifyResize());
    await waitFor(() => expect(toolbar.getAttribute("data-layout-mode")).toBe("full"));
  });

  it("exposes desktop application menus with keyboard navigation", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const menubar = within(container).getByRole("menubar", { name: "Application menus" });
    const triggers = ["File", "Edit", "View", "Insert", "Format", "Data"].map((name) => (
      within(menubar).getByRole("menuitem", { name })
    ));
    expect(triggers).toHaveLength(6);

    triggers[0]?.focus();
    fireEvent.keyDown(triggers[0]!, { key: "ArrowRight" });
    expect(triggers[1]).toBe(document.activeElement);
    fireEvent.keyDown(triggers[1]!, { key: "ArrowDown" });

    const editMenu = within(menubar).getByRole("menu", { name: "Edit" });
    const undoCommand = within(editMenu).getByRole("menuitem", { name: /Undo/ });
    expect(undoCommand).toBe(document.activeElement);
    expect(undoCommand.querySelector('[data-menu-icon-kind="icon"] svg')).toBeTruthy();
    fireEvent.keyDown(document.activeElement!, { key: "Escape" });
    await waitFor(() => {
      expect(within(menubar).queryByRole("menu", { name: "Edit" })).toBeNull();
      expect(triggers[1]).toBe(document.activeElement);
    });

    await user.click(triggers[3]!);
    const insertMenu = within(menubar).getByRole("menu", { name: "Insert" });
    const rowsSubmenu = within(insertMenu).getByRole("menuitem", { name: "Rows" });
    expect(rowsSubmenu.querySelector('[data-menu-icon-kind="icon"] svg')).toBeTruthy();
    await user.click(rowsSubmenu);
    const rowsMenu = within(document.body).getByRole("menu", { name: "Rows" });
    expect(
      within(rowsMenu).getByRole("menuitem", { name: "Insert rows above" })
        .getAttribute("data-command-id"),
    ).toBe("insert-rows-above");
  });

  it("groups formatting commands into focused submenus backed by toolbar commands", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const sheetId = getSpreadsheetRuntime().session.getState().activeSheetId;
    act(() => {
      setCellInput(0, 0, "0.25");
      setActiveCell({ row: 0, col: 0 });
    });

    const numberMenu = openAppSubmenu(container, "Format", "Number");
    expect(within(numberMenu).getByRole("menuitemradio", { name: "Automatic" })
      .querySelector('[data-menu-icon-kind="check"] svg')).toBeTruthy();
    const percent = within(numberMenu).getByRole("menuitemradio", { name: "Percent" });
    expect(percent.getAttribute("data-command-id")).toBe("format-number-percent");
    await user.click(percent);
    await waitFor(() => {
      expect(getCellData(sheetId, 0, 0)?.format?.displayFormat)
        .toBe(DISPLAY_FORMAT_PERCENT_VALUE);
    });

    const fontSizeMenu = openAppSubmenu(container, "Format", "Font size");
    const size18 = within(fontSizeMenu).getByRole("menuitemradio", { name: "18" });
    expect(size18.getAttribute("data-command-id")).toBe("format-font-size-18");
    expect(size18.querySelector('[data-menu-icon-kind="empty"]')?.childElementCount).toBe(0);
    await user.click(size18);
    await waitFor(() => expect(getCellData(sheetId, 0, 0)?.format?.fontSize).toBe(18));

    const alignmentMenu = openAppSubmenu(container, "Format", "Alignment");
    await user.click(within(alignmentMenu).getByRole("menuitemcheckbox", {
      name: "Align Center",
    }));
    await waitFor(() => expect(getCellData(sheetId, 0, 0)?.format?.align).toBe("center"));

    const wrappingMenu = openAppSubmenu(container, "Format", "Text wrapping");
    await user.click(within(wrappingMenu).getByRole("menuitemcheckbox", { name: "Wrap" }));
    await waitFor(() => expect(getCellData(sheetId, 0, 0)?.format?.wrapStyle).toBe("wrap"));
  });

  it("shares the named-range manager across Data, command finder, dialog commands, and history", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const sheetId = getSpreadsheetRuntime().session.getState().activeSheetId;
    act(() => setSelection({ row: 1, col: 1 }, { row: 2, col: 2 }));

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    const dataMenu = within(container).getByRole("menu", { name: "Data" });
    const managerCommand = within(dataMenu).getByRole("menuitem", {
      name: "Named Range Manager",
    });
    expect(managerCommand.getAttribute("data-command-id")).toBe("named-range-manager");
    await user.click(managerCommand);

    let dialog = within(document.body).getByRole("dialog", { name: "Named Range Manager" });
    const nameInput = within(dialog).getByTestId("named-range-name") as HTMLInputElement;
    const referenceInput = within(dialog).getByTestId("named-range-reference") as HTMLInputElement;
    const scopeInput = within(dialog).getByTestId("named-range-scope") as HTMLSelectElement;
    const commentInput = within(dialog).getByTestId("named-range-comment") as HTMLTextAreaElement;
    expect(referenceInput.value).toBe("='Sheet1'!$B$2:$C$3");
    expect(scopeInput.disabled).toBe(false);
    await user.type(nameInput, "LocalBlock");
    await user.type(commentInput, "Planning block");
    await user.selectOptions(
      within(dialog).getByTestId("named-range-scope"),
      `worksheet:${sheetId}`,
    );
    await user.click(within(dialog).getByTestId("named-range-save"));

    await waitFor(() => {
      expect(getSpreadsheetRuntime().session.namedRanges.getReadModel().items[0]).toMatchObject({
        name: "LocalBlock",
        reference: "='Sheet1'!$B$2:$C$3",
        scope: { kind: "worksheet", sheetId },
        comment: "Planning block",
      });
      expect(within(dialog).getByText("LocalBlock")).toBeTruthy();
      expect(scopeInput.disabled).toBe(true);
    });

    await user.clear(referenceInput);
    await user.type(referenceInput, "='Sheet1'!$D$4");
    await user.click(within(dialog).getByTestId("named-range-save"));
    await waitFor(() => {
      expect(getSpreadsheetRuntime().session.namedRanges.getReadModel().items[0]?.reference)
        .toBe("='Sheet1'!$D$4");
    });

    await user.click(within(dialog).getByTestId("named-range-navigate"));
    await waitFor(() => {
      expect(getSpreadsheetRuntime().session.getState().selection.activeCell)
        .toEqual({ row: 3, col: 3 });
      expect(within(document.body).queryByRole("dialog", { name: "Named Range Manager" }))
        .toBeNull();
    });

    fireEvent.keyDown(document, { key: "/", altKey: true });
    const finder = within(document.body).getByRole("dialog", { name: "Command finder" });
    await user.type(within(finder).getByTestId("command-finder-input"), "named range manager");
    const finderCommand = within(finder).getByRole("option", { name: /Named Range Manager/ });
    expect(finderCommand.getAttribute("data-command-id")).toBe("named-range-manager");
    await user.click(finderCommand);
    dialog = within(document.body).getByRole("dialog", { name: "Named Range Manager" });
    await user.click(within(dialog).getByRole("button", { name: "Delete" }));
    expect(getSpreadsheetRuntime().session.namedRanges.getReadModel().items).toEqual([]);

    act(() => undo());
    expect(getSpreadsheetRuntime().session.namedRanges.getReadModel().items[0]?.name)
      .toBe("LocalBlock");
    act(() => redo());
    expect(getSpreadsheetRuntime().session.namedRanges.getReadModel().items).toEqual([]);
  });

  it("audits, filters, sorts, and batch-deletes defined and table names", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const runtime = getSpreadsheetRuntime();
    const sheetId = runtime.session.getState().activeSheetId;
    act(() => {
      runtime.engine.setCellInput(sheetId, 0, 0, "Region");
      runtime.engine.setCellInput(sheetId, 1, 0, "East");
      runtime.engine.createTableFromRange(sheetId, {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 1, col: 0 },
      }, { name: "SalesTable" });
      runtime.engine.defineNamedFormula("TaxRate", {
        refersTo: "=0.2",
        baseSheetId: sheetId,
        comment: "FY26 planning rate",
      });
      runtime.engine.defineNamedRange("FirstName", {
        sheetId,
        start: { row: 0, col: 0 },
      });
      runtime.engine.defineNamedRange("SecondName", {
        sheetId,
        start: { row: 1, col: 0 },
      });
    });

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", {
      name: "Named Range Manager",
    }));
    const dialog = within(document.body).getByRole("dialog", { name: "Named Range Manager" });
    const filter = within(dialog).getByTestId("named-range-filter");

    await user.selectOptions(filter, "tables");
    expect(within(dialog).getAllByTestId("named-range-row")).toHaveLength(1);
    await user.click(within(dialog).getByTestId("named-range-row"));
    expect(within(dialog).getByText(
      "You can rename this table here; its range is managed from the table tools.",
    )).toBeTruthy();
    expect((within(dialog).getByTestId("named-range-value") as HTMLInputElement).value)
      .toBe("{...}");
    expect((within(dialog).getByTestId("named-range-name") as HTMLInputElement).disabled)
      .toBe(false);
    expect((within(dialog).getByTestId("named-range-reference") as HTMLInputElement).disabled)
      .toBe(true);
    await user.clear(within(dialog).getByTestId("named-range-name"));
    await user.type(within(dialog).getByTestId("named-range-name"), "RevenueTable");
    await user.click(within(dialog).getByTestId("named-range-save"));
    expect(runtime.engine.getTable("RevenueTable")?.name).toBe("RevenueTable");

    await user.selectOptions(filter, "defined");
    const rows = within(dialog).getAllByTestId("named-range-row");
    const taxRow = rows.find((row) => row.textContent?.includes("TaxRate"));
    expect(taxRow).toBeTruthy();
    await user.click(taxRow!);
    expect((within(dialog).getByTestId("named-range-value") as HTMLInputElement).value).toBe("0.2");
    expect((within(dialog).getByTestId("named-range-comment") as HTMLTextAreaElement).value)
      .toBe("FY26 planning rate");
    await user.click(within(dialog).getByRole("button", { name: "Value" }));

    const definedRows = within(dialog).getAllByTestId("named-range-row");
    const firstRow = definedRows.find((row) => row.textContent?.includes("FirstName"));
    const secondRow = definedRows.find((row) => row.textContent?.includes("SecondName"));
    await user.click(firstRow!);
    const firstCheckbox = within(firstRow!.parentElement!).getByRole("checkbox");
    await user.click(firstCheckbox);
    expect((within(dialog).getByRole("button", { name: "Delete" }) as HTMLButtonElement).disabled)
      .toBe(true);
    expect(runtime.engine.getNamedRange("FirstName")).toBeTruthy();
    await user.click(firstCheckbox);
    await user.click(within(secondRow!.parentElement!).getByRole("checkbox"));
    await user.click(within(dialog).getByRole("button", { name: "Delete" }));
    expect(runtime.engine.getNamedRange("FirstName")).toBeUndefined();
    expect(runtime.engine.getNamedRange("SecondName")).toBeUndefined();
  });

  it("drafts a cross-sheet named-range reference until Done and restores on Done, Cancel, or Escape", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const originalSheetId = getSpreadsheetRuntime().session.getState().activeSheetId;
    let sourceSheetId = "";
    act(() => {
      addSheet();
      sourceSheetId = getSpreadsheetRuntime().session.getState().activeSheetId;
      setActiveSheet(originalSheetId);
      setSelection({ row: 1, col: 1 }, { row: 2, col: 2 });
    });

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", {
      name: "Named Range Manager",
    }));

    const dialog = within(document.body).getByRole("dialog", { name: "Named Range Manager" });
    await user.click(within(dialog).getByTestId("named-range-reference-pick"));
    expect(within(dialog).getByTestId("named-range-reference").getAttribute("data-picking"))
      .toBe("true");
    expect(within(dialog).getByText(
      "Select a cell or range on any sheet, then choose OK.",
    )).toBeTruthy();

    act(() => {
      setActiveSheet(sourceSheetId);
      setSelection({ row: 3, col: 3 }, { row: 4, col: 4 });
    });
    await waitFor(() => {
      expect((within(dialog).getByTestId("named-range-reference") as HTMLInputElement).value)
        .toBe("='Sheet2'!$D$4:$E$5");
    });
    act(() => {
      setActiveSheet(originalSheetId);
      setSelection({ row: 1, col: 1 }, { row: 2, col: 2 });
    });
    await waitFor(() => {
      expect((within(dialog).getByTestId("named-range-reference") as HTMLInputElement).value)
        .toBe("='Sheet1'!$B$2:$C$3");
    });
    act(() => {
      setActiveSheet(sourceSheetId);
      setSelection({ row: 3, col: 3 }, { row: 4, col: 4 });
    });
    await waitFor(() => {
      expect((within(dialog).getByTestId("named-range-reference") as HTMLInputElement).value)
        .toBe("='Sheet2'!$D$4:$E$5");
    });
    fireEvent.mouseUp(document.body);
    expect(within(dialog).getByTestId("named-range-reference").getAttribute("data-picking"))
      .toBe("true");
    expect(getSpreadsheetRuntime().session.getState().activeSheetId).toBe(sourceSheetId);

    await user.click(within(dialog).getByTestId("named-range-reference-done"));

    await waitFor(() => {
      expect(within(dialog).getByTestId("named-range-reference").getAttribute("data-picking"))
        .toBe("false");
      expect((within(dialog).getByTestId("named-range-reference") as HTMLInputElement).value)
        .toBe("='Sheet2'!$D$4:$E$5");
      expect(getSpreadsheetRuntime().session.getState().activeSheetId).toBe(originalSheetId);
      expect(getSpreadsheetStoreDebugSnapshot().selection.activeCell)
        .toEqual({ row: 1, col: 1 });
    });

    await user.click(within(dialog).getByTestId("named-range-reference-pick"));
    act(() => {
      setActiveSheet(sourceSheetId);
      setSelection({ row: 5, col: 5 }, { row: 6, col: 6 });
    });
    await waitFor(() => {
      expect((within(dialog).getByTestId("named-range-reference") as HTMLInputElement).value)
        .toBe("='Sheet2'!$F$6:$G$7");
    });
    await user.click(within(dialog).getByTestId("named-range-reference-cancel"));
    await waitFor(() => {
      expect((within(dialog).getByTestId("named-range-reference") as HTMLInputElement).value)
        .toBe("='Sheet2'!$D$4:$E$5");
      expect(getSpreadsheetRuntime().session.getState().activeSheetId).toBe(originalSheetId);
      expect(getSpreadsheetStoreDebugSnapshot().selection.activeCell)
        .toEqual({ row: 1, col: 1 });
    });

    await user.click(within(dialog).getByTestId("named-range-reference-pick"));
    act(() => {
      setActiveSheet(sourceSheetId);
      setSelection({ row: 7, col: 7 }, { row: 7, col: 7 });
    });
    await waitFor(() => {
      expect((within(dialog).getByTestId("named-range-reference") as HTMLInputElement).value)
        .toBe("='Sheet2'!$H$8");
    });
    fireEvent.keyDown(document, { key: "Escape" });
    await waitFor(() => {
      expect((within(dialog).getByTestId("named-range-reference") as HTMLInputElement).value)
        .toBe("='Sheet2'!$D$4:$E$5");
      expect(getSpreadsheetRuntime().session.getState().activeSheetId).toBe(originalSheetId);
      expect(getSpreadsheetStoreDebugSnapshot().selection.activeCell)
        .toEqual({ row: 1, col: 1 });
    });

    await user.type(within(dialog).getByTestId("named-range-name"), "PickedBlock");
    await user.click(within(dialog).getByTestId("named-range-save"));
    expect(getSpreadsheetRuntime().session.namedRanges.getReadModel().items[0]).toMatchObject({
      name: "PickedBlock",
      reference: "='Sheet2'!$D$4:$E$5",
    });
  });

  it("restores the pre-pick selection when the named-range manager unmounts", async () => {
    const user = userEvent.setup();
    const { container, unmount } = render(<Spreadsheet />);
    const originalSheetId = getSpreadsheetRuntime().session.getState().activeSheetId;
    let sourceSheetId = "";
    act(() => {
      addSheet();
      sourceSheetId = getSpreadsheetRuntime().session.getState().activeSheetId;
      setActiveSheet(originalSheetId);
      setSelection({ row: 1, col: 1 }, { row: 2, col: 2 });
    });

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", {
      name: "Named Range Manager",
    }));
    const dialog = within(document.body).getByRole("dialog", { name: "Named Range Manager" });
    await user.click(within(dialog).getByTestId("named-range-reference-pick"));
    act(() => {
      setActiveSheet(sourceSheetId);
      setSelection({ row: 4, col: 4 }, { row: 5, col: 5 });
    });

    unmount();

    expect(getSpreadsheetRuntime().session.getState()).toMatchObject({
      activeSheetId: originalSheetId,
      selection: {
        activeCell: { row: 1, col: 1 },
        ranges: [{ start: { row: 1, col: 1 }, end: { row: 2, col: 2 } }],
      },
    });
  });

  it("renders named-range validation errors in the active display language", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", {
      name: "Named Range Manager",
    }));
    const dialog = within(document.body).getByRole("dialog", { name: "Named Range Manager" });

    act(() => setDisplayLanguage("fr"));
    await user.type(within(dialog).getByTestId("named-range-name"), "RC");
    await user.click(within(dialog).getByTestId("named-range-save"));

    await waitFor(() => {
      expect(within(dialog).getByTestId("named-range-error").textContent)
        .toContain("Utilisez un nom commençant par une lettre");
      expect(within(dialog).getByTestId("named-range-name").getAttribute("aria-invalid"))
        .toBe("true");
    });
  });

  it("keeps generated named ranges inspectable while disabling mutation controls", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const runtime = getSpreadsheetRuntime();

    act(() => {
      [
        ["Region", "Sales"],
        ["East", "20"],
        ["West", "30"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => setCellInput(rowIndex, colIndex, value));
      });
      setSelection({ row: 0, col: 0 }, { row: 2, col: 1 });
      const created = createAutomaticPivot();
      if (!created.ok) throw new Error("Expected PivotTable creation");
      const region = runtime.engine.getPivotTableResultState(created.pivotTable.id)?.region;
      if (!region) throw new Error("Expected a generated PivotTable region");
      runtime.session.selection.setRange(region.range.start, region.range.end);
      if (!runtime.session.goTo.defineNamedRange("PivotReport")) {
        throw new Error("Expected generated named-range creation");
      }
    });

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", {
      name: "Named Range Manager",
    }));
    const dialog = within(document.body).getByRole("dialog", { name: "Named Range Manager" });
    const nameInput = within(dialog).getByTestId("named-range-name") as HTMLInputElement;
    const scopeInput = within(dialog).getByTestId("named-range-scope") as HTMLSelectElement;
    const referenceInput = within(dialog).getByTestId("named-range-reference") as HTMLInputElement;
    const referencePickButton = within(dialog).getByTestId("named-range-reference-pick") as HTMLButtonElement;
    const deleteButton = within(dialog).getByRole("button", { name: "Delete" }) as HTMLButtonElement;
    const saveButton = within(dialog).getByTestId("named-range-save") as HTMLButtonElement;
    const navigateButton = within(dialog).getByTestId("named-range-navigate") as HTMLButtonElement;

    expect(nameInput.value).toBe("PivotReport");
    expect(nameInput.disabled).toBe(true);
    expect(scopeInput.disabled).toBe(true);
    expect(referenceInput.disabled).toBe(true);
    expect(referencePickButton.disabled).toBe(true);
    expect(referencePickButton.getAttribute("aria-pressed")).toBe("false");
    expect(referenceInput.parentElement?.className).toContain("bg-gray-100");
    expect(referenceInput.parentElement?.className).not.toContain("bg-white");
    expect(deleteButton.disabled).toBe(true);
    expect(saveButton.disabled).toBe(true);
    expect(navigateButton.disabled).toBe(false);
    expect(within(dialog).getByText(
      "This name is managed by a generated report and cannot be edited here.",
    )).toBeTruthy();
  });

  it("shares editable formula suggestions across menu and toolbar entry points", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const grid = getGrid(container);

    act(() => {
      setCellInput(0, 0, "10");
      setCellInput(1, 0, "20");
      setActiveCell({ row: 2, col: 0 });
    });
    const sheetId = getSpreadsheetRuntime().session.getState().activeSheetId;

    fireEvent.keyDown(document, { key: "≠", code: "Equal", altKey: true });
    let editor = await within(grid).findByRole("textbox", { name: "Cell editor" }) as HTMLTextAreaElement;
    expect(editor.value).toBe("=SUM(A1:A2)");
    fireEvent.keyDown(editor, { key: "Escape" });
    await waitFor(() => expect(within(grid).queryByRole("textbox", { name: "Cell editor" })).toBeNull());

    await user.click(within(container).getByRole("menuitem", { name: "Insert" }));
    const insertMenu = within(container).getByRole("menu", { name: "Insert" });
    await user.click(within(insertMenu).getByRole("menuitem", { name: "Function" }));
    const functionMenu = within(document.body).getByRole("menu", { name: "Function" });
    const countCommand = within(functionMenu).getByRole("menuitem", { name: "Count" });
    expect(countCommand.getAttribute("data-command-id")).toBe("formula-suggestion-count");
    expect(within(functionMenu).getByRole("menuitem", { name: /AutoSum/ }).textContent)
      .toContain("Alt+=");
    await user.click(countCommand);

    editor = await within(grid).findByRole("textbox", { name: "Cell editor" }) as HTMLTextAreaElement;
    await waitFor(() => {
      expect(editor.value).toBe("=COUNT(A1:A2)");
      expect(getFormulaBarInput(container).value).toBe("=COUNT(A1:A2)");
      expect(document.activeElement).toBe(editor);
    });
    expect(getCellData(sheetId, 2, 0)).toBeUndefined();
    fireEvent.keyDown(editor, { key: "Escape" });
    await waitFor(() => expect(within(grid).queryByRole("textbox", { name: "Cell editor" })).toBeNull());
    expect(getSpreadsheetRuntime().session.getState().selection.activeCell)
      .toEqual({ row: 2, col: 0 });

    const autoSum = within(container).getByRole("button", { name: "AutoSum (Alt+=)" });
    expect(autoSum.getAttribute("data-command-id")).toBe("formula-suggestion-sum");
    const optionsTrigger = within(container).getByRole("button", { name: "AutoSum options" });
    await user.click(optionsTrigger);
    let suggestionMenu = within(container).getByTestId("toolbar-formula-suggestion-menu");
    await waitFor(() => {
      expect(within(suggestionMenu).getByRole("menuitem", { name: "AutoSum" }))
        .toBe(document.activeElement);
    });
    fireEvent.keyDown(document.activeElement!, { key: "End" });
    expect(within(suggestionMenu).getByRole("menuitem", { name: "Max" }))
      .toBe(document.activeElement);
    fireEvent.keyDown(document.activeElement!, { key: "Home" });
    expect(within(suggestionMenu).getByRole("menuitem", { name: "AutoSum" }))
      .toBe(document.activeElement);
    fireEvent.keyDown(document.activeElement!, { key: "Escape" });
    await waitFor(() => {
      expect(within(container).queryByTestId("toolbar-formula-suggestion-menu")).toBeNull();
      expect(optionsTrigger).toBe(document.activeElement);
    });

    fireEvent.keyDown(optionsTrigger, { key: "ArrowDown" });
    suggestionMenu = await within(container).findByTestId("toolbar-formula-suggestion-menu");
    await waitFor(() => {
      expect(within(suggestionMenu).getByRole("menuitem", { name: "AutoSum" }))
        .toBe(document.activeElement);
    });
    fireEvent.keyDown(document.activeElement!, { key: "ArrowDown" });
    expect(within(suggestionMenu).getByRole("menuitem", { name: "Average" }))
      .toBe(document.activeElement);
    fireEvent.keyDown(document.activeElement!, { key: "Enter" });

    editor = await within(grid).findByRole("textbox", { name: "Cell editor" }) as HTMLTextAreaElement;
    await waitFor(() => {
      expect(editor.value).toBe("=AVERAGE(A1:A2)");
      expect(document.activeElement).toBe(editor);
    });

    const formulaBar = getFormulaBarInput(container);
    await user.click(formulaBar);
    fireEvent.change(formulaBar, {
      target: {
        value: "=MAX(A1:A2)",
        selectionStart: 11,
        selectionEnd: 11,
      },
    });
    await waitFor(() => expect(editor.value).toBe("=MAX(A1:A2)"));
    fireEvent.keyDown(formulaBar, { key: "Enter" });

    await waitFor(() => {
      expect(within(grid).queryByRole("textbox", { name: "Cell editor" })).toBeNull();
      expect(getCellData(sheetId, 2, 0)).toMatchObject({
        input: "=MAX(A1:A2)",
        value: { kind: "number", value: 20 },
      });
    });

    act(() => undo());
    expect(getCellData(sheetId, 2, 0)).toBeUndefined();
    act(() => redo());
    expect(getCellData(sheetId, 2, 0)?.input).toBe("=MAX(A1:A2)");
  });

  it("shares fill commands across shortcuts, menus, command finder, dialog, and context menu", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const grid = getGrid(container);
    const sheetId = getSpreadsheetRuntime().session.getState().activeSheetId;

    expect(fireEvent.keyDown(grid, { key: "d", ctrlKey: true })).toBe(false);
    expect(fireEvent.keyDown(grid, { key: "r", ctrlKey: true })).toBe(false);

    act(() => {
      setCellInput(0, 0, "5");
      setSelection({ row: 0, col: 0 }, { row: 2, col: 0 });
    });
    fireEvent.keyDown(grid, { key: "d", ctrlKey: true });
    await waitFor(() => expect(unwrapCellValue(getCellData(sheetId, 2, 0)?.value ?? null)).toBe(5));

    act(() => {
      setCellInput(0, 1, "7");
      setSelection({ row: 0, col: 1 }, { row: 0, col: 3 });
    });
    fireEvent.keyDown(grid, { key: "r", ctrlKey: true });
    await waitFor(() => expect(unwrapCellValue(getCellData(sheetId, 0, 3)?.value ?? null)).toBe(7));

    await user.click(within(container).getByRole("menuitem", { name: "Edit" }));
    let editMenu = within(container).getByRole("menu", { name: "Edit" });
    await user.click(within(editMenu).getByRole("menuitem", { name: "Fill" }));
    const fillMenu = within(document.body).getByRole("menu", { name: "Fill" });
    const fillDown = within(fillMenu).getByRole("menuitem", { name: /Fill down/ });
    expect(fillDown.getAttribute("data-command-id")).toBe("fill-down");
    expect(fillDown.textContent).toContain("Ctrl+D");
    expect(within(fillMenu).getByRole("menuitem", { name: /Fill right/ }).textContent)
      .toContain("Ctrl+R");
    await user.keyboard("{Escape}");

    act(() => {
      setCellInput(0, 1, "1");
      setCellInput(0, 2, "");
      setCellInput(0, 3, "");
      setSelection({ row: 0, col: 1 }, { row: 0, col: 3 });
    });
    fireEvent.keyDown(document, { key: "/", altKey: true });
    const finder = within(document.body).getByRole("dialog", { name: "Command finder" });
    await user.type(within(finder).getByTestId("command-finder-input"), "fill series");
    const fillSeriesOption = within(finder).getByRole("option", { name: /Fill series/ });
    expect(fillSeriesOption.getAttribute("data-command-id")).toBe("fill-series");
    await user.click(fillSeriesOption);

    const dialog = within(document.body).getByRole("dialog", { name: "Fill series" });
    expect(within(dialog).getByTestId("fill-series-selection").textContent).toBe("B1:D1");
    expect((within(dialog).getByTestId("fill-series-direction") as HTMLSelectElement).value)
      .toBe("right");
    const stepInput = within(dialog).getByTestId("fill-series-step");
    const stopInput = within(dialog).getByTestId("fill-series-stop");
    await user.clear(stepInput);
    await user.type(stepInput, "2");
    await user.type(stopInput, "4");
    await user.click(within(dialog).getByRole("button", { name: "Fill" }));
    await waitFor(() => expect(within(document.body).queryByRole("dialog", { name: "Fill series" })).toBeNull());
    expect(unwrapCellValue(getCellData(sheetId, 0, 2)?.value ?? null)).toBe(3);
    expect(getCellData(sheetId, 0, 3)).toBeUndefined();

    act(() => {
      setCellInput(4, 0, "Context");
      setSelection({ row: 4, col: 0 }, { row: 6, col: 0 });
    });
    rightClickCell(container, 5, 0);
    const contextMenu = within(document.body).getByRole("menu", { name: "Cell actions" });
    const contextFillDown = within(contextMenu).getByRole("menuitem", { name: "Fill down" });
    expect(contextFillDown.getAttribute("data-command-id")).toBe("fill-down");
    await user.click(contextFillDown);
    await waitFor(() => {
      expect(unwrapCellValue(getCellData(sheetId, 6, 0)?.value ?? null)).toBe("Context");
    });
  });

  it("shares insert and delete cell commands across menus, command finder, dialogs, and context menu", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({ persistence: null, rows: 20, cols: 10, displayLanguage: "en" });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);
    const sheetId = getSpreadsheetRuntime().session.getState().activeSheetId;

    act(() => {
      setCellInput(0, 0, "10");
      setCellInput(1, 0, "20");
      setCellInput(0, 2, "=A1");
      setActiveCell({ row: 0, col: 0 });
    });

    const cellsMenu = openAppSubmenu(container, "Insert", "Cells");
    const insertCells = within(cellsMenu).getByRole("menuitem", { name: "Insert cells…" });
    expect(insertCells.getAttribute("data-command-id")).toBe("insert-cells");
    await user.click(insertCells);

    let dialog = within(document.body).getByRole("dialog", { name: "Insert cells" });
    expect(within(dialog).queryByText(/Selection:/)).toBeNull();
    expect(within(dialog).queryByText(/Insert blank cells/)).toBeNull();
    expect(within(dialog).getByRole("radio", { name: "Entire row" })).toBeTruthy();
    expect(within(dialog).getByRole("radio", { name: "Entire column" })).toBeTruthy();
    await user.click(within(dialog).getByRole("radio", { name: "Shift cells down" }));
    await user.click(within(dialog).getByRole("button", { name: "Insert" }));

    await waitFor(() => {
      expect(getCellData(sheetId, 0, 0)).toBeUndefined();
      expect(unwrapCellValue(getCellData(sheetId, 1, 0)?.value ?? null)).toBe(10);
      expect(getCellData(sheetId, 0, 2)?.input).toBe("=A2");
    });

    fireEvent.keyDown(document, { key: "/", altKey: true });
    const finder = within(document.body).getByRole("dialog", { name: "Command finder" });
    await user.type(within(finder).getByTestId("command-finder-input"), "delete cells");
    const deleteCells = within(finder).getByRole("option", { name: /^Delete cells…/ });
    expect(deleteCells.getAttribute("data-command-id")).toBe("delete-cells");
    await user.click(deleteCells);

    dialog = within(document.body).getByRole("dialog", { name: "Delete cells" });
    expect(within(dialog).getByRole("radio", { name: "Entire row" })).toBeTruthy();
    expect(within(dialog).getByRole("radio", { name: "Entire column" })).toBeTruthy();
    await user.click(within(dialog).getByRole("radio", { name: "Shift cells up" }));
    await user.click(within(dialog).getByRole("button", { name: "Delete" }));
    await waitFor(() => {
      expect(unwrapCellValue(getCellData(sheetId, 0, 0)?.value ?? null)).toBe(10);
      expect(getCellData(sheetId, 0, 2)?.input).toBe("=A1");
    });

    rightClickCell(container, 0, 0);
    const menu = within(document.body).getByRole("menu", { name: "Cell actions" });
    const shiftDown = within(menu).getByRole("menuitem", {
      name: "Insert cells, shift down",
    });
    expect(shiftDown.getAttribute("data-command-id")).toBe("insert-cells-shift-down");
    await user.click(shiftDown);
    await waitFor(() => {
      expect(getCellData(sheetId, 0, 0)).toBeUndefined();
      expect(unwrapCellValue(getCellData(sheetId, 1, 0)?.value ?? null)).toBe(10);
    });
  });

  it("shares the full paste special dialog across Edit, command finder, and context menu", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({ persistence: null, rows: 20, cols: 10, displayLanguage: "en" });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);
    const sheetId = getSpreadsheetRuntime().session.getState().activeSheetId;

    act(() => {
      setCellInput(0, 0, "2");
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
      copyClipboard();
      setCellInput(3, 3, "10");
      setCellInput(3, 4, "Keep");
      setActiveCell({ row: 3, col: 3 });
    });

    const pasteSpecialMenu = openAppSubmenu(container, "Edit", "Paste special");
    const editPasteSpecial = within(pasteSpecialMenu).getByRole("menuitem", {
      name: "More paste options…",
    });
    expect(editPasteSpecial.getAttribute("data-command-id")).toBe("paste-special");
    await user.click(editPasteSpecial);

    let dialog = within(document.body).getByRole("dialog", { name: "Paste special" });
    expect(within(dialog).getByText("Copy A1:A2 to D4:D5")).toBeTruthy();
    await user.click(within(dialog).getByRole("radio", { name: "Add" }));
    await user.click(within(dialog).getByRole("checkbox", { name: "Skip blanks" }));
    await user.click(within(dialog).getByRole("checkbox", { name: "Transpose" }));
    expect(within(dialog).getByText("Copy A1:A2 to D4:E4")).toBeTruthy();
    await user.click(within(dialog).getByRole("button", { name: "Paste" }));

    await waitFor(() => {
      expect(unwrapCellValue(getCellData(sheetId, 3, 3)?.value ?? null)).toBe(12);
      expect(getCellData(sheetId, 3, 4)?.input).toBe("Keep");
    });
    act(() => undo());
    expect(unwrapCellValue(getCellData(sheetId, 3, 3)?.value ?? null)).toBe(10);
    expect(getCellData(sheetId, 3, 4)?.input).toBe("Keep");
    act(() => redo());
    expect(unwrapCellValue(getCellData(sheetId, 3, 3)?.value ?? null)).toBe(12);

    fireEvent.keyDown(document, { key: "/", altKey: true });
    const finder = within(document.body).getByRole("dialog", { name: "Command finder" });
    await user.type(within(finder).getByTestId("command-finder-input"), "transpose");
    const finderPasteSpecial = within(finder).getByRole("option", { name: /^Paste special/ });
    expect(finderPasteSpecial.getAttribute("data-command-id")).toBe("paste-special");
    await user.click(finderPasteSpecial);
    dialog = within(document.body).getByRole("dialog", { name: "Paste special" });
    await user.click(within(dialog).getByRole("button", { name: "Cancel" }));

    rightClickCell(container, 5, 5);
    const contextMenu = within(document.body).getByRole("menu", { name: "Cell actions" });
    await user.hover(within(contextMenu).getByRole("menuitem", { name: "Paste special" }));
    const submenu = await within(document.body).findByTestId("grid-context-menu-paste-special");
    fireEvent.click(within(submenu).getByTestId("grid-context-menu-paste-special-more-options"));
    expect(within(document.body).getByRole("dialog", { name: "Paste special" })).toBeTruthy();
  });

  it("keeps Insert/Delete Cells entry points enabled when a table blocks only directional shifts", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({ persistence: null, rows: 20, cols: 10, displayLanguage: "en" });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);
    const runtime = getSpreadsheetRuntime();
    const sheetId = runtime.session.getState().activeSheetId;

    act(() => {
      setCellInput(0, 0, "Name");
      setCellInput(0, 1, "Value");
      setCellInput(1, 0, "Tea");
      setCellInput(1, 1, "2");
      expect(runtime.engine.createTableFromRange(sheetId, {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 2, col: 1 },
      })).not.toBeNull();
      setActiveCell({ row: 0, col: 0 });
    });

    const cellsMenu = openAppSubmenu(container, "Insert", "Cells");
    const insertCells = within(cellsMenu).getByRole("menuitem", { name: "Insert cells…" });
    expect((insertCells as HTMLButtonElement).disabled).toBe(false);

    await user.click(insertCells);
    let dialog = within(document.body).getByRole("dialog", { name: "Insert cells" });
    expect((within(dialog).getByRole("radio", { name: "Entire row" }) as HTMLInputElement).checked)
      .toBe(true);
    await user.click(within(dialog).getByRole("button", { name: "Cancel" }));

    const deleteMenu = openAppSubmenu(container, "Edit", "Delete");
    const deleteCells = within(deleteMenu).getByRole("menuitem", { name: "Delete cells…" });
    expect((deleteCells as HTMLButtonElement).disabled).toBe(false);

    fireEvent.keyDown(document, { key: "/", altKey: true });
    const finder = within(document.body).getByRole("dialog", { name: "Command finder" });
    await user.type(within(finder).getByTestId("command-finder-input"), "delete cells");
    const finderDeleteCells = within(finder).getByRole("option", { name: /^Delete cells…/ });
    expect((finderDeleteCells as HTMLButtonElement).disabled).toBe(false);
    await user.click(finderDeleteCells);
    dialog = within(document.body).getByRole("dialog", { name: "Delete cells" });
    expect((within(dialog).getByRole("radio", { name: "Entire row" }) as HTMLInputElement).checked)
      .toBe(true);
  });

  it("disables Insert/Delete Cells entry points when a PivotTable protects every option", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({ persistence: null, rows: 20, cols: 10, displayLanguage: "en" });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);
    const runtime = getSpreadsheetRuntime();

    act(() => {
      [
        ["Region", "Units", "Sales"],
        ["East", "2", "20"],
        ["West", "3", "30"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => {
          setCellInput(rowIndex, colIndex, value);
        });
      });
      setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
      const created = createAutomaticPivot();
      if (!created.ok) throw new Error("Expected PivotTable creation");
      const region = runtime.engine.getPivotTableResultState(created.pivotTable.id)?.region;
      if (!region) throw new Error("Expected a generated PivotTable region");
      setActiveCell({
        row: region.range.start.row + 1,
        col: region.range.start.col + 1,
      });
    });

    const insertDialog = runtime.session.structural.getInsertCellsDialogReadModel();
    const deleteDialog = runtime.session.structural.getDeleteCellsDialogReadModel();
    expect(insertDialog.enabled).toBe(false);
    expect(deleteDialog.enabled).toBe(false);
    expect(insertDialog.options.every((option) => !option.enabled)).toBe(true);
    expect(deleteDialog.options.every((option) => !option.enabled)).toBe(true);

    const cellsMenu = openAppSubmenu(container, "Insert", "Cells");
    expect((within(cellsMenu).getByRole("menuitem", {
      name: "Insert cells…",
    }) as HTMLButtonElement).disabled).toBe(true);
    const deleteMenu = openAppSubmenu(container, "Edit", "Delete");
    expect((within(deleteMenu).getByRole("menuitem", {
      name: "Delete cells…",
    }) as HTMLButtonElement).disabled).toBe(true);

    fireEvent.keyDown(document, { key: "Escape" });
    fireEvent.keyDown(document, { key: "/", altKey: true });
    const finder = within(document.body).getByRole("dialog", { name: "Command finder" });
    const finderInput = within(finder).getByTestId("command-finder-input");
    await user.type(finderInput, "insert cells");
    expect((within(finder).getByRole("option", {
      name: /^Insert cells…/,
    }) as HTMLButtonElement).disabled).toBe(true);
    await user.clear(finderInput);
    await user.type(finderInput, "delete cells");
    expect((within(finder).getByRole("option", {
      name: /^Delete cells…/,
    }) as HTMLButtonElement).disabled).toBe(true);
  });

  it("opens and applies a literal-list data validation rule from the Data menu", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    const dataMenu = within(container).getByRole("menu", { name: "Data" });
    const validationCommand = within(dataMenu).getByRole("menuitem", {
      name: "Data validation",
    });
    expect(validationCommand.getAttribute("data-command-id")).toBe("data-validation");
    await user.click(validationCommand);

    const dialog = within(container).getByRole("dialog", { name: "Data validation" });
    await user.type(within(dialog).getByTestId("data-validation-values-input"), "North\nSouth");
    await user.type(within(dialog).getByTestId("data-validation-error-message"), "Pick a region");
    await user.click(within(dialog).getByRole("button", { name: "Apply" }));

    const { engine, session } = getSpreadsheetRuntime();
    expect(engine.getDataValidationRules(session.getState().activeSheetId)).toMatchObject([
      {
        condition: { kind: "list", values: ["North", "South"] },
        errorMessage: { message: "Pick a region" },
        invalidBehavior: "reject",
      },
    ]);
    expect(within(container).queryByRole("dialog", { name: "Data validation" })).toBeNull();
  });

  it("previews and applies Text to Columns with destination and overwrite validation", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const { session } = getSpreadsheetRuntime();
    const sheetId = session.getState().activeSheetId;

    act(() => {
      setCellInput(0, 0, 'Tea,"Rabat, Morocco",12');
      setCellInput(1, 0, "Coffee,Casablanca,8");
      setCellInput(2, 4, "keep");
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
    });

    const toolbarCommand = within(container).getByTitle("Text to Columns");
    expect(toolbarCommand.getAttribute("data-command-id")).toBe("text-to-columns");
    expect((toolbarCommand as HTMLButtonElement).disabled).toBe(false);

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    const dataMenu = within(container).getByRole("menu", { name: "Data" });
    const menuCommand = within(dataMenu).getByRole("menuitem", { name: "Text to Columns" });
    expect(menuCommand.getAttribute("data-command-id")).toBe("text-to-columns");
    await user.click(menuCommand);

    const dialog = within(document.body).getByRole("dialog", { name: "Text to Columns" });
    expect(within(dialog).getByTestId("text-to-columns-preview").textContent)
      .toContain("Rabat, Morocco");
    expect(within(dialog).getByTestId("text-to-columns-output-range").textContent)
      .toContain("Sheet1!A1:C2");

    const anchor = within(dialog).getByTestId(
      "text-to-columns-destination-anchor",
    ) as HTMLInputElement;
    await user.clear(anchor);
    await user.type(anchor, "D3");
    await waitFor(() => {
      expect(within(dialog).getByTestId("text-to-columns-output-range").textContent)
        .toContain("Sheet1!D3:F4");
    });

    const apply = within(dialog).getByTestId("text-to-columns-apply") as HTMLButtonElement;
    const overwrite = await within(dialog).findByRole("checkbox");
    expect(apply.disabled).toBe(true);
    expect(overwrite.closest("label")?.textContent).toContain("Occupied destination cells: 1");
    await user.click(overwrite);
    expect(apply.disabled).toBe(false);
    await user.click(apply);

    await waitFor(() => {
      expect(within(document.body).queryByRole("dialog", { name: "Text to Columns" })).toBeNull();
      expect(getCellData(sheetId, 0, 0)?.input).toBe('Tea,"Rabat, Morocco",12');
      expect(getCellData(sheetId, 2, 3)?.input).toBe("Tea");
      expect(getCellData(sheetId, 2, 4)?.input).toBe("Rabat, Morocco");
      expect(getCellData(sheetId, 2, 5)?.input).toBe("12");
      expect(session.getState().selection.ranges[0]).toEqual({
        start: { row: 2, col: 3 },
        end: { row: 3, col: 5 },
      });
    });

    act(() => undo());
    expect(getCellData(sheetId, 2, 3)).toBeUndefined();
    expect(getCellData(sheetId, 2, 4)?.input).toBe("keep");
    act(() => redo());
    expect(getCellData(sheetId, 2, 4)?.input).toBe("Rabat, Morocco");

    act(() => setSelection({ row: 0, col: 0 }, { row: 1, col: 0 }));
    fireEvent.keyDown(document, { key: "/", altKey: true });
    const finder = within(document.body).getByRole("dialog", { name: "Command finder" });
    await user.type(within(finder).getByTestId("command-finder-input"), "text to columns");
    const finderCommand = within(finder).getByRole("option", { name: /^Text to Columns/ });
    expect(finderCommand.getAttribute("data-command-id")).toBe("text-to-columns");
    await user.click(finderCommand);
    expect(within(document.body).getByRole("dialog", { name: "Text to Columns" })).toBeTruthy();
    await user.click(within(document.body).getByRole("button", { name: "Cancel" }));
    await waitFor(() => {
      expect(within(document.body).getByTestId("grid-root")).toBe(document.activeElement);
    });
  });

  it("configures a checkbox validation rule and toggles it with click, Space, and undo", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", { name: "Data validation" }));
    const dialog = within(container).getByRole("dialog", { name: "Data validation" });
    await user.selectOptions(within(dialog).getByTestId("data-validation-source-kind"), "checkbox");
    await user.click(within(dialog).getByRole("button", { name: "Apply" }));

    const { engine, session } = getSpreadsheetRuntime();
    const sheetId = session.getState().activeSheetId;
    expect(engine.getDataValidationRule(sheetId, { row: 0, col: 0 })).toMatchObject({
      condition: { kind: "boolean" },
      presentation: { kind: "checkbox" },
    });

    let checkbox = within(container).getByRole("checkbox", { name: "Checkbox: Unchecked (blank value)" });
    expect(checkbox.getAttribute("aria-checked")).toBe("false");
    fireEvent.click(checkbox);
    await waitFor(() => {
      expect(getCellData(sheetId, 0, 0)?.input).toBe("TRUE");
      expect(within(container).getByRole("checkbox", { name: "Checkbox: Checked" })
        .getAttribute("aria-checked")).toBe("true");
    });

    act(() => undo());
    await waitFor(() => expect(getCellData(sheetId, 0, 0)?.input ?? "").toBe(""));
    act(() => redo());
    await waitFor(() => expect(getCellData(sheetId, 0, 0)?.input).toBe("TRUE"));

    checkbox = within(container).getByRole("checkbox", { name: "Checkbox: Checked" });
    fireEvent.click(checkbox);
    checkbox.focus();
    await user.keyboard(" ");
    await waitFor(() => expect(getCellData(sheetId, 0, 0)?.input).toBe("TRUE"));
    act(() => undo());
    await waitFor(() => expect(getCellData(sheetId, 0, 0)?.input).toBe("FALSE"));

    act(() => setDisplayLanguage("fr"));
    await waitFor(() => {
      expect(within(container).getByRole("checkbox", { name: "Case à cocher: Décochée" }))
        .toBeTruthy();
    });

    act(() => {
      session.dataValidation.applyCheckboxRule({
        ranges: [{ start: { row: 2, col: 0 }, end: { row: 2, col: 0 } }],
        allowBlank: true,
      });
      session.selection.setActiveCell({ row: 0, col: 0 });
    });
    const inactiveCheckbox = within(container).getByTestId("data-validation-checkbox-2-0");
    fireEvent.click(inactiveCheckbox);
    await waitFor(() => {
      expect(session.getState().selection.activeCell).toEqual({ row: 2, col: 0 });
      expect(getCellData(sheetId, 2, 0)?.input).toBe("TRUE");
    });

    act(() => {
      session.editor.startEditing("maybe");
      expect(session.editor.commitEdit()).toBe(false);
    });
    await waitFor(() => {
      expect(within(container).getByTestId("cell-editor-validation-error").textContent)
        .toContain("Saisissez TRUE ou FALSE.");
    });
    act(() => setDisplayLanguage("en"));
  });

  it("keeps an authored boolean validation message verbatim across localization", async () => {
    const { container } = render(<Spreadsheet />);
    const { engine, session } = getSpreadsheetRuntime();
    const sheetId = session.getState().activeSheetId;

    act(() => {
      engine.addBooleanDataValidationRule(sheetId, {
        ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
        errorMessage: { message: "Enter TRUE or FALSE." },
      });
      setDisplayLanguage("fr");
      session.editor.startEditing("maybe");
      expect(session.editor.commitEdit()).toBe(false);
    });

    await waitFor(() => {
      expect(within(container).getByTestId("cell-editor-validation-error").textContent)
        .toContain("Enter TRUE or FALSE.");
      expect(within(container).getByTestId("cell-editor-validation-error").textContent)
        .not.toContain("Saisissez TRUE ou FALSE.");
    });
    act(() => setDisplayLanguage("en"));
  });

  it("configures locale-aware decimal validation and enforces editor, formula-bar, and values-only paste writes", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setSettings({
        locale: "fr-FR",
        decimalSeparator: ",",
        thousandsSeparator: " ",
      });
      setSelection({ row: 0, col: 0 }, { row: 3, col: 0 });
    });
    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", { name: "Data validation" }));
    const dialog = within(container).getByRole("dialog", { name: "Data validation" });
    await user.selectOptions(within(dialog).getByTestId("data-validation-source-kind"), "decimal");
    await user.selectOptions(within(dialog).getByTestId("data-validation-numeric-operator"), "between");
    const operand = within(dialog).getByTestId("data-validation-numeric-operand") as HTMLInputElement;
    const operand2 = within(dialog).getByTestId("data-validation-numeric-operand-2") as HTMLInputElement;
    await user.clear(operand);
    await user.type(operand, "1,5");
    await user.clear(operand2);
    await user.type(operand2, "2,5");
    await user.click(within(dialog).getByRole("button", { name: "Apply" }));

    const { engine, session } = getSpreadsheetRuntime();
    const sheetId = session.getState().activeSheetId;
    expect(engine.getDataValidationRule(sheetId, { row: 0, col: 0 })?.condition).toEqual({
      kind: "number",
      mode: "decimal",
      operator: "between",
      operand: { kind: "literal", value: 1.5 },
      operand2: { kind: "literal", value: 2.5 },
    });

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", { name: "Data validation" }));
    const reopened = within(container).getByRole("dialog", { name: "Data validation" });
    expect((within(reopened).getByTestId("data-validation-numeric-operand") as HTMLInputElement).value)
      .toBe("1,5");
    expect((within(reopened).getByTestId("data-validation-numeric-operand-2") as HTMLInputElement).value)
      .toBe("2,5");
    await user.click(within(reopened).getByRole("button", { name: "Cancel" }));

    const grid = getGrid(container);
    grid.focus();
    await user.keyboard("3,5{Enter}");
    await waitFor(() => {
      expect(within(grid).getByLabelText("Cell editor")).toBeTruthy();
      expect(within(container).getByTestId("cell-editor-validation-error").textContent)
        .toContain("Enter a number that meets the validation rule.");
    });
    let editor = within(grid).getByLabelText("Cell editor") as HTMLTextAreaElement;
    await user.clear(editor);
    await user.type(editor, "2");
    await user.keyboard("{Enter}");
    expect(getCellData(sheetId, 0, 0)?.input).toBe("2");

    act(() => setActiveCell({ row: 1, col: 0 }));
    const formulaBar = getFormulaBarInput(container);
    await user.click(formulaBar);
    await user.type(formulaBar, "=1+1");
    await user.keyboard("{Enter}");
    expect(getCellData(sheetId, 1, 0)?.input).toBe("=1+1");

    act(() => setActiveCell({ row: 2, col: 0 }));
    await user.click(formulaBar);
    await user.type(formulaBar, "=1/2");
    await user.keyboard("{Enter}");
    await waitFor(() => {
      expect(getSpreadsheetStoreDebugSnapshot().editingCell).toEqual({ row: 2, col: 0 });
      expect(within(container).getByTestId("cell-editor-validation-error").textContent)
        .toContain("Enter a number that meets the validation rule.");
    });
    act(() => {
      session.editor.cancelEdit();
      setCellInput(0, 1, "3");
      setSelection({ row: 0, col: 1 }, { row: 0, col: 1 });
      copyClipboard();
      setActiveCell({ row: 3, col: 0 });
    });
    await user.click(within(container).getByTitle("Paste special"));
    await user.click(within(container).getByRole("menuitem", { name: "Values" }));
    expect(getCellData(sheetId, 3, 0)).toBeUndefined();

    act(() => {
      setDisplayLanguage("fr");
      session.editor.startEditing("3,5");
      expect(session.editor.commitEdit()).toBe(false);
    });
    await waitFor(() => {
      expect(within(container).getByTestId("cell-editor-validation-error").textContent)
        .toContain("Saisissez un nombre qui respecte la règle de validation.");
    });
    act(() => setDisplayLanguage("en"));
  });

  it("authors formula-backed numeric validation operands from the dialog", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    act(() => setSelection({ row: 0, col: 0 }, { row: 1, col: 0 }));

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", { name: "Data validation" }));
    const dialog = within(container).getByRole("dialog", { name: "Data validation" });
    await user.selectOptions(within(dialog).getByTestId("data-validation-source-kind"), "decimal");
    await user.click(within(dialog).getByTestId("data-validation-numeric-operand-pick"));
    expect(within(dialog).getByTestId("data-validation-numeric-operand").getAttribute("data-picking"))
      .toBe("true");
    act(() => setSelection({ row: 0, col: 1 }, { row: 0, col: 1 }));
    fireEvent.mouseUp(document.body);
    expect(within(dialog).getByTestId("data-validation-numeric-operand").getAttribute("data-picking"))
      .toBe("true");
    await user.click(within(dialog).getByTestId("data-validation-numeric-operand-done"));
    await waitFor(() => {
      expect((within(dialog).getByTestId("data-validation-numeric-operand") as HTMLInputElement).value)
        .toBe("=B1");
      expect(within(dialog).getByTestId("data-validation-numeric-operand").getAttribute("data-picking"))
        .toBe("false");
      expect(getSpreadsheetStoreDebugSnapshot().selection.activeCell).toEqual({ row: 0, col: 0 });
    });
    const operand = within(dialog).getByTestId("data-validation-numeric-operand") as HTMLInputElement;
    await user.type(operand, "*2");
    await user.click(within(dialog).getByRole("button", { name: "Apply" }));

    const { engine, session } = getSpreadsheetRuntime();
    const sheetId = session.getState().activeSheetId;
    expect(engine.getDataValidationRule(sheetId, { row: 1, col: 0 })?.condition)
      .toMatchObject({
        operand: { kind: "formula", formula: "=B1*2" },
        formulaAnchor: { row: 0, col: 0 },
      });

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", { name: "Data validation" }));
    expect((within(container).getByTestId("data-validation-numeric-operand") as HTMLInputElement).value)
      .toBe("=B1*2");
  });

  it("configures and enforces custom-formula validation across app write paths", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    act(() => setSelection({ row: 0, col: 0 }, { row: 3, col: 0 }));

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", { name: "Data validation" }));
    let dialog = within(container).getByRole("dialog", { name: "Data validation" });
    await user.selectOptions(
      within(dialog).getByTestId("data-validation-source-kind"),
      "customFormula",
    );
    expect(within(dialog).getByText("Formula")).toBeTruthy();
    expect(within(dialog).getByTestId("data-validation-custom-formula").getAttribute("data-formula-only"))
      .toBe("true");
    await user.click(within(dialog).getByTestId("data-validation-custom-formula-pick"));
    act(() => setSelection({ row: 0, col: 1 }, { row: 0, col: 1 }));
    fireEvent.mouseUp(document.body);
    expect(within(dialog).getByTestId("data-validation-custom-formula").getAttribute("data-picking"))
      .toBe("true");
    await user.click(within(dialog).getByTestId("data-validation-custom-formula-done"));
    await waitFor(() => {
      expect((within(dialog).getByTestId("data-validation-custom-formula") as HTMLInputElement).value)
        .toBe("=B1");
      expect(getSpreadsheetStoreDebugSnapshot().selection.activeCell).toEqual({ row: 0, col: 0 });
    });
    const formula = within(dialog).getByTestId("data-validation-custom-formula") as HTMLInputElement;
    await user.clear(formula);
    await user.type(formula, "=AND(A1>0,A1<10)");
    await user.click(within(dialog).getByTestId("data-validation-allow-blank"));
    await user.click(within(dialog).getByRole("button", { name: "Apply" }));

    const { engine, session } = getSpreadsheetRuntime();
    const sheetId = session.getState().activeSheetId;
    expect(engine.getDataValidationRule(sheetId, { row: 3, col: 0 })?.condition)
      .toEqual({
        kind: "customFormula",
        formula: "=AND(A1>0,A1<10)",
        formulaAnchor: { row: 0, col: 0 },
      });

    act(() => {
      session.editor.startEditing("11");
      expect(session.editor.commitEdit()).toBe(false);
    });
    await waitFor(() => {
      expect(within(container).getByTestId("cell-editor-validation-error").textContent)
        .toContain("Enter a value that satisfies the custom formula.");
    });
    act(() => {
      session.editor.setEditValue("5");
      expect(session.editor.commitEdit()).toBe(true);
      setActiveCell({ row: 1, col: 0 });
    });

    const formulaBar = getFormulaBarInput(container);
    await user.click(formulaBar);
    await user.type(formulaBar, "0");
    await user.keyboard("{Enter}");
    await waitFor(() => {
      expect(getSpreadsheetStoreDebugSnapshot().editingCell).toEqual({ row: 1, col: 0 });
      expect(within(container).getByTestId("cell-editor-validation-error").textContent)
        .toContain("Enter a value that satisfies the custom formula.");
    });
    act(() => session.editor.cancelEdit());

    act(() => setActiveCell({ row: 2, col: 0 }));
    expect(session.clipboard.pasteText("-1")).toMatchObject({
      ok: false,
      error: { code: "dataValidation", messageCode: "customFormulaError" },
    });
    act(() => setActiveCell({ row: 0, col: 0 }));
    expect(session.toolbar.clearSelection()).toMatchObject({
      ok: false,
      error: { code: "dataValidation", messageCode: "customFormulaError" },
    });
    expect(getCellData(sheetId, 0, 0)?.input).toBe("5");

    act(() => setDisplayLanguage("fr"));
    await waitFor(() => {
      expect(within(container).getByRole("menuitem", { name: "Données" })).toBeTruthy();
    });
    act(() => {
      session.selection.setActiveCell({ row: 3, col: 0 });
      session.editor.startEditing("10");
      expect(session.editor.commitEdit()).toBe(false);
    });
    await waitFor(() => {
      expect(within(container).getByTestId("cell-editor-validation-error").textContent)
        .toContain("Saisissez une valeur qui respecte la formule personnalisée.");
    });
    act(() => session.editor.cancelEdit());

    await user.click(within(container).getByRole("menuitem", { name: "Données" }));
    await user.click(within(container).getByRole("menuitem", { name: "Validation des données" }));
    dialog = within(container).getByRole("dialog", { name: "Validation des données" });
    expect((within(dialog).getByTestId("data-validation-custom-formula") as HTMLInputElement).value)
      .toBe("=AND(A1>0,A1<10)");
    expect(within(dialog).getByRole("option", { name: "Formule personnalisée" })).toBeTruthy();
    await user.click(within(dialog).getByRole("button", { name: "Annuler" }));
    act(() => setDisplayLanguage("en"));
  });

  it("configures text-length validation in English and French and validates calculated text", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    act(() => setSelection({ row: 0, col: 0 }, { row: 0, col: 0 }));

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", { name: "Data validation" }));
    let dialog = within(container).getByRole("dialog", { name: "Data validation" });
    await user.selectOptions(within(dialog).getByTestId("data-validation-source-kind"), "textLength");
    expect(within(dialog).getByText("Minimum length")).toBeTruthy();
    const operand = within(dialog).getByTestId("data-validation-numeric-operand") as HTMLInputElement;
    const operand2 = within(dialog).getByTestId("data-validation-numeric-operand-2") as HTMLInputElement;
    await user.clear(operand);
    await user.type(operand, "2");
    await user.clear(operand2);
    await user.type(operand2, "4");
    await user.click(within(dialog).getByRole("button", { name: "Apply" }));

    const { engine, session } = getSpreadsheetRuntime();
    const sheetId = session.getState().activeSheetId;
    expect(engine.getDataValidationRule(sheetId, { row: 0, col: 0 })?.condition).toMatchObject({
      kind: "number",
      mode: "textLength",
      operator: "between",
      operand: { kind: "literal", value: 2 },
      operand2: { kind: "literal", value: 4 },
    });

    act(() => {
      session.editor.startEditing('="abc"');
      expect(session.editor.commitEdit()).toBe(true);
    });
    expect(getCellData(sheetId, 0, 0)?.input).toBe('="abc"');
    act(() => {
      session.editor.startEditing('="a"');
      expect(session.editor.commitEdit()).toBe(false);
    });
    await waitFor(() => {
      expect(within(container).getByTestId("cell-editor-validation-error").textContent)
        .toContain("Enter text with a valid length.");
    });

    act(() => setDisplayLanguage("fr"));
    await waitFor(() => {
      expect(within(container).getByTestId("cell-editor-validation-error").textContent)
        .toContain("Saisissez un texte dont la longueur respecte la règle de validation.");
    });

    act(() => session.editor.cancelEdit());
    await user.click(within(container).getByRole("menuitem", { name: "Données" }));
    await user.click(within(container).getByRole("menuitem", { name: "Validation des données" }));
    dialog = within(container).getByRole("dialog", { name: "Validation des données" });
    expect(within(dialog).getByText("Longueur minimale")).toBeTruthy();
    expect((within(dialog).getByTestId("data-validation-numeric-operand") as HTMLInputElement).value)
      .toBe("2");
    await user.click(within(dialog).getByRole("button", { name: "Annuler" }));
    act(() => setDisplayLanguage("en"));
  });

  it("configures and reopens date and time validation operands", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    act(() => setSelection({ row: 0, col: 0 }, { row: 0, col: 0 }));

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", { name: "Data validation" }));
    let dialog = within(container).getByRole("dialog", { name: "Data validation" });
    await user.selectOptions(within(dialog).getByTestId("data-validation-source-kind"), "date");
    expect(within(dialog).getByText("Start date")).toBeTruthy();
    let operand = within(dialog).getByTestId("data-validation-numeric-operand") as HTMLInputElement;
    let operand2 = within(dialog).getByTestId("data-validation-numeric-operand-2") as HTMLInputElement;
    await user.clear(operand);
    await user.type(operand, "2026-08-01");
    await user.clear(operand2);
    await user.type(operand2, "2026-08-31");
    await user.click(within(dialog).getByRole("button", { name: "Apply" }));

    const { engine, session } = getSpreadsheetRuntime();
    const sheetId = session.getState().activeSheetId;
    expect(engine.getDataValidationRule(sheetId, { row: 0, col: 0 })?.condition)
      .toMatchObject({ kind: "number", mode: "date", operator: "between" });

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", { name: "Data validation" }));
    dialog = within(container).getByRole("dialog", { name: "Data validation" });
    expect((within(dialog).getByTestId("data-validation-numeric-operand") as HTMLInputElement).value)
      .toBe("8/1/2026");
    expect((within(dialog).getByTestId("data-validation-numeric-operand-2") as HTMLInputElement).value)
      .toBe("8/31/2026");
    await user.click(within(dialog).getByRole("button", { name: "Cancel" }));

    act(() => setActiveCell({ row: 1, col: 0 }));
    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", { name: "Data validation" }));
    dialog = within(container).getByRole("dialog", { name: "Data validation" });
    await user.selectOptions(within(dialog).getByTestId("data-validation-source-kind"), "time");
    expect(within(dialog).getByText("Start time")).toBeTruthy();
    operand = within(dialog).getByTestId("data-validation-numeric-operand") as HTMLInputElement;
    operand2 = within(dialog).getByTestId("data-validation-numeric-operand-2") as HTMLInputElement;
    await user.clear(operand);
    await user.type(operand, "09:00:00");
    await user.clear(operand2);
    await user.type(operand2, "17:00:00");
    await user.click(within(dialog).getByRole("button", { name: "Apply" }));

    expect(engine.getDataValidationRule(sheetId, { row: 1, col: 0 })?.condition)
      .toMatchObject({ kind: "number", mode: "time", operator: "between" });
  });

  it("seeds missing second operands from an existing temporal rule's mode", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const { engine, session } = getSpreadsheetRuntime();
    const sheetId = session.getState().activeSheetId;
    act(() => {
      engine.addNumericDataValidationRule(sheetId, {
        ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
        mode: "date",
        operator: "equal",
        operand: "2026-08-01",
      });
      setActiveCell({ row: 0, col: 0 });
    });

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", { name: "Data validation" }));
    let dialog = within(container).getByRole("dialog", { name: "Data validation" });
    await user.selectOptions(
      within(dialog).getByTestId("data-validation-numeric-operator"),
      "between",
    );
    expect((within(dialog).getByTestId("data-validation-numeric-operand-2") as HTMLInputElement).value)
      .toBe("9999-12-31");
    await user.click(within(dialog).getByRole("button", { name: "Apply" }));
    expect(engine.getDataValidationRule(sheetId, { row: 0, col: 0 })?.condition)
      .toMatchObject({
        mode: "date",
        operator: "between",
        operand2: { kind: "literal", value: 2_958_465 },
      });

    act(() => {
      engine.addNumericDataValidationRule(sheetId, {
        ranges: [{ start: { row: 1, col: 0 }, end: { row: 1, col: 0 } }],
        mode: "time",
        operator: "lessThan",
        operand: "17:00:00",
      });
      setActiveCell({ row: 1, col: 0 });
    });
    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", { name: "Data validation" }));
    dialog = within(container).getByRole("dialog", { name: "Data validation" });
    await user.selectOptions(
      within(dialog).getByTestId("data-validation-numeric-operator"),
      "between",
    );
    expect((within(dialog).getByTestId("data-validation-numeric-operand-2") as HTMLInputElement).value)
      .toBe("23:59:59");
    await user.click(within(dialog).getByRole("button", { name: "Apply" }));
    const timeCondition = engine.getDataValidationRule(sheetId, { row: 1, col: 0 })?.condition;
    expect(timeCondition).toMatchObject({ mode: "time", operator: "between" });
    expect(timeCondition?.kind === "number" && timeCondition.operand2?.kind === "literal"
      ? timeCondition.operand2.value
      : null).toBeCloseTo(86_399 / 86_400);
  });

  it("configures range and named-range validation sources from the dialog", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const targetSheetId = getSpreadsheetRuntime().session.getState().activeSheetId;
    let sourceSheetId = "";

    act(() => {
      setCellInput(0, 4, "Open");
      setCellInput(1, 4, "Closed");
      addSheet();
      sourceSheetId = getSpreadsheetRuntime().session.getState().activeSheetId;
      setCellInput(0, 4, "Open");
      setCellInput(1, 4, "Closed");
      setActiveSheet(targetSheetId);
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });
    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", { name: "Data validation" }));
    let dialog = within(container).getByRole("dialog", { name: "Data validation" });
    await user.selectOptions(within(dialog).getByTestId("data-validation-source-kind"), "range");
    await user.click(within(dialog).getByTestId("data-validation-source-range-pick"));
    expect(within(container).getByTestId("data-validation-source-range").getAttribute("data-picking"))
      .toBe("true");
    act(() => {
      setActiveSheet(sourceSheetId);
      setSelection({ row: 0, col: 4 }, { row: 1, col: 4 });
    });
    fireEvent.mouseUp(document.body);
    expect(within(container).getByTestId("data-validation-source-range").getAttribute("data-picking"))
      .toBe("true");
    expect(getSpreadsheetRuntime().session.getState().activeSheetId).toBe(sourceSheetId);
    await user.click(within(dialog).getByTestId("data-validation-source-range-done"));
    await waitFor(() => {
      expect((within(container).getByTestId("data-validation-source-range") as HTMLInputElement).value)
        .toBe("E1:E2");
      expect(within(container).getByTestId("data-validation-source-range").getAttribute("data-picking"))
        .toBe("false");
      expect(getSpreadsheetRuntime().session.getState().activeSheetId).toBe(targetSheetId);
      expect(getSpreadsheetStoreDebugSnapshot().selection.activeCell)
        .toEqual({ row: 0, col: 0 });
    });
    await user.click(within(dialog).getByRole("button", { name: "Apply" }));

    const { engine, session } = getSpreadsheetRuntime();
    expect(getListCondition(engine.getDataValidationRule(session.getState().activeSheetId, { row: 0, col: 0 })).source)
      .toMatchObject({
        kind: "range",
        sheetId: sourceSheetId,
        range: { start: { row: 0, col: 4 }, end: { row: 1, col: 4 } },
      });

    act(() => {
      setSelection({ row: 0, col: 4 }, { row: 1, col: 4 });
    });
    expect(defineNamedRange("Statuses")).toBe(true);
    act(() => {
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });
    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", { name: "Data validation" }));
    dialog = within(container).getByRole("dialog", { name: "Data validation" });
    await user.selectOptions(within(dialog).getByTestId("data-validation-source-kind"), "namedRange");
    await user.selectOptions(within(dialog).getByTestId("data-validation-source-named-range"), "Statuses");
    await user.click(within(dialog).getByRole("button", { name: "Apply" }));
    expect(getListCondition(engine.getDataValidationRule(session.getState().activeSheetId, { row: 0, col: 0 })).source)
      .toEqual({ kind: "namedRange", name: "Statuses" });
  });

  it("localizes a broken validation source in the dialog", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const { engine, session } = getSpreadsheetRuntime();
    const sheetId = session.getState().activeSheetId;

    act(() => {
      setCellInput(0, 4, "Open");
      setCellInput(1, 4, "Closed");
      engine.addListDataValidationRule(sheetId, {
        ranges: [{ start: { row: 5, col: 0 }, end: { row: 5, col: 0 } }],
        source: {
          kind: "range",
          sheetId,
          range: { start: { row: 0, col: 4 }, end: { row: 1, col: 4 } },
        },
      });
      engine.deleteRows(sheetId, 0, 2);
      setSelection({ row: 3, col: 0 }, { row: 3, col: 0 });
    });

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    await user.click(within(container).getByRole("menuitem", { name: "Data validation" }));
    const dialog = within(container).getByRole("dialog", { name: "Data validation" });
    expect(dialog.textContent).toContain("The validation source range was deleted.");

    act(() => setDisplayLanguage("fr"));
    await waitFor(() => {
      expect(dialog.textContent).toContain("La plage source de validation a été supprimée.");
      expect(dialog.textContent).not.toContain("The validation source range was deleted.");
    });
  });

  it("localizes broken validation-source feedback for rejected edits and clears", async () => {
    const { container } = render(<Spreadsheet />);
    const { engine, session } = getSpreadsheetRuntime();
    const targetSheetId = session.getState().activeSheetId;
    const sourceSheetId = engine.addSheet();

    act(() => {
      engine.setCellInput(targetSheetId, 0, 0, "Open");
      engine.setCellInput(sourceSheetId, 0, 0, "Open");
      engine.setCellInput(sourceSheetId, 1, 0, "Closed");
      engine.addListDataValidationRule(targetSheetId, {
        ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
        allowBlank: false,
        source: {
          kind: "range",
          sheetId: sourceSheetId,
          range: { start: { row: 0, col: 0 }, end: { row: 1, col: 0 } },
        },
      });
      engine.deleteRows(sourceSheetId, 0, 2);
      session.selection.setActiveCell({ row: 0, col: 0 });
      session.editor.startEditing("Open");
    });

    act(() => {
      expect(session.editor.commitEdit()).toBe(false);
    });
    expect(within(container).getByTestId("cell-editor-validation-error").textContent)
      .toContain("The validation source range was deleted.");

    act(() => setDisplayLanguage("fr"));
    await waitFor(() => {
      expect(within(container).getByTestId("cell-editor-validation-error").textContent)
        .toContain("La plage source de validation a été supprimée.");
    });

    act(() => {
      session.editor.cancelEdit();
      expect(session.toolbar.clearSelection().ok).toBe(false);
    });
    await waitFor(() => {
      expect(within(container).getByTestId("data-validation-feedback-message").textContent)
        .toContain("La plage source de validation a été supprimée.");
    });
  });

  it("shares command identities and execution between menus and the command finder", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    const zoomMenu = openAppSubmenu(container, "View", "Zoom");
    const menuZoomIn = within(zoomMenu).getByRole("menuitem", { name: "Zoom in" });
    expect(menuZoomIn.getAttribute("data-command-id")).toBe("zoom-in");
    await user.click(menuZoomIn);
    expect(within(container).getByRole("button", { name: "Reset zoom to 100%" }).textContent)
      .toBe("110%");

    fireEvent.keyDown(document, { key: "/", altKey: true });
    const finder = within(document.body).getByRole("dialog", { name: "Command finder" });
    await user.type(within(finder).getByTestId("command-finder-input"), "zoom in");
    const finderZoomIn = within(finder).getByRole("option", { name: /Zoom in/ });
    expect(finderZoomIn.getAttribute("data-command-id")).toBe("zoom-in");
    await user.click(finderZoomIn);
    expect(within(container).getByRole("button", { name: "Reset zoom to 100%" }).textContent)
      .toBe("120%");
  });

  it("toggles localized worksheet gridlines from the View menu and toolbar", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const toolbarButton = within(container).getByRole("button", { name: "Gridlines" });

    expect(toolbarButton.getAttribute("data-command-id")).toBe("view-gridlines");
    expect(toolbarButton.getAttribute("aria-pressed")).toBe("true");
    let showMenu = openAppSubmenu(container, "View", "Show");
    let gridlines = within(showMenu).getByRole("menuitemcheckbox", { name: "Gridlines" });
    expect(gridlines.getAttribute("aria-checked")).toBe("true");
    expect(gridlines.getAttribute("data-command-id")).toBe("view-gridlines");

    await user.click(gridlines);
    await waitFor(() => {
      expect(getActiveSheet().showGridlines).toBe(false);
      expect(toolbarButton.getAttribute("aria-pressed")).toBe("false");
    });

    showMenu = openAppSubmenu(container, "View", "Show");
    gridlines = within(showMenu).getByRole("menuitemcheckbox", { name: "Gridlines" });
    expect(gridlines.getAttribute("aria-checked")).toBe("false");
    await user.keyboard("{Escape}");

    act(() => getSpreadsheetRuntime().session.editor.startEditing());
    expect((toolbarButton as HTMLButtonElement).disabled).toBe(true);
    showMenu = openAppSubmenu(container, "View", "Show");
    expect((within(showMenu).getByRole(
      "menuitemcheckbox",
      { name: "Gridlines" },
    ) as HTMLButtonElement).disabled).toBe(true);
    await user.keyboard("{Escape}");
    act(() => getSpreadsheetRuntime().session.editor.cancelEdit());

    act(() => setDisplayLanguage("fr"));
    await waitFor(() => {
      expect((within(container).getByRole(
        "button",
        { name: "Quadrillage" },
      ) as HTMLButtonElement).disabled).toBe(false);
    });
    const localizedShowMenu = openAppSubmenu(container, "Affichage", "Afficher");
    expect((within(localizedShowMenu).getByRole(
      "menuitemcheckbox",
      { name: "Quadrillage" },
    ) as HTMLButtonElement).disabled).toBe(false);
  });

  it("selects localized page-layout modes without changing workbook or edit state", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const runtime = getSpreadsheetRuntime();
    const sheetId = runtime.session.getState().activeSheetId;

    act(() => {
      setCellInput(0, 0, "page-view-preserved");
      setCellInput(19, 9, "extent");
      setActiveCell({ row: 0, col: 0 });
      runtime.engine.setWorksheetPrintSettings(sheetId, {
        manualColumnBreaks: [3],
        manualRowBreaks: [5],
      });
    });
    const selectionBefore = runtime.session.getState().selection;
    const undoDepthBefore = runtime.session.getState().undoStack.length;

    let viewModeMenu = openAppSubmenu(container, "View", "View mode");
    expect(within(viewModeMenu).getAllByRole("menuitemradio")).toHaveLength(3);
    expect(within(viewModeMenu).getByRole("menuitemradio", { name: "Normal" })
      .getAttribute("aria-checked")).toBe("true");
    await user.click(within(viewModeMenu).getByRole("menuitemradio", { name: "Page Layout" }));

    const pageView = within(container).getByTestId("grid-page-view");
    await waitFor(() => expect(pageView.getAttribute("data-page-view-mode")).toBe("page-layout"));
    expect(Number(pageView.getAttribute("data-page-count"))).toBeGreaterThan(1);
    expect(getWorksheetViewMode()).toBe("page-layout");
    expect(JSON.parse(localStorage.getItem("msheet-ui-settings") ?? "null"))
      .toMatchObject({ worksheetViewMode: "page-layout" });
    expect(runtime.session.getState().selection).toEqual(selectionBefore);
    expect(runtime.session.getState().undoStack).toHaveLength(undoDepthBefore);
    expect(getCellData(sheetId, 0, 0)?.input).toBe("page-view-preserved");

    act(() => startEditing("page-view-preserved"));
    const editor = await within(container).findByRole("textbox", { name: "Cell editor" });
    editor.focus();
    viewModeMenu = openAppSubmenu(container, "View", "View mode");
    await user.click(within(viewModeMenu).getByRole(
      "menuitemradio",
      { name: "Page Break Preview" },
    ));
    await waitFor(() => expect(pageView.getAttribute("data-page-view-mode"))
      .toBe("page-break-preview"));
    await waitFor(() => expect(document.activeElement).toBe(editor));
    expect(runtime.session.getState().editingCell).toEqual({ row: 0, col: 0 });
    expect(runtime.session.getState().editValue).toBe("page-view-preserved");
    expect(getCurrentCanvasTextOperations(getGridCanvas(container)).some(
      (operation) => operation.text.startsWith("Page "),
    )).toBe(true);

    act(() => runtime.session.editor.cancelEdit());
    act(() => setDisplayLanguage("fr"));
    const localizedViewModeMenu = openAppSubmenu(container, "Affichage", "Mode d’affichage");
    expect(within(localizedViewModeMenu).getByRole(
      "menuitemradio",
      { name: "Mise en page" },
    ).getAttribute("aria-checked")).toBe("false");
    expect(within(localizedViewModeMenu).getByRole(
      "menuitemradio",
      { name: "Aperçu des sauts de page" },
    ).getAttribute("aria-checked")).toBe("true");
  });

  it("toggles the formula bar from View without changing spreadsheet state", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const grid = within(container).getByTestId("grid-root");
    const runtime = getSpreadsheetRuntime();
    const sheetId = runtime.session.getState().activeSheetId;

    act(() => {
      setCellInput(0, 0, "=1+2");
      setActiveCell({ row: 0, col: 0 });
    });
    await waitFor(() => expect(getFormulaBarInput(container).value).toBe("=1+2"));

    const selectionBefore = runtime.session.getState().selection;
    const undoDepthBefore = runtime.session.getState().undoStack.length;
    let showMenu = openAppSubmenu(container, "View", "Show");
    let formulaBarToggle = within(showMenu).getByRole(
      "menuitemcheckbox",
      { name: "Formula bar" },
    ) as HTMLButtonElement;
    expect(formulaBarToggle.getAttribute("aria-checked")).toBe("true");

    await user.click(formulaBarToggle);
    await waitFor(() => expect(within(container).queryByTestId("formula-bar")).toBeNull());
    await waitFor(() => expect(document.activeElement).toBe(grid));
    expect(getShowFormulaBar()).toBe(false);
    expect(runtime.session.getState().selection).toEqual(selectionBefore);
    expect(runtime.session.getState().undoStack).toHaveLength(undoDepthBefore);
    expect(getCellData(sheetId, 0, 0)?.input).toBe("=1+2");
    expect(JSON.parse(localStorage.getItem("msheet-ui-settings") ?? "null"))
      .toMatchObject({ showFormulaBar: false });
    expect(localStorage.getItem("msheet-data")).toBeNull();

    showMenu = openAppSubmenu(container, "View", "Show");
    formulaBarToggle = within(showMenu).getByRole(
      "menuitemcheckbox",
      { name: "Formula bar" },
    ) as HTMLButtonElement;
    expect(formulaBarToggle.getAttribute("aria-checked")).toBe("false");
    await user.click(formulaBarToggle);
    await waitFor(() => expect(getFormulaBarInput(container).value).toBe("=1+2"));
    expect(getShowFormulaBar()).toBe(true);
    expect(runtime.session.getState().selection).toEqual(selectionBefore);

    act(() => runtime.session.editor.startEditing("=1+2"));
    await waitFor(() => expect(runtime.session.getState().editingCell).not.toBeNull());
    showMenu = openAppSubmenu(container, "View", "Show");
    expect((within(showMenu).getByRole(
      "menuitemcheckbox",
      { name: "Formula bar" },
    ) as HTMLButtonElement).disabled).toBe(true);
    await user.keyboard("{Escape}");
    act(() => runtime.session.editor.cancelEdit());

    act(() => setDisplayLanguage("fr"));
    await waitFor(() => {
      expect(within(container).getByRole("menubar", {
        name: "Menus de l’application",
      })).toBeTruthy();
    });
    const localizedShowMenu = openAppSubmenu(container, "Affichage", "Afficher");
    expect(within(localizedShowMenu).getByRole(
      "menuitemcheckbox",
      { name: "Barre de formule" },
    ).getAttribute("aria-checked")).toBe("true");
  });

  it("toggles worksheet headings from View and updates canvas hit testing", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const grid = within(container).getByTestId("grid-root");
    const runtime = getSpreadsheetRuntime();
    const sheetId = runtime.session.getState().activeSheetId;

    act(() => {
      setCellInput(0, 0, "heading-preserved");
      setActiveCell({ row: 0, col: 0 });
    });
    await waitFor(() => expect(getCellData(sheetId, 0, 0)?.input).toBe("heading-preserved"));
    expect(getCurrentCanvasTextOperations(getColumnHeaderCanvas(container)).length).toBeGreaterThan(0);

    let showMenu = openAppSubmenu(container, "View", "Show");
    let headingsToggle = within(showMenu).getByRole(
      "menuitemcheckbox",
      { name: "Headings" },
    ) as HTMLButtonElement;
    expect(headingsToggle.getAttribute("aria-checked")).toBe("true");

    const selectionBefore = runtime.session.getState().selection;
    const undoDepthBefore = runtime.session.getState().undoStack.length;
    await user.click(headingsToggle);
    await waitFor(() => expect(getShowHeadings()).toBe(false));
    await waitFor(() => expect(getCurrentCanvasTextOperations(getColumnHeaderCanvas(container))).toHaveLength(0));
    await waitFor(() => expect(document.activeElement).toBe(grid));
    expect(runtime.session.getState().selection).toEqual(selectionBefore);
    expect(runtime.session.getState().undoStack).toHaveLength(undoDepthBefore);
    expect(getCellData(sheetId, 0, 0)?.input).toBe("heading-preserved");
    expect(JSON.parse(localStorage.getItem("msheet-ui-settings") ?? "null"))
      .toMatchObject({ showHeadings: false });
    expect(localStorage.getItem("msheet-data")).toBeNull();

    clickCellWithChrome(container, 0, 0, 0, 0);
    await waitFor(() => expect(runtime.session.getState().selection.ranges).toEqual([{
      start: { row: 0, col: 0 },
      end: { row: 0, col: 0 },
    }]));

    showMenu = openAppSubmenu(container, "View", "Show");
    headingsToggle = within(showMenu).getByRole(
      "menuitemcheckbox",
      { name: "Headings" },
    ) as HTMLButtonElement;
    expect(headingsToggle.getAttribute("aria-checked")).toBe("false");
    await user.click(headingsToggle);
    await waitFor(() => expect(getShowHeadings()).toBe(true));
    await waitFor(() => expect(getCurrentCanvasTextOperations(getColumnHeaderCanvas(container)).length).toBeGreaterThan(0));

    act(() => runtime.session.editor.startEditing("heading-preserved"));
    await waitFor(() => expect(runtime.session.getState().editingCell).not.toBeNull());
    showMenu = openAppSubmenu(container, "View", "Show");
    expect((within(showMenu).getByRole(
      "menuitemcheckbox",
      { name: "Headings" },
    ) as HTMLButtonElement).disabled).toBe(true);
    await user.keyboard("{Escape}");
    act(() => runtime.session.editor.cancelEdit());

    act(() => setDisplayLanguage("fr"));
    await waitFor(() => expect(within(container).getByRole("menubar", {
      name: "Menus de l’application",
    })).toBeTruthy());
    const localizedShowMenu = openAppSubmenu(container, "Affichage", "Afficher");
    expect(within(localizedShowMenu).getByRole(
      "menuitemcheckbox",
      { name: "En-têtes" },
    ).getAttribute("aria-checked")).toBe("true");
  });

  it("toggles Show Formulas without changing stored values or selection", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const grid = within(container).getByTestId("grid-root");
    const runtime = getSpreadsheetRuntime();
    const sheetId = runtime.session.getState().activeSheetId;
    const surface = createCanvasOperationView(getGridCanvas(container), "surface");

    act(() => {
      setCellInput(0, 0, "=1+2");
      setActiveCell({ row: 0, col: 0 });
    });
    await waitFor(() => {
      expect(getCellData(sheetId, 0, 0)?.input).toBe("=1+2");
      expect(unwrapCellValue(getCellData(sheetId, 0, 0)?.value ?? null)).toBe(3);
      expect(findLastCanvasTextOperation(surface, "3")).toBeTruthy();
    });

    const selectionBefore = runtime.session.getState().selection;
    const undoDepthBefore = runtime.session.getState().undoStack.length;
    let showMenu = openAppSubmenu(container, "View", "Show");
    let formulasToggle = within(showMenu).getByRole(
      "menuitemcheckbox",
      { name: "Show formulas" },
    ) as HTMLButtonElement;
    expect(formulasToggle.getAttribute("aria-checked")).toBe("false");

    await user.click(formulasToggle);
    await waitFor(() => expect(getShowFormulas()).toBe(true));
    await waitFor(() => expect(findLastCanvasTextOperation(surface, "=1+2")).toBeTruthy());
    await waitFor(() => expect(document.activeElement).toBe(grid));
    expect(runtime.session.getState().selection).toEqual(selectionBefore);
    expect(runtime.session.getState().undoStack).toHaveLength(undoDepthBefore);
    expect(getCellData(sheetId, 0, 0)?.input).toBe("=1+2");
    expect(unwrapCellValue(getCellData(sheetId, 0, 0)?.value ?? null)).toBe(3);
    expect(JSON.parse(localStorage.getItem("msheet-ui-settings") ?? "null"))
      .toMatchObject({ showFormulas: true });
    expect(localStorage.getItem("msheet-data")).toBeNull();

    showMenu = openAppSubmenu(container, "View", "Show");
    formulasToggle = within(showMenu).getByRole(
      "menuitemcheckbox",
      { name: "Show formulas" },
    ) as HTMLButtonElement;
    expect(formulasToggle.getAttribute("aria-checked")).toBe("true");
    await user.click(formulasToggle);
    await waitFor(() => expect(getShowFormulas()).toBe(false));
    await waitFor(() => expect(findLastCanvasTextOperation(surface, "3")).toBeTruthy());

    act(() => runtime.session.editor.startEditing("=1+2"));
    await waitFor(() => expect(runtime.session.getState().editingCell).not.toBeNull());
    showMenu = openAppSubmenu(container, "View", "Show");
    expect((within(showMenu).getByRole(
      "menuitemcheckbox",
      { name: "Show formulas" },
    ) as HTMLButtonElement).disabled).toBe(true);
    await user.keyboard("{Escape}");
    act(() => runtime.session.editor.cancelEdit());

    act(() => setDisplayLanguage("fr"));
    await waitFor(() => expect(within(container).getByRole("menubar", {
      name: "Menus de l’application",
    })).toBeTruthy());
    const localizedShowMenu = openAppSubmenu(container, "Affichage", "Afficher");
    expect(within(localizedShowMenu).getByRole(
      "menuitemcheckbox",
      { name: "Afficher les formules" },
    ).getAttribute("aria-checked")).toBe("false");
  });

  it("shares specialized toolbar command identities with the command finder", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "Formatted");
      formatSelectedCells({ bold: true, bgColor: "#ff00ff" });
    });

    await user.click(within(container).getByTestId("toolbar-clear-options"));
    const toolbarCommand = within(container).getByRole("menuitem", { name: "Clear formatting" });
    expect(toolbarCommand.getAttribute("data-command-id")).toBe("clear-formatting");
    await user.keyboard("{Escape}");

    fireEvent.keyDown(document, { key: "/", altKey: true });
    const finder = within(document.body).getByRole("dialog", { name: "Command finder" });
    await user.type(within(finder).getByTestId("command-finder-input"), "clear formatting");
    const finderCommand = within(finder).getByRole("option", { name: /Clear formatting/ });
    expect(finderCommand.getAttribute("data-command-id")).toBe("clear-formatting");
    await user.click(finderCommand);

    await waitFor(() => {
      expect(getActiveSheet().cells["0,0"]?.input).toBe("Formatted");
      expect(getActiveSheet().cells["0,0"]?.format).toBeUndefined();
    });
  });

  it("opens the command finder with Alt+/ and runs a searched command", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    fireEvent.keyDown(document, { key: "/", altKey: true });
    const dialog = within(document.body).getByRole("dialog", { name: "Command finder" });
    const input = within(dialog).getByTestId("command-finder-input");
    expect(input).toBe(document.activeElement);

    await user.type(input, "zoom in");
    await user.click(within(dialog).getByRole("option", { name: /Zoom in/ }));

    await waitFor(() => {
      expect(within(document.body).queryByRole("dialog", { name: "Command finder" })).toBeNull();
      expect(within(container).getByRole("button", { name: "Reset zoom to 100%" }).textContent)
        .toBe("110%");
    });
  });

  it("expands the formula bar and exposes explicit edit controls", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const formulaBarContainer = within(container).getByTestId("formula-bar");

    expect(formulaBarContainer.style.height).toBe("28px");
    await user.click(within(container).getByRole("button", { name: "Expand formula bar" }));
    expect(formulaBarContainer.style.height).toBe("96px");

    await user.click(within(container).getByLabelText("Formula bar"));
    expect(within(container).getByRole("button", { name: "Accept edit" })).toBeTruthy();
    expect(within(container).getByRole("button", { name: "Cancel edit" })).toBeTruthy();

    await user.click(within(container).getByRole("button", { name: "Collapse formula bar" }));
    expect(formulaBarContainer.style.height).toBe("28px");
  });

  it("shows workbook identity and persists an edited document name", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    expect(within(container).getByTestId("workbook-name").textContent)
      .toBe("Untitled spreadsheet");
    expect(within(container).getByTestId("workbook-save-state").textContent)
      .toContain("Saved locally");

    await user.click(within(container).getByTestId("workbook-name"));
    const input = within(container).getByTestId("workbook-name-input") as HTMLInputElement;
    await user.clear(input);
    await user.type(input, "Q3 Planning{Enter}");

    expect(within(container).getByTestId("workbook-name").textContent).toBe("Q3 Planning");
    expect(localStorage.getItem("msheet-workbook-name")).toBe("Q3 Planning");
  });

  it("keeps current-workbook-qualified formulas valid after a header rename", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    await user.click(within(container).getByTestId("workbook-name"));
    let nameInput = within(container).getByTestId("workbook-name-input") as HTMLInputElement;
    await user.clear(nameInput);
    await user.type(nameInput, "Book1{Enter}");
    await waitFor(() => {
      expect(getSpreadsheetRuntime().engine.getWorkbookName()).toBe("Book1");
    });

    const { engine, session } = getSpreadsheetRuntime();
    const sheetId = session.getState().activeSheetId;
    act(() => {
      engine.setCellInput(sheetId, 0, 0, "5");
      expect(engine.defineNamedRange("Rate", {
        sheetId,
        start: { row: 0, col: 0 },
      })).toBe(true);
      engine.setCellInput(sheetId, 0, 1, "=Book1!Rate");
    });
    expect(unwrapCellValue(engine.getCellData(sheetId, 0, 1)?.value ?? null)).toBe(5);

    await user.click(within(container).getByTestId("workbook-name"));
    nameInput = within(container).getByTestId("workbook-name-input") as HTMLInputElement;
    await user.clear(nameInput);
    await user.type(nameInput, "Book2{Enter}");

    await waitFor(() => {
      expect(engine.getWorkbookName()).toBe("Book2");
      expect(engine.getCellData(sheetId, 0, 1)?.input).toBe("=Book2!Rate");
      expect(unwrapCellValue(engine.getCellData(sheetId, 0, 1)?.value ?? null)).toBe(5);
    });
  });

  it("rejects a header rename that matches a worksheet name", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    await user.click(within(container).getByTestId("workbook-name"));
    let nameInput = within(container).getByTestId("workbook-name-input") as HTMLInputElement;
    await user.clear(nameInput);
    await user.type(nameInput, "Book1{Enter}");
    await waitFor(() => {
      expect(getSpreadsheetRuntime().engine.getWorkbookName()).toBe("Book1");
    });

    const { engine, session } = getSpreadsheetRuntime();
    const sheetId = session.getState().activeSheetId;
    act(() => {
      engine.setCellInput(sheetId, 0, 0, "5");
      engine.setCellInput(sheetId, 1, 0, "7");
      expect(engine.defineNamedRange("Rate", {
        sheetId,
        start: { row: 0, col: 0 },
      })).toBe(true);
      expect(engine.defineNamedRange("Rate", {
        sheetId,
        start: { row: 1, col: 0 },
        scope: { kind: "worksheet", sheetId },
      })).toBe(true);
      engine.setCellInput(sheetId, 0, 1, "=Book1!Rate");
    });

    await user.click(within(container).getByTestId("workbook-name"));
    nameInput = within(container).getByTestId("workbook-name-input") as HTMLInputElement;
    await user.clear(nameInput);
    await user.type(nameInput, "Sheet1{Enter}");

    await waitFor(() => {
      expect(within(container).getByTestId("workbook-name").textContent).toBe("Book1");
      expect(engine.getWorkbookName()).toBe("Book1");
      expect(engine.getCellData(sheetId, 0, 1)?.input).toBe("=Book1!Rate");
      expect(unwrapCellValue(engine.getCellData(sheetId, 0, 1)?.value ?? null)).toBe(5);
    });
  });

  it("uses shared inspector collapse and expand behavior", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    expect(within(container).getByRole("complementary", { name: "Conditional formatting" }))
      .toBeTruthy();
    await user.click(within(container).getByRole("button", { name: "Collapse inspector" }));

    const rail = within(container).getByTestId("inspector-rail");
    expect(rail.className).toContain("w-9");
    expect(within(rail).getByRole("button", { name: "Expand inspector" })).toBeTruthy();

    await user.click(within(rail).getByRole("button", { name: "Expand inspector" }));
    expect(within(container).getByRole("complementary", { name: "Conditional formatting" }))
      .toBeTruthy();
  });

  it("splits chart editing into Setup and Customize tabs", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    act(() => {
      setCellInput(0, 0, "Month");
      setCellInput(0, 1, "Revenue");
      setCellInput(1, 0, "Jan");
      setCellInput(1, 1, "10");
      setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
    });

    await user.click(within(container).getByRole("button", { name: "Insert chart" }));
    const panel = await within(container).findByTestId("chart-editor-panel");
    const setup = within(panel).getByRole("tab", { name: "Setup" });
    const customize = within(panel).getByRole("tab", { name: "Customize" });
    expect(setup.getAttribute("aria-selected")).toBe("true");
    expect(within(panel).getByTestId("chart-editor-title-input")).toBeTruthy();

    await user.click(customize);
    expect(customize.getAttribute("aria-selected")).toBe("true");
    expect(within(panel).getByTestId("chart-editor-title-toggle")).toBeTruthy();
  });

  it("announces sheet actions and exposes tab navigation affordances", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const tabList = within(container).getByRole("tablist", { name: "Worksheets" });
    expect(tabList.getAttribute("aria-describedby")).toBe("sheet-tabs-keyboard-hint");
    expect(within(container).getByRole("button", { name: "Scroll sheet tabs left" })).toBeTruthy();
    expect(within(container).getByRole("button", { name: "Scroll sheet tabs right" })).toBeTruthy();

    await user.click(within(container).getByTestId("add-sheet-button"));
    expect(await within(document.body).findByText("Worksheet added")).toBeTruthy();

    const tabs = within(container).getAllByRole("tab");
    const activeTab = tabs[tabs.length - 1]!;
    fireEvent.contextMenu(activeTab, { clientX: 120, clientY: 300 });
    const menu = within(document.body).getByRole("menu", { name: "Sheet actions" });
    expect(within(menu).getByText("F2")).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: /Delete sheet/ }).className)
      .toContain("text-red-700");
  });

  it("opens and operates the sheet menu from the keyboard", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    await user.click(within(container).getByTestId("add-sheet-button"));

    const tabs = within(container).getAllByRole("tab");
    tabs[1]!.focus();
    fireEvent.keyDown(tabs[1]!, { key: "F10", shiftKey: true });
    const menu = within(document.body).getByRole("menu", { name: "Sheet actions" });
    const firstItem = within(menu).getByRole("menuitem", { name: "Move or copy…" });
    await waitFor(() => expect(document.activeElement).toBe(firstItem));

    await user.keyboard("{End}");
    const deleteItem = within(menu).getByRole("menuitem", { name: "Delete sheet" });
    expect(document.activeElement).toBe(deleteItem);
    await user.keyboard("{ArrowUp}");
    expect(document.activeElement).toBe(
      within(menu).getByRole("menuitem", { name: "Hide sheet" }),
    );
    await user.keyboard("{Enter}");

    await waitFor(() => {
      expect(within(container).getAllByRole("tab")).toHaveLength(1);
      expect(within(container).getByRole("tab", { name: /Sheet1/ }))
        .toBe(document.activeElement);
    });
  });

  it("uses an accessible sheet menu and confirms destructive deletion", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    await user.click(within(container).getByTestId("add-sheet-button"));
    const tabs = within(container).getAllByRole("tab");
    expect(tabs).toHaveLength(2);
    expect(tabs[1]?.getAttribute("aria-selected")).toBe("true");

    fireEvent.contextMenu(tabs[1], { clientX: 160, clientY: 300 });
    const menu = within(document.body).getByRole("menu", { name: "Sheet actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Delete sheet" }));

    const dialog = within(document.body).getByRole("dialog", { name: "Delete worksheet?" });
    expect(dialog.textContent).toContain("Sheet2");
    expect(within(container).getAllByRole("tab")).toHaveLength(2);

    const cancelButton = within(dialog).getByRole("button", { name: "Cancel" });
    const deleteButton = within(dialog).getByRole("button", { name: "Delete sheet" });
    await waitFor(() => expect(document.activeElement).toBe(cancelButton));
    deleteButton.focus();
    await user.tab();
    expect(document.activeElement).toBe(cancelButton);
    await user.tab({ shift: true });
    expect(document.activeElement).toBe(deleteButton);

    await user.click(deleteButton);
    await waitFor(() => {
      expect(within(container).getAllByRole("tab")).toHaveLength(1);
    });
  });

  it("hides worksheets and restores them through the accessible Unhide dialog", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    await user.click(within(container).getByTestId("add-sheet-button"));
    let tabs = within(container).getAllByRole("tab");
    expect(tabs.map((tab) => tab.textContent)).toEqual(["Sheet1", "Sheet2"]);

    fireEvent.contextMenu(tabs[1], { clientX: 160, clientY: 300 });
    let menu = within(document.body).getByRole("menu", { name: "Sheet actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Hide sheet" }));

    await waitFor(() => {
      expect(within(container).getAllByRole("tab")).toHaveLength(1);
    });
    tabs = within(container).getAllByRole("tab");
    expect(tabs[0]?.textContent).toBe("Sheet1");
    expect(tabs[0]?.getAttribute("aria-selected")).toBe("true");
    expect(await within(document.body).findByText("Hidden Sheet2")).toBeTruthy();

    fireEvent.contextMenu(tabs[0], { clientX: 120, clientY: 300 });
    menu = within(document.body).getByRole("menu", { name: "Sheet actions" });
    expect(within(menu).getByRole("menuitem", { name: "Hide sheet" })
      .hasAttribute("disabled")).toBe(true);
    await user.click(within(menu).getByRole("menuitem", { name: "Unhide sheet…" }));

    const dialog = within(document.body).getByRole("dialog", { name: "Unhide worksheet" });
    const select = within(dialog).getByTestId("unhide-sheet-select");
    expect(document.activeElement).toBe(select);
    expect((select as HTMLSelectElement).value).toBe(getSpreadsheetRuntime()
      .engine.getState().sheetOrder[1]);
    const unhideButton = within(dialog).getByRole("button", { name: "Unhide" });
    unhideButton.focus();
    await user.tab();
    expect(document.activeElement).toBe(select);
    await user.tab({ shift: true });
    expect(document.activeElement).toBe(unhideButton);
    await user.click(within(dialog).getByRole("button", { name: "Unhide" }));

    await waitFor(() => {
      expect(within(container).getAllByRole("tab")).toHaveLength(2);
    });
    expect(within(container).getAllByRole("tab").map((tab) => tab.textContent))
      .toEqual(["Sheet1", "Sheet2"]);
    expect(await within(document.body).findByText("Unhidden Sheet2")).toBeTruthy();
  });

  it("sets and clears durable sheet tab colors through an accessible palette", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const sheetId = getActiveSheet().id;
    let tab = within(container).getByRole("tab", { name: /Sheet1/ });

    fireEvent.contextMenu(tab, { clientX: 120, clientY: 300 });
    let menu = within(document.body).getByRole("menu", { name: "Sheet actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Tab color…" }));

    let dialog = within(document.body).getByRole("dialog", {
      name: "Worksheet tab color",
    });
    const noColor = within(dialog).getByRole("radio", { name: "No tab color" });
    await waitFor(() => expect(document.activeElement).toBe(noColor));
    expect(noColor.getAttribute("aria-checked")).toBe("true");
    expect(within(dialog).getByTestId("sheet-tab-color-custom")).toBeTruthy();
    const radios = within(dialog).getAllByRole("radio");
    expect(radios.filter((radio) => (radio as HTMLElement).tabIndex === 0))
      .toEqual([noColor]);

    await user.keyboard("{ArrowRight}");
    const firstSwatch = within(dialog).getAllByTestId("sheet-tab-color-swatch")[0]!;
    expect(firstSwatch.getAttribute("data-color")).toBe("#ffffff");
    expect(document.activeElement).toBe(firstSwatch);
    expect(firstSwatch.getAttribute("aria-checked")).toBe("true");
    expect(radios.filter((radio) => (radio as HTMLElement).tabIndex === 0))
      .toEqual([firstSwatch]);

    await user.keyboard("{End}");
    const swatches = within(dialog).getAllByTestId("sheet-tab-color-swatch");
    const lastSwatch = swatches[swatches.length - 1]!;
    expect(document.activeElement).toBe(lastSwatch);
    expect(lastSwatch.getAttribute("aria-checked")).toBe("true");
    await user.keyboard("{Home}");
    expect(document.activeElement).toBe(noColor);
    await user.keyboard("{ArrowLeft}");
    expect(document.activeElement).toBe(lastSwatch);
    await user.keyboard("{Home}{ArrowRight}");
    expect(document.activeElement).toBe(firstSwatch);

    await user.tab();
    expect(document.activeElement).toBe(within(dialog).getByTestId("sheet-tab-color-custom"));
    await user.tab({ shift: true });
    expect(document.activeElement).toBe(firstSwatch);

    const color = "#ffffff";
    await user.click(within(dialog).getByRole("button", { name: "Apply" }));

    await waitFor(() => {
      expect(getSpreadsheetRuntime().engine.getSheetTabColor(sheetId)).toBe(color);
    });
    tab = within(container).getByRole("tab", { name: /Sheet1/ });
    const indicator = within(tab).getByTestId("sheet-tab-color-indicator");
    expect(indicator.getAttribute("data-color")).toBe("#ffffff");
    expect((indicator as HTMLElement).style.boxShadow).toContain("inset");
    expect(await within(document.body).findByText("Changed the tab color for Sheet1"))
      .toBeTruthy();

    await user.click(within(container).getByRole("button", { name: "All sheets" }));
    const allSheetsMenu = within(document.body).getByRole("menu", { name: "All sheets" });
    const whiteMarker = within(allSheetsMenu).getByTestId("all-sheets-tab-color-marker");
    expect(whiteMarker.getAttribute("data-color")).toBe("#ffffff");
    expect(whiteMarker.className).toContain("border-gray-500");
    await user.keyboard("{Escape}");

    act(() => undo());
    expect(getSpreadsheetRuntime().engine.getSheetTabColor(sheetId)).toBeUndefined();
    expect(within(tab).queryByTestId("sheet-tab-color-indicator")).toBeNull();
    act(() => redo());
    tab = within(container).getByRole("tab", { name: /Sheet1/ });
    expect(within(tab).getByTestId("sheet-tab-color-indicator").getAttribute("data-color"))
      .toBe("#ffffff");

    fireEvent.contextMenu(tab, { clientX: 120, clientY: 300 });
    menu = within(document.body).getByRole("menu", { name: "Sheet actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Tab color…" }));
    dialog = within(document.body).getByRole("dialog", { name: "Worksheet tab color" });
    await user.click(within(dialog).getByRole("radio", { name: "No tab color" }));
    await user.click(within(dialog).getByRole("button", { name: "Apply" }));
    expect(getSpreadsheetRuntime().engine.getSheetTabColor(sheetId)).toBeUndefined();
    expect(within(container).queryByTestId("sheet-tab-color-indicator")).toBeNull();
    expect(await within(document.body).findByText("Cleared the tab color for Sheet1"))
      .toBeTruthy();
  });

  it("reorders sheets through accessible commands and undo", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    await user.click(within(container).getByTestId("add-sheet-button"));
    await user.click(within(container).getByTestId("add-sheet-button"));
    let tabs = within(container).getAllByRole("tab");
    expect(tabs.map((tab) => tab.textContent)).toEqual(["Sheet1", "Sheet2", "Sheet3"]);

    fireEvent.contextMenu(tabs[1], { clientX: 160, clientY: 300 });
    let menu = within(document.body).getByRole("menu", { name: "Sheet actions" });
    expect(within(menu).getByRole("menuitem", { name: "Move sheet left" })
      .hasAttribute("disabled")).toBe(false);
    expect(within(menu).getByRole("menuitem", { name: "Move sheet right" })
      .hasAttribute("disabled")).toBe(false);
    await user.click(within(menu).getByRole("menuitem", { name: "Move sheet left" }));

    tabs = within(container).getAllByRole("tab");
    expect(tabs.map((tab) => tab.textContent)).toEqual(["Sheet2", "Sheet1", "Sheet3"]);
    expect(await within(document.body).findByText("Moved Sheet2")).toBeTruthy();

    act(() => undo());
    tabs = within(container).getAllByRole("tab");
    expect(tabs.map((tab) => tab.textContent)).toEqual(["Sheet1", "Sheet2", "Sheet3"]);

    fireEvent.contextMenu(tabs[0], { clientX: 120, clientY: 300 });
    menu = within(document.body).getByRole("menu", { name: "Sheet actions" });
    expect(within(menu).getByRole("menuitem", { name: "Move sheet left" })
      .hasAttribute("disabled")).toBe(true);
  });

  it("duplicates sheets and completes the accessible Move or Copy dialog", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    act(() => setCellInput(0, 0, "copied value"));
    await user.click(within(container).getByTestId("add-sheet-button"));

    let tabs = within(container).getAllByRole("tab");
    fireEvent.contextMenu(tabs[0], { clientX: 120, clientY: 300 });
    let menu = within(document.body).getByRole("menu", { name: "Sheet actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Duplicate sheet" }));

    tabs = within(container).getAllByRole("tab");
    expect(tabs.map((tab) => tab.textContent)).toEqual([
      "Sheet1",
      "Sheet1 (2)",
      "Sheet2",
    ]);
    expect(tabs[1]?.getAttribute("aria-selected")).toBe("true");
    expect(getCellData(getActiveSheet().id, 0, 0)?.input).toBe("copied value");
    expect(await within(document.body).findByText("Copied Sheet1")).toBeTruthy();

    act(() => undo());
    tabs = within(container).getAllByRole("tab");
    expect(tabs.map((tab) => tab.textContent)).toEqual(["Sheet1", "Sheet2"]);

    fireEvent.contextMenu(tabs[0], { clientX: 120, clientY: 300 });
    menu = within(document.body).getByRole("menu", { name: "Sheet actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Move or copy…" }));
    let dialog = within(document.body).getByRole("dialog", { name: "Move or Copy" });
    const positionSelect = within(dialog).getByTestId("move-copy-sheet-position");
    expect(document.activeElement).toBe(positionSelect);
    const moveButton = within(dialog).getByRole("button", { name: "Move" });
    moveButton.focus();
    await user.tab();
    expect(document.activeElement).toBe(positionSelect);
    await user.tab({ shift: true });
    expect(document.activeElement).toBe(moveButton);
    await user.click(within(dialog).getByRole("button", { name: "Move" }));

    tabs = within(container).getAllByRole("tab");
    expect(tabs.map((tab) => tab.textContent)).toEqual(["Sheet2", "Sheet1"]);

    fireEvent.contextMenu(tabs[1], { clientX: 160, clientY: 300 });
    menu = within(document.body).getByRole("menu", { name: "Sheet actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Move or copy…" }));
    dialog = within(document.body).getByRole("dialog", { name: "Move or Copy" });
    await user.selectOptions(
      within(dialog).getByTestId("move-copy-sheet-position"),
      "0",
    );
    await user.click(within(dialog).getByTestId("move-copy-sheet-copy"));
    await user.click(within(dialog).getByRole("button", { name: "Copy" }));

    tabs = within(container).getAllByRole("tab");
    expect(tabs.map((tab) => tab.textContent)).toEqual([
      "Sheet1 (2)",
      "Sheet2",
      "Sheet1",
    ]);
    expect(tabs[0]?.getAttribute("aria-selected")).toBe("true");
  });

  it("reorders sheet tabs through pointer drag without activating the source sheet", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    await user.click(within(container).getByTestId("add-sheet-button"));
    await user.click(within(container).getByTestId("add-sheet-button"));
    let tabs = within(container).getAllByRole("tab");
    await user.click(tabs[2]!);
    expect(tabs[2]!.getAttribute("aria-selected")).toBe("true");

    tabs.forEach((tab, index) => {
      vi.spyOn(tab, "getBoundingClientRect").mockReturnValue({
        bottom: 329,
        height: 29,
        left: 100 + index * 100,
        right: 180 + index * 100,
        top: 300,
        width: 80,
        x: 100 + index * 100,
        y: 300,
        toJSON: () => ({}),
      });
    });

    fireEvent.pointerDown(tabs[0]!, {
      button: 0,
      buttons: 1,
      clientX: 120,
      clientY: 315,
      isPrimary: true,
      pointerId: 44,
      pointerType: "mouse",
    });
    fireEvent.pointerMove(window, {
      button: 0,
      buttons: 1,
      clientX: 390,
      clientY: 315,
      isPrimary: true,
      pointerId: 44,
      pointerType: "mouse",
    });
    expect(within(container).getByTestId("sheet-tab-drop-indicator")).toBeTruthy();
    expect(tabs[0]!.getAttribute("data-dragging")).toBe("true");
    fireEvent.pointerUp(window, {
      button: 0,
      buttons: 0,
      clientX: 390,
      clientY: 315,
      isPrimary: true,
      pointerId: 44,
      pointerType: "mouse",
    });

    tabs = within(container).getAllByRole("tab");
    expect(tabs.map((tab) => tab.textContent)).toEqual(["Sheet2", "Sheet3", "Sheet1"]);
    expect(tabs[1]!.getAttribute("aria-selected")).toBe("true");
    expect(within(container).queryByTestId("sheet-tab-drop-indicator")).toBeNull();
  });

  it("creates durable named-range and chart consumers from a PivotTable result", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({
      persistence: null,
      rows: 20,
      cols: 10,
      displayLanguage: "en",
    });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);

    act(() => {
      [
        ["Region", "Units", "Sales"],
        ["East", "2", "20"],
        ["West", "3", "30"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => {
          setCellInput(rowIndex, colIndex, value);
        });
      });
      setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
    });

    await user.click(within(container).getByRole("button", { name: "Insert PivotTable" }));
    const dialog = within(document.body).getByRole("dialog", {
      name: "Create PivotTable",
    });
    await user.click(within(dialog).getByTestId("create-pivot-table-submit"));
    await waitFor(() => {
      expect(getSpreadsheetRuntime().engine.getPivotTableResultState("pivot-table-1")?.region)
        .toBeDefined();
    });
    act(() => populateActivePivotWithAutomaticFields());

    const region = getSpreadsheetRuntime().engine
      .getPivotTableResultState("pivot-table-1")!.region!;
    act(() => {
      setSelection(region.range.start, region.range.end);
      expect(defineNamedRange("PivotReport")).toBe(true);
    });
    expect(getSpreadsheetStoreDebugSnapshot().namedRanges.PIVOTREPORT).toMatchObject({
      source: {
        kind: "pivotTableResult",
        pivotTableId: "pivot-table-1",
      },
    });

    await user.click(within(container).getByRole("button", { name: "Insert chart" }));
    const panel = await within(container).findByTestId("chart-editor-panel");
    expect(getSpreadsheetStoreDebugSnapshot().sheetObjects["sheet-object-1"]?.chart?.source)
      .toEqual({
        kind: "pivotTableResult",
        pivotTableId: "pivot-table-1",
        orientation: "columns",
      });
    expect(
      (within(panel).getByTestId("chart-editor-source-kind-select") as HTMLSelectElement).value,
    ).toBe("pivotTableResult");
    expect(
      (within(panel).getByTestId("chart-editor-source-pivot-table-select") as HTMLSelectElement)
        .value,
    ).toBe("pivot-table-1");
  });

  it("inserts a synchronized PivotChart with live field buttons", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({
      persistence: null,
      rows: 30,
      cols: 14,
      displayLanguage: "en",
    });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);

    act(() => {
      [
        ["Region", "Product", "Sales"],
        ["East", "Apples", "10"],
        ["East", "Pears", "20"],
        ["West", "Apples", "5"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => {
          setCellInput(rowIndex, colIndex, value);
        });
      });
      setSelection({ row: 0, col: 0 }, { row: 3, col: 2 });
    });

    await user.click(
      within(container).getByRole("button", { name: "Insert PivotTable" }),
    );
    await user.click(
      within(document.body).getByTestId("create-pivot-table-submit"),
    );
    await waitFor(() => {
      expect(within(container).getByTestId("pivot-table-field-list")).toBeTruthy();
    });
    act(() => populateActivePivotWithAutomaticFields());
    act(() => {
      const runtime = getSpreadsheetRuntime();
      const pivotTable = runtime.engine.getPivotTable("pivot-table-1");
      if (!pivotTable) throw new Error("Expected PivotTable.");
      const updated = runtime.engine.updatePivotTableDefinition(pivotTable.id, {
        ...pivotTable.definition,
        rowFieldIds: ["pivot-source-1:field:1"],
        columnFieldIds: [],
      });
      if (!updated.ok) throw new Error("Expected PivotTable field update.");
    });
    await user.click(
      within(container).getByRole("button", { name: "Insert PivotChart" }),
    );

    const pivotChart = await within(container).findByTestId(
      "pivot-chart-sheet-object-1",
    );
    expect(
      within(container).getByRole("complementary", { name: "PivotChart" }),
    ).toBeTruthy();
    expect(within(container).getByTestId("pivot-chart-managed-data")).toBeTruthy();
    expect(within(container).getByRole("button", { name: "Convert to regular chart" }))
      .toBeTruthy();
    expect(within(container).queryByTestId("chart-editor-source-kind-select"))
      .toBeNull();
    expect(within(container).queryByTestId("chart-editor-series-add"))
      .toBeNull();
    expect(getSpreadsheetRuntime().engine.getSheetObject("sheet-object-1")?.chart)
      .toMatchObject({
        pivotChart: true,
        source: { kind: "pivotTableResult", pivotTableId: "pivot-table-1" },
      });
    expect(getSpreadsheetRuntime().engine.getResolvedChartData("sheet-object-1"))
      .toMatchObject({
        categories: ["East", "West"],
        series: [{ name: "Sum of Sales", values: [30, 5] }],
      });
    expect(
      within(pivotChart).getByRole("button", {
        name: "Open Region in PivotTable1",
      }),
    ).toBeTruthy();
    expect(
      within(pivotChart).getByRole("button", {
        name: "Open Sum of Sales in PivotTable1",
      }),
    ).toBeTruthy();

    act(() => {
      const runtime = getSpreadsheetRuntime();
      const pivotTable = runtime.engine.getPivotTable("pivot-table-1");
      if (!pivotTable) throw new Error("Expected PivotTable.");
      const updated = runtime.engine.updatePivotTableDefinition(pivotTable.id, {
        ...pivotTable.definition,
        columnFieldIds: ["pivot-source-1:field:2"],
      });
      if (!updated.ok) throw new Error("Expected PivotTable field update.");
    });
    await waitFor(() => {
      expect(
        within(pivotChart).getByRole("button", {
          name: "Open Product in PivotTable1",
        }),
      ).toBeTruthy();
      expect(getSpreadsheetRuntime().engine.getResolvedChartData("sheet-object-1"))
        .toMatchObject({
          categories: ["East", "West"],
          series: [
            { name: "Apples", values: [10, 5] },
            { name: "Pears", values: [20, null] },
          ],
        });
    });

    fireEvent.click(
      within(pivotChart).getByRole("button", {
        name: "Open Region in PivotTable1",
      }),
    );
    await waitFor(() => {
      expect(getSpreadsheetRuntime().session.getState()).toMatchObject({
        selectedSheetObjectId: null,
        selection: { activeCell: { row: 0, col: 0 } },
      });
      expect(within(container).getByTestId("pivot-table-field-list")).toBeTruthy();
    });
  });

  it("inserts and operates a visible Pivot slicer with report connections", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({
      persistence: null,
      rows: 30,
      cols: 12,
      displayLanguage: "en",
    });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);

    act(() => {
      [
        ["Region", "Product", "Sales"],
        ["East", "Apples", "10"],
        ["East", "Pears", "20"],
        ["West", "Apples", "5"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => {
          setCellInput(rowIndex, colIndex, value);
        });
      });
      setSelection({ row: 0, col: 0 }, { row: 3, col: 2 });
    });

    await user.click(
      within(container).getByRole("button", { name: "Insert PivotTable" }),
    );
    await user.click(
      within(document.body).getByTestId("create-pivot-table-submit"),
    );
    await waitFor(() => {
      expect(within(container).getByTestId("pivot-table-field-list")).toBeTruthy();
    });

    const runtime = getSpreadsheetRuntime();
    const first = runtime.engine.getPivotTable("pivot-table-1");
    if (!first) throw new Error("Expected the first PivotTable.");
    const second = runtime.engine.createPivotTable({
      anchor: { row: 10, col: 0 },
      definition: first.definition,
      sheetId: first.sheetId,
      sourceId: first.sourceId,
    });
    expect(second.ok).toBe(true);

    await user.click(
      within(container).getByRole("button", { name: "Insert slicer" }),
    );
    const insertMenu = within(container).getByRole("menu", {
      name: "Insert slicer for PivotTable1",
    });
    await user.click(
      within(insertMenu).getByRole("menuitem", { name: "Region" }),
    );

    const slicer = await within(container).findByTestId(
      "pivot-slicer-sheet-object-1",
    );
    expect(
      within(slicer).getByRole("option", { name: "East, 2 items" })
        .getAttribute("aria-selected"),
    ).toBe("true");
    expect(
      within(slicer).getByRole("option", { name: "West, 1 item" })
        .getAttribute("aria-selected"),
    ).toBe("true");
    expect(
      within(container).getByTestId("sheet-object-sheet-object-1")
        .getAttribute("role"),
    ).toBe("group");
    fireEvent.keyDown(
      within(slicer).getByRole("option", { name: "East, 2 items" }),
      { key: "Delete" },
    );
    expect(runtime.engine.getSheetObject("sheet-object-1")).toBeDefined();

    fireEvent.click(
      within(slicer).getByRole("button", { name: "Report connections" }),
    );
    const connections = within(slicer).getByRole("menu", {
      name: "Report connections",
    });
    expect(
      within(connections)
        .getByRole("menuitemcheckbox", { name: "PivotTable1" })
        .getAttribute("aria-checked"),
    ).toBe("true");
    fireEvent.click(
      within(connections).getByRole("menuitemcheckbox", { name: "PivotTable2" }),
    );
    await waitFor(() => {
      expect(
        runtime.session.sheetObjects.getPivotSlicerReadModel()?.connections,
      ).toHaveLength(2);
    });

    fireEvent.click(
      within(slicer).getByRole("option", { name: "East, 2 items" }),
    );
    await waitFor(() => {
      expect(runtime.engine.getPivotTable("pivot-table-1")?.definition.filters)
        .toEqual([expect.objectContaining({ kind: "slicerItems", items: ["West"] })]);
      expect(runtime.engine.getPivotTable("pivot-table-2")?.definition.filters)
        .toEqual([expect.objectContaining({ kind: "slicerItems", items: ["West"] })]);
    });
    expect(within(slicer).getByText("1 of 2 selected")).toBeTruthy();

    fireEvent.click(
      within(slicer).getByRole("button", { name: "Clear slicer filter" }),
    );
    await waitFor(() => {
      expect(runtime.engine.getPivotTable("pivot-table-1")?.definition.filters)
        .toEqual([]);
      expect(runtime.engine.getPivotTable("pivot-table-2")?.definition.filters)
        .toEqual([]);
    });
  });

  it("inserts a Pivot timeline and filters a contiguous date interval", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({
      persistence: null,
      rows: 30,
      cols: 12,
      displayLanguage: "en",
    });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);

    act(() => {
      [
        ["Date", "Product", "Sales"],
        [String(buildDateSerial(2024, 1, 5)), "Apples", "10"],
        [String(buildDateSerial(2024, 2, 10)), "Pears", "20"],
        [String(buildDateSerial(2024, 4, 2)), "Apples", "30"],
        [String(buildDateSerial(2025, 1, 10)), "Pears", "40"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => {
          setCellInput(rowIndex, colIndex, value);
        });
      });
      getSpreadsheetRuntime().engine.formatCells(
        getActiveSheet().id,
        [1, 2, 3, 4].map((row) => ({ row, col: 0 })),
        { displayFormat: "yyyy-mm-dd" },
      );
      setSelection({ row: 0, col: 0 }, { row: 4, col: 2 });
    });

    await user.click(
      within(container).getByRole("button", { name: "Insert PivotTable" }),
    );
    await user.click(
      within(document.body).getByTestId("create-pivot-table-submit"),
    );
    await waitFor(() => {
      expect(within(container).getByTestId("pivot-table-field-list")).toBeTruthy();
    });

    await user.click(
      within(container).getByRole("button", { name: "Insert timeline" }),
    );
    const insertMenu = within(container).getByRole("menu", {
      name: "Insert timeline for PivotTable1",
    });
    expect(within(insertMenu).queryByRole("menuitem", { name: "Product" }))
      .toBeNull();
    await user.click(within(insertMenu).getByRole("menuitem", { name: "Date" }));

    const timeline = await within(container).findByTestId(
      "pivot-slicer-sheet-object-1",
    );
    const level = within(timeline).getByRole("combobox", {
      name: "Timeline interval",
    }) as HTMLSelectElement;
    expect(level.value).toBe("month");
    expect(within(timeline).getAllByRole("option")).toHaveLength(8);

    fireEvent.click(
      within(timeline).getByTestId(
        "pivot-timeline-bucket-sheet-object-1-month:2024-04",
      ),
    );
    await waitFor(() => {
      const readModel = getSpreadsheetRuntime()
        .session.sheetObjects.getPivotSlicerReadModel();
      expect(readModel?.timeline?.selectedStartBucketKey).toBe("month:2024-04");
      expect(readModel?.selectedMemberKeys).toHaveLength(1);
      expect(
        getSpreadsheetRuntime().engine.getPivotTable("pivot-table-1")
          ?.definition.filters,
      ).toEqual([expect.objectContaining({ kind: "slicerItems" })]);
    });

    fireEvent.click(
      within(timeline).getByTestId(
        "pivot-timeline-bucket-sheet-object-1-month:2025-01",
      ),
      { shiftKey: true },
    );
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime().session.sheetObjects
          .getPivotSlicerReadModel()?.selectedMemberKeys,
      ).toHaveLength(2);
    });

    fireEvent.change(level, { target: { value: "year" } });
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime().session.sheetObjects
          .getPivotSlicerReadModel()?.timeline?.level,
      ).toBe("year");
    });

    fireEvent.click(
      within(timeline).getByRole("button", { name: "Clear slicer filter" }),
    );
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime().engine.getPivotTable("pivot-table-1")
          ?.definition.filters,
      ).toEqual([]);
    });
  });

  it("creates a PivotTable and contains secondary filter-dialog keyboard focus", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({
      persistence: null,
      rows: 20,
      cols: 10,
      displayLanguage: "en",
    });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);
    const sourceSheet = getActiveSheet();

    act(() => {
      [
        ["Region", "Units", "Sales"],
        ["East", "2", "20"],
        ["West", "3", "30"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => {
          setCellInput(rowIndex, colIndex, value);
        });
      });
      [
        ["Sales", "Region", "Units"],
        ["70", "East", "7"],
        ["80", "West", "8"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => {
          setCellInput(rowIndex, colIndex + 4, value);
        });
      });
      setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
    });

    await user.click(
      within(container).getByRole("button", { name: "Insert PivotTable" }),
    );
    const dialog = within(document.body).getByRole("dialog", {
      name: "Create PivotTable",
    });
    expect(within(dialog).getByTestId("pivot-table-source").textContent)
      .toBe("=Sheet1!$A$1:$C$3");
    expect(within(dialog).queryByText("Initial field layout")).toBeNull();
    expect(within(dialog).queryByText("Region")).toBeNull();
    expect(within(dialog).queryByText("Units")).toBeNull();
    expect(within(dialog).queryByText("Sales")).toBeNull();
    expect(within(dialog).queryByText("Rows")).toBeNull();
    expect(within(dialog).queryByText("Values")).toBeNull();

    await user.click(
      within(dialog).getByTestId("create-pivot-table-submit"),
    );

    await waitFor(() => {
      expect(within(container).getAllByTestId("sheet-tab")).toHaveLength(2);
      expect(
        within(container).getByTestId("pivot-table-field-list"),
      ).toBeTruthy();
    });
    act(() => populateActivePivotWithAutomaticFields());

    const destinationSheet = getActiveSheet();
    expect(
      unwrapCellValue(getCellData(destinationSheet.id, 0, 0)?.value ?? null),
    ).toBe("Region");
    expect(
      unwrapCellValue(getCellData(destinationSheet.id, 1, 2)?.value ?? null),
    ).toBe(20);
    expect(
      (within(container).getByTestId("active-cell-label") as HTMLInputElement).value,
    ).toBe("A1");
    expect(
      within(container).getByTestId("pivot-table-grid-overlay"),
    ).toBeTruthy();
    expect(
      within(container).getAllByTestId("pivot-table-outline-frame"),
    ).not.toHaveLength(0);
    const getGridRegionHeader = () => within(container).getByTestId(
      "pivot-table-field-header-anchor-0-0",
    );
    act(() => {
      setActiveCell({ row: 1, col: 2 });
    });
    await waitFor(() => {
      expect(
        (within(container).getByTestId("active-cell-label") as HTMLInputElement).value,
      ).toBe("C2");
    });
    expect(getGridRegionHeader().getAttribute("aria-haspopup")).toBe("dialog");

    const fieldList = within(container).getByRole("complementary", {
      name: "PivotTable fields",
    });
    expect(within(fieldList).getAllByText("Region")).toHaveLength(2);
    expect(within(fieldList).getByText("Sum of Units")).toBeTruthy();
    expect(within(fieldList).getByText("Sum of Sales")).toBeTruthy();
    expect(
      within(fieldList).getByRole("heading", { name: "Filters" }),
    ).toBeTruthy();
    expect(
      within(fieldList).getByRole("heading", { name: "Columns" }),
    ).toBeTruthy();

    act(() => {
      getSpreadsheetRuntime().engine.setCellInput(sourceSheet.id, 1, 2, "25");
    });
    expect(
      unwrapCellValue(getCellData(destinationSheet.id, 1, 2)?.value ?? null),
    ).toBe(20);
    await user.click(
      within(fieldList).getByRole("button", { name: "PivotTable actions" }),
    );
    await user.click(
      within(document.body).getByRole("menuitem", { name: "Refresh" }),
    );
    await waitFor(() => {
      expect(
        unwrapCellValue(getCellData(destinationSheet.id, 1, 2)?.value ?? null),
      ).toBe(25);
      expect(
        within(document.body).queryByTestId("pivot-table-command-menu"),
      ).toBeNull();
    });

    await user.click(
      within(fieldList).getByRole("button", { name: "PivotTable actions" }),
    );
    const automaticRefresh = within(document.body).getByRole(
      "menuitemcheckbox",
      { name: "Refresh automatically when source changes" },
    );
    expect(automaticRefresh.getAttribute("aria-checked")).toBe("false");
    await user.click(automaticRefresh);
    await waitFor(() => {
      expect(
        Object.values(getSpreadsheetRuntime().engine.getPivotSources())[0]
          ?.refreshPolicy,
      ).toBe("onSourceChange");
    });

    act(() => {
      getSpreadsheetRuntime().engine.setCellInput(sourceSheet.id, 1, 2, "27");
    });
    await waitFor(() => {
      expect(
        unwrapCellValue(getCellData(destinationSheet.id, 1, 2)?.value ?? null),
      ).toBe(27);
    });

    await user.click(
      within(fieldList).getByRole("button", { name: "PivotTable actions" }),
    );
    const enabledAutomaticRefresh = within(document.body).getByRole(
      "menuitemcheckbox",
      { name: "Refresh automatically when source changes" },
    );
    expect(enabledAutomaticRefresh.getAttribute("aria-checked")).toBe("true");
    await user.click(enabledAutomaticRefresh);
    await waitFor(() => {
      expect(
        Object.values(getSpreadsheetRuntime().engine.getPivotSources())[0]
          ?.refreshPolicy,
      ).toBe("manual");
    });
    act(() => {
      getSpreadsheetRuntime().engine.setCellInput(sourceSheet.id, 1, 2, "25");
    });
    expect(
      unwrapCellValue(getCellData(destinationSheet.id, 1, 2)?.value ?? null),
    ).toBe(27);

    await user.click(
      within(fieldList).getByRole("button", { name: "PivotTable actions" }),
    );
    await user.click(
      within(document.body).getByRole("menuitem", { name: "Refresh All" }),
    );
    await waitFor(() => {
      expect(
        unwrapCellValue(getCellData(destinationSheet.id, 1, 2)?.value ?? null),
      ).toBe(25);
    });

    fireEvent.click(getGridRegionHeader());
    let gridFieldMenu = within(document.body).getByRole("dialog", {
      name: "Pivot field menu for Region",
    });
    expect(
      (within(container).getByTestId("active-cell-label") as HTMLInputElement).value,
    ).toBe("C2");
    await user.click(
      within(gridFieldMenu).getByTestId(
        "pivot-table-grid-sort-descending",
      ),
    );
    await waitFor(() => {
      expect(
        unwrapCellValue(getCellData(destinationSheet.id, 1, 0)?.value ?? null),
      ).toBe("West");
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable("pivot-table-1")
          ?.definition.sort,
      ).toEqual([{
        fieldId: "pivot-source-1:field:1",
        direction: "descending",
        by: { kind: "label" },
      }]);
      expect(getGridRegionHeader().dataset.sortDirection).toBe("descending");
      expect(
        within(document.body).queryByTestId("pivot-table-grid-field-menu"),
      ).toBeNull();
    });

    expect(getGridRegionHeader().dataset.filterActive).toBe("false");
    fireEvent.click(getGridRegionHeader());
    gridFieldMenu = within(document.body).getByRole("dialog", {
      name: "Pivot field menu for Region",
    });
    await user.selectOptions(
      within(gridFieldMenu).getByRole("combobox", {
        name: "Label Filters…",
      }),
      "beginsWith",
    );
    await waitFor(() => {
      expect(
        within(document.body).queryByTestId("pivot-table-grid-field-menu"),
      ).toBeNull();
    });
    const labelFilterDialog = within(document.body).getByRole("dialog", {
      name: "Label filter for Region",
    });
    expect(
      (within(labelFilterDialog).getByRole("combobox", {
        name: "Condition",
      }) as HTMLSelectElement).value,
    ).toBe("beginsWith");
    const labelFilterValue = within(labelFilterDialog).getByRole("textbox", {
      name: "Value",
    });
    await waitFor(() => {
      expect(document.activeElement).toBe(labelFilterValue);
    });
    await expectTabFocusContained(
      user,
      within(labelFilterDialog).getByRole("combobox", {
        name: "Condition",
      }),
      within(labelFilterDialog).getByRole("button", { name: "Cancel" }),
    );
    await user.type(
      labelFilterValue,
      "E",
    );
    await user.click(
      within(labelFilterDialog).getByTestId("pivot-table-label-filter-apply"),
    );
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable("pivot-table-1")
          ?.definition.filters,
      ).toEqual([expect.objectContaining({
        kind: "label",
        fieldId: "pivot-source-1:field:1",
        operator: "beginsWith",
        value: "E",
      })]);
      expect(
        unwrapCellValue(getCellData(destinationSheet.id, 1, 0)?.value ?? null),
      ).toBe("East");
      expect(getGridRegionHeader().dataset.filterActive).toBe("true");
      expect(
        within(document.body).queryByTestId(
          "pivot-table-label-filter-dialog",
        ),
      ).toBeNull();
    });

    fireEvent.click(getGridRegionHeader());
    gridFieldMenu = within(document.body).getByRole("dialog", {
      name: "Pivot field menu for Region",
    });
    await user.click(
      within(gridFieldMenu).getByTestId(
        "pivot-table-grid-clear-field-filter",
      ),
    );
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable("pivot-table-1")
          ?.definition.filters,
      ).toEqual([]);
      expect(
        unwrapCellValue(getCellData(destinationSheet.id, 1, 0)?.value ?? null),
      ).toBe("West");
      expect(getGridRegionHeader().dataset.filterActive).toBe("false");
      expect(
        within(document.body).queryByTestId("pivot-table-grid-field-menu"),
      ).toBeNull();
    });

    fireEvent.click(getGridRegionHeader());
    gridFieldMenu = within(document.body).getByRole("dialog", {
      name: "Pivot field menu for Region",
    });
    await user.selectOptions(
      within(gridFieldMenu).getByRole("combobox", {
        name: "Value Filters…",
      }),
      "value:greaterThan",
    );
    const valueFilterDialog = within(document.body).getByRole("dialog", {
      name: "Value filter for Region",
    });
    const valueFilterValue = within(valueFilterDialog).getByRole("textbox", {
      name: "Value",
    });
    await waitFor(() => {
      expect(document.activeElement).toBe(valueFilterValue);
    });
    await expectTabFocusContained(
      user,
      within(valueFilterDialog).getByRole("combobox", {
        name: "Value field",
      }),
      within(valueFilterDialog).getByRole("button", { name: "Cancel" }),
    );
    await user.selectOptions(
      within(valueFilterDialog).getByRole("combobox", {
        name: "Value field",
      }),
      "pivot-source-1:measure:2",
    );
    expect(
      (within(valueFilterDialog).getByRole("combobox", {
        name: "Condition",
      }) as HTMLSelectElement).value,
    ).toBe("greaterThan");
    await user.type(
      valueFilterValue,
      "25",
    );
    await user.click(
      within(valueFilterDialog).getByTestId("pivot-table-value-filter-apply"),
    );
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable("pivot-table-1")
          ?.definition.filters,
      ).toEqual([expect.objectContaining({
        kind: "value",
        fieldId: "pivot-source-1:field:1",
        measureId: "pivot-source-1:measure:2",
        operator: "greaterThan",
      })]);
      expect(
        unwrapCellValue(getCellData(destinationSheet.id, 1, 0)?.value ?? null),
      ).toBe("West");
      expect(
        unwrapCellValue(getCellData(destinationSheet.id, 2, 0)?.value ?? null),
      ).toBe("Grand Total");
      expect(getGridRegionHeader().dataset.filterActive).toBe("true");
      expect(
        within(document.body).queryByTestId(
          "pivot-table-value-filter-dialog",
        ),
      ).toBeNull();
    });

    fireEvent.click(getGridRegionHeader());
    gridFieldMenu = within(document.body).getByRole("dialog", {
      name: "Pivot field menu for Region",
    });
    await user.click(
      within(gridFieldMenu).getByTestId(
        "pivot-table-grid-clear-field-filter",
      ),
    );
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable("pivot-table-1")
          ?.definition.filters,
      ).toEqual([]);
      expect(
        unwrapCellValue(getCellData(destinationSheet.id, 1, 0)?.value ?? null),
      ).toBe("West");
      expect(getGridRegionHeader().dataset.filterActive).toBe("false");
    });

    fireEvent.click(getGridRegionHeader());
    gridFieldMenu = within(document.body).getByRole("dialog", {
      name: "Pivot field menu for Region",
    });
    await user.selectOptions(
      within(gridFieldMenu).getByRole("combobox", {
        name: "Value Filters…",
      }),
      "rank:bottom",
    );
    const rankFilterDialog = within(document.body).getByRole("dialog", {
      name: "Top 10 filter for Region",
    });
    expect(
      (within(rankFilterDialog).getByRole("combobox", {
        name: "Top or bottom",
      }) as HTMLSelectElement).value,
    ).toBe("bottom");
    const rankCount = within(rankFilterDialog).getByRole("spinbutton", {
      name: "Number of items",
    });
    await waitFor(() => {
      expect(document.activeElement).toBe(rankCount);
    });
    await expectTabFocusContained(
      user,
      within(rankFilterDialog).getByRole("combobox", {
        name: "Top or bottom",
      }),
      within(rankFilterDialog).getByTestId("pivot-table-rank-filter-apply"),
    );
    await user.clear(rankCount);
    await user.type(rankCount, "1");
    await user.selectOptions(
      within(rankFilterDialog).getByRole("combobox", {
        name: "Value field",
      }),
      "pivot-source-1:measure:2",
    );
    await user.click(
      within(rankFilterDialog).getByTestId("pivot-table-rank-filter-apply"),
    );
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable("pivot-table-1")
          ?.definition.filters,
      ).toEqual([expect.objectContaining({
        kind: "rank",
        fieldId: "pivot-source-1:field:1",
        measureId: "pivot-source-1:measure:2",
        direction: "bottom",
        count: 1,
      })]);
      expect(
        unwrapCellValue(getCellData(destinationSheet.id, 1, 0)?.value ?? null),
      ).toBe("East");
      expect(
        unwrapCellValue(getCellData(destinationSheet.id, 2, 0)?.value ?? null),
      ).toBe("Grand Total");
      expect(
        unwrapCellValue(getCellData(destinationSheet.id, 2, 2)?.value ?? null),
      ).toBe(25);
      expect(getGridRegionHeader().dataset.filterActive).toBe("true");
      expect(
        within(document.body).queryByTestId("pivot-table-rank-filter-dialog"),
      ).toBeNull();
    });

    fireEvent.click(getGridRegionHeader());
    gridFieldMenu = within(document.body).getByRole("dialog", {
      name: "Pivot field menu for Region",
    });
    await user.click(
      within(gridFieldMenu).getByTestId(
        "pivot-table-grid-clear-field-filter",
      ),
    );
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable("pivot-table-1")
          ?.definition.filters,
      ).toEqual([]);
      expect(
        unwrapCellValue(getCellData(destinationSheet.id, 1, 0)?.value ?? null),
      ).toBe("West");
      expect(getGridRegionHeader().dataset.filterActive).toBe("false");
    });

    fireEvent.click(getGridRegionHeader());
    gridFieldMenu = within(document.body).getByRole("dialog", {
      name: "Pivot field menu for Region",
    });
    expect(
      within(gridFieldMenu).getByPlaceholderText("Search values"),
    ).toBeTruthy();
    const eastMember = within(gridFieldMenu).getByTestId(
      "pivot-table-grid-filter-member-0",
    );
    await user.click(within(eastMember).getByRole("checkbox"));
    await user.click(
      within(gridFieldMenu).getByTestId("pivot-table-grid-filter-apply"),
    );
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable("pivot-table-1")
          ?.definition.filters,
      ).toEqual([expect.objectContaining({
        kind: "axisItems",
        fieldId: "pivot-source-1:field:1",
        mode: "include",
        items: ["West"],
      })]);
      expect(
        unwrapCellValue(getCellData(destinationSheet.id, 1, 0)?.value ?? null),
      ).toBe("West");
      expect(
        unwrapCellValue(getCellData(destinationSheet.id, 2, 0)?.value ?? null),
      ).toBe("Grand Total");
      expect(getGridRegionHeader().dataset.filterActive).toBe("true");
      const filtersArea = within(fieldList).getByRole("heading", {
        name: "Filters",
      }).closest("section")!;
      expect(
        within(filtersArea).queryByTestId(/pivot-area-item-/),
      ).toBeNull();
    });

    fireEvent.click(getGridRegionHeader());
    gridFieldMenu = within(document.body).getByRole("dialog", {
      name: "Pivot field menu for Region",
    });
    await user.click(
      within(gridFieldMenu).getByTestId(
        "pivot-table-grid-clear-field-filter",
      ),
    );
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable("pivot-table-1")
          ?.definition.filters,
      ).toEqual([]);
      expect(getGridRegionHeader().dataset.filterActive).toBe("false");
    });

    dragPivotField(
      within(fieldList).getByTestId(
        "pivot-drag-item-pivot-source-1:field:1",
      ),
      within(fieldList).getByTestId("pivot-area-columns"),
    );
    await waitFor(() => {
      const columnsArea = within(fieldList).getByRole("heading", {
        name: "Columns",
      })
        .closest("section")!;
      const rowsArea = within(fieldList).getByRole("heading", { name: "Rows" })
        .closest("section")!;
      expect(within(columnsArea).getByText("Region")).toBeTruthy();
      expect(within(rowsArea).queryByText("Region")).toBeNull();
    });

    dragPivotField(
      within(fieldList).getByTestId(
        "pivot-drag-item-pivot-source-1:measure:2",
      ),
      within(fieldList).getByTestId(
        "pivot-area-item-pivot-source-1:measure:1",
      ),
    );
    const valuesArea = within(fieldList).getByRole("heading", { name: "Values" })
      .closest("section")!;
    await waitFor(() => {
      expect(valuesArea.textContent!.indexOf("Sum of Sales"))
        .toBeLessThan(valuesArea.textContent!.indexOf("Sum of Units"));
    });

    let fieldActionsMenu = await openPivotFieldActions(
      user,
      fieldList,
      "pivot-source-1:measure:2",
    );
    await user.click(
      within(fieldActionsMenu).getByRole("menuitem", {
        name: "Value Field Settings for Sum of Sales",
      }),
    );
    const valueFieldSettings = within(document.body).getByRole("dialog", {
      name: "Value Field Settings",
    });
    const customName = within(valueFieldSettings).getByRole("textbox", {
      name: "Custom name",
    });
    const saveValueSettings = within(valueFieldSettings).getByRole("button", {
      name: "Save",
    });
    await waitFor(() => {
      expect(document.activeElement).toBe(customName);
    });
    await user.tab({ shift: true });
    expect(document.activeElement).toBe(saveValueSettings);
    await user.tab();
    expect(document.activeElement).toBe(customName);
    expect((customName as HTMLInputElement).value).toBe("Sum of Sales");
    await user.clear(customName);
    await user.click(
      within(valueFieldSettings).getByTestId(
        "pivot-table-measure-caption-submit",
      ),
    );
    expect(within(valueFieldSettings).getByRole("alert").textContent).toBe(
      "Enter a value-field name between 1 and 255 characters.",
    );
    await user.type(customName, "Net Sales");
    await user.click(
      within(valueFieldSettings).getByTestId(
        "pivot-table-measure-display-format-button",
      ),
    );
    const numberFormatMenu = within(document.body).getByRole("menu", {
      name: "Number format options",
    });
    await user.click(
      within(numberFormatMenu).getByRole("menuitemradio", {
        name: /^Currency\$/,
      }),
    );
    await user.click(
      within(valueFieldSettings).getByTestId(
        "pivot-table-measure-caption-submit",
      ),
    );
    await waitFor(() => {
      expect(within(fieldList).getByText("Net Sales")).toBeTruthy();
      expect(
        within(document.body).queryByTestId(
          "pivot-table-value-field-settings-dialog",
        ),
      ).toBeNull();
    });
    expect(
      getSpreadsheetRuntime()
        .engine.getPivotTable("pivot-table-1")
        ?.definition.measures.find((measure) => measure.caption === "Net Sales")
        ?.displayFormat,
    ).toBe("$#,##0.00");

    fieldActionsMenu = await openPivotFieldActions(
      user,
      fieldList,
      "pivot-source-1:measure:2",
    );
    await user.click(
      within(fieldActionsMenu).getByRole("menuitem", {
        name: "Value Field Settings for Net Sales",
      }),
    );
    const customFormatSettings = within(document.body).getByRole("dialog", {
      name: "Value Field Settings",
    });
    await user.click(
      within(customFormatSettings).getByTestId(
        "pivot-table-measure-display-format-button",
      ),
    );
    await user.click(
      within(document.body).getByRole("menuitem", {
        name: "Custom format ...",
      }),
    );
    const customFormatInput = within(customFormatSettings).getByRole(
      "textbox",
      { name: "Format pattern" },
    );
    await user.clear(customFormatInput);
    await user.type(customFormatInput, "#,##0.000");
    await user.click(
      within(customFormatSettings).getByTestId(
        "pivot-table-measure-caption-submit",
      ),
    );
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable("pivot-table-1")
          ?.definition.measures.find(
            (measure) => measure.caption === "Net Sales",
          )
          ?.displayFormat,
      ).toBe("#,##0.000");
    });

    expect(
      within(fieldList).queryByRole("combobox", {
        name: "Summarize Net Sales by",
      }),
    ).toBeNull();
    const configureNetSales = within(fieldList).getByTestId(
      "pivot-configure-pivot-source-1:measure:2",
    );
    expect(configureNetSales.getAttribute("aria-expanded")).toBe("false");
    await user.click(configureNetSales);
    expect(configureNetSales.getAttribute("aria-expanded")).toBe("true");
    await user.selectOptions(
      within(fieldList).getByRole("combobox", {
        name: "Summarize Net Sales by",
      }),
      "average",
    );
    await waitFor(() => {
      expect(within(fieldList).getByText("Net Sales")).toBeTruthy();
      expect(within(fieldList).queryByText("Average of Sales")).toBeNull();
    });

    dragPivotField(
      within(fieldList).getByTestId(
        "pivot-drag-field-pivot-source-1:field:1",
      ),
      within(fieldList).getByTestId("pivot-area-filters"),
    );
    await waitFor(() => {
      const filtersArea = within(fieldList).getByRole("heading", {
        name: "Filters",
      })
        .closest("section")!;
      expect(within(filtersArea).getByText("Region")).toBeTruthy();
    });

    const filtersArea = within(fieldList).getByRole("heading", {
      name: "Filters",
    })
      .closest("section")!;
    const regionActionsButton = within(filtersArea).getByTestId(
      "pivot-actions-pivot-table-1:filter:1",
    );
    const gridFilterButton = within(container).getByTestId(
      "pivot-table-filter-anchor-pivot-table-1:filter:1",
    );
    await user.click(gridFilterButton);
    expect(
      getSpreadsheetRuntime()
        .session.pivotTables.getActiveGridFilterMenuTarget(),
    ).toEqual({
      fieldId: "pivot-source-1:field:1",
      filterId: "pivot-table-1:filter:1",
      pivotTableId: "pivot-table-1",
    });
    let filterDialog = within(document.body).getByRole("dialog", {
      name: "Filter Region",
    });
    const filterSearch = within(filterDialog).getByRole("searchbox", {
      name: "Search Region values",
    });
    await user.type(filterSearch, "West");
    expect(within(filterDialog).getByLabelText("West")).toBeTruthy();
    expect(within(filterDialog).queryByLabelText("East")).toBeNull();
    await user.clear(filterSearch);
    await user.click(within(filterDialog).getByLabelText("West"));
    await user.click(
      within(filterDialog).getByTestId("pivot-table-filter-apply"),
    );
    await waitFor(() => {
      expect(
        within(document.body).queryByTestId("pivot-table-filter-menu"),
      ).toBeNull();
      expect(regionActionsButton.dataset.filterActive).toBe("true");
      expect(gridFilterButton.dataset.filterActive).toBe("true");
      expect(
        getSpreadsheetRuntime()
          .session.pivotTables.getActiveGridFilterMenuTarget(),
      ).toBeNull();
    });

    act(() => {
      getSpreadsheetRuntime().engine.setCellInput(
        destinationSheet.id,
        0,
        5,
        "BLOCK",
      );
    });
    await user.click(gridFilterButton);
    filterDialog = within(document.body).getByRole("dialog", {
      name: "Filter Region",
    });
    await user.click(
      within(filterDialog).getByRole("button", { name: "Clear filter" }),
    );
    expect(within(filterDialog).getByRole("alert").textContent).toBe(
      "The PivotTable field layout could not be updated.",
    );
    expect(
      within(document.body).getByTestId("pivot-table-filter-menu"),
    ).toBeTruthy();
    act(() => {
      getSpreadsheetRuntime().engine.setCellInput(
        destinationSheet.id,
        0,
        5,
        "",
      );
    });
    await user.click(
      within(filterDialog).getByRole("button", { name: "Cancel" }),
    );
    expect(
      getSpreadsheetRuntime()
        .session.pivotTables.getActiveGridFilterMenuTarget(),
    ).toBeNull();

    fieldActionsMenu = await openPivotFieldActions(
      user,
      filtersArea,
      "pivot-table-1:filter:1",
    );
    await user.click(
      within(fieldActionsMenu).getByRole("menuitem", {
        name: "Filter Region",
      }),
    );
    filterDialog = within(document.body).getByRole("dialog", {
      name: "Filter Region",
    });
    expect(
      (within(filterDialog).getByLabelText("East") as HTMLInputElement).checked,
    ).toBe(true);
    expect(
      (within(filterDialog).getByLabelText("West") as HTMLInputElement).checked,
    ).toBe(false);
    await user.click(
      within(filterDialog).getByRole("button", { name: "Clear filter" }),
    );
    await waitFor(() => {
      expect(regionActionsButton.dataset.filterActive).toBe("false");
    });

    fieldActionsMenu = await openPivotFieldActions(
      user,
      filtersArea,
      "pivot-table-1:filter:1",
    );
    await user.click(
      within(fieldActionsMenu).getByRole("menuitem", {
        name: "Remove Region",
      }),
    );
    await waitFor(() => {
      expect(within(filtersArea).queryByText("Region")).toBeNull();
    });

    fieldActionsMenu = await openPivotFieldActions(
      user,
      fieldList,
      "pivot-source-1:measure:1",
    );
    await user.click(
      within(fieldActionsMenu).getByRole("menuitem", {
        name: "Remove Sum of Units",
      }),
    );
    await waitFor(() => {
      expect(within(fieldList).queryByText("Sum of Units")).toBeNull();
    });
    fieldActionsMenu = await openPivotFieldActions(
      user,
      fieldList,
      "pivot-source-1:measure:2",
    );
    expect(
      (within(fieldActionsMenu).getByRole("menuitem", {
        name: "Remove Net Sales",
      }) as HTMLButtonElement).disabled,
    ).toBe(false);

    await user.click(
      within(fieldList).getByRole("button", { name: "PivotTable actions" }),
    );
    await user.click(
      within(document.body).getByRole("menuitem", {
        name: "Change Data Source…",
      }),
    );
    const changeSourceDialog = within(document.body).getByRole("dialog", {
      name: "Change PivotTable Data Source",
    });
    expect(
      (within(changeSourceDialog).getByRole("combobox", {
        name: "Source worksheet",
      }) as HTMLSelectElement).value,
    ).toBe(sourceSheet.id);
    const sourceRange = within(changeSourceDialog).getByRole("textbox", {
      name: "Source range",
    });
    expect((sourceRange as HTMLInputElement).value).toBe("A1:C3");
    await user.clear(sourceRange);
    await user.click(
      within(changeSourceDialog).getByTestId(
        "change-pivot-table-source-submit",
      ),
    );
    expect(within(changeSourceDialog).getByRole("alert").textContent).toBe(
      "Choose a worksheet range with valid, unique headers and at least one data row.",
    );
    expect(
      Object.values(
        getSpreadsheetRuntime().engine.getPivotSources(),
      )[0],
    ).toMatchObject({
      kind: "range",
      range: {
        start: { row: 0, col: 0 },
        end: { row: 2, col: 2 },
      },
    });
    await user.type(sourceRange, "E1:G3");
    await user.click(
      within(changeSourceDialog).getByTestId(
        "change-pivot-table-source-submit",
      ),
    );
    await waitFor(() => {
      expect(
        within(document.body).queryByTestId(
          "change-pivot-table-source-dialog",
        ),
      ).toBeNull();
      expect(
        within(fieldList).getByText("=Sheet1!$E$1:$G$3"),
      ).toBeTruthy();
    });
    expect(
      Object.values(
        getSpreadsheetRuntime().engine.getPivotSources(),
      )[0],
    ).toMatchObject({
      kind: "range",
      sheetId: sourceSheet.id,
      range: {
        start: { row: 0, col: 4 },
        end: { row: 2, col: 6 },
      },
      fieldIds: [
        "pivot-source-1:field:3",
        "pivot-source-1:field:1",
        "pivot-source-1:field:2",
      ],
    });

    const confirmDelete = vi.spyOn(window, "confirm").mockReturnValue(true);
    await user.click(
      within(fieldList).getByRole("button", { name: "PivotTable actions" }),
    );
    await user.click(
      within(document.body).getByRole("menuitem", {
        name: "Delete PivotTable",
      }),
    );
    expect(confirmDelete).toHaveBeenCalledWith(
      "Delete \"PivotTable1\"? You can undo this action.",
    );
    await waitFor(() => {
      expect(
        within(container).queryByTestId("pivot-table-field-list"),
      ).toBeNull();
      expect(getCellData(destinationSheet.id, 0, 0)).toBeUndefined();
    });

    act(() => undo());
    await waitFor(() => {
      expect(
        within(container).getByTestId("pivot-table-field-list"),
      ).toBeTruthy();
      expect(
        Object.values(
          getSpreadsheetRuntime().engine.getPivotSources(),
        )[0],
      ).toMatchObject({
        kind: "range",
        range: {
          start: { row: 0, col: 4 },
          end: { row: 2, col: 6 },
        },
      });
    });

    act(() => redo());
    await waitFor(() => {
      expect(
        within(container).queryByTestId("pivot-table-field-list"),
      ).toBeNull();
      expect(getCellData(destinationSheet.id, 0, 0)).toBeUndefined();
    });
  }, 10_000);

  it("contains PivotTable field-menu focus, restores its trigger, and explains active conditions", async () => {
    const user = userEvent.setup();
    const pivotTableId = "pivot-table-focus-test";
    const fieldId = "field-region";
    const measureId = "measure-sales";
    const axisField: SpreadsheetPivotTableAxisFieldReadModel = {
      clearFiltersCommand: {
        kind: "clearPivotTableFieldFilters",
        pivotTableId,
        fieldId,
      },
      isFiltered: true,
      sortOptionId: "none",
      sortOptions: [{
        id: "none",
        kind: "none",
        command: {
          kind: "clearPivotTableFieldSort",
          pivotTableId,
          fieldId,
        },
      }, {
        id: "label:ascending",
        kind: "label",
        direction: "ascending",
        command: {
          kind: "setPivotTableFieldSort",
          pivotTableId,
          fieldId,
          direction: "ascending",
          by: { kind: "label" },
        },
      }, {
        id: "label:descending",
        kind: "label",
        direction: "descending",
        command: {
          kind: "setPivotTableFieldSort",
          pivotTableId,
          fieldId,
          direction: "descending",
          by: { kind: "label" },
        },
      }],
      labelFilter: {
        isActive: true,
        operator: "beginsWith",
        value: "E",
        applyCommand: {
          kind: "setPivotTableFieldLabelFilter",
          pivotTableId,
          fieldId,
          operator: "beginsWith",
          value: "E",
        },
        clearCommand: {
          kind: "clearPivotTableFieldLabelFilter",
          pivotTableId,
          fieldId,
        },
      },
      valueFilter: {
        isActive: true,
        measureId,
        measures: [{ id: measureId, label: "Sum of Sales" }],
        operator: "between",
        value: "20",
        secondValue: "40",
        applyCommand: {
          kind: "setPivotTableFieldValueFilter",
          pivotTableId,
          fieldId,
          measureId,
          operator: "between",
          value: "20",
          secondValue: "40",
        },
        clearCommand: {
          kind: "clearPivotTableFieldValueFilter",
          pivotTableId,
          fieldId,
        },
      },
      rankFilter: {
        isActive: true,
        measureId,
        measures: [{ id: measureId, label: "Sum of Sales" }],
        direction: "bottom",
        count: 3,
        applyCommand: {
          kind: "setPivotTableFieldRankFilter",
          pivotTableId,
          fieldId,
          measureId,
          direction: "bottom",
          count: "3",
        },
        clearCommand: {
          kind: "clearPivotTableFieldRankFilter",
          pivotTableId,
          fieldId,
        },
      },
    };

    function FieldMenuFocusHarness() {
      const [open, setOpen] = useState(false);
      return (
        <>
          <button
            type="button"
            data-testid="pivot-field-menu-focus-trigger"
            onClick={() => setOpen(true)}
          >
            Region menu
          </button>
          {open ? (
            <PivotTableGridFieldMenu
              anchorRect={new DOMRect(40, 40, 20, 20)}
              axisField={axisField}
              fieldLabel="Region"
              onClose={() => setOpen(false)}
              onCommand={() => {
                throw new Error("No command expected in focus test");
              }}
              onOpenLabelFilter={() => {}}
              onOpenRankFilter={() => {}}
              onOpenValueFilter={() => {}}
            />
          ) : null}
        </>
      );
    }

    const { container } = render(<FieldMenuFocusHarness />);
    const trigger = within(container).getByTestId(
      "pivot-field-menu-focus-trigger",
    );
    await user.click(trigger);
    const menu = within(document.body).getByRole("dialog", {
      name: "Pivot field menu for Region",
    });
    const firstControl = within(menu).getByTestId(
      "pivot-table-grid-sort-ascending",
    );
    const lastControl = within(menu).getByTestId(
      "pivot-table-grid-filter-cancel",
    );

    await waitFor(() => {
      expect(document.activeElement).toBe(firstControl);
    });
    expect(menu.getAttribute("aria-modal")).toBe("true");
    expect(
      within(menu).getByTestId("pivot-table-grid-label-filter-summary")
        .textContent,
    ).toBe("Label: Begins with “E”");
    expect(
      within(menu).getByTestId("pivot-table-grid-value-filter-summary")
        .textContent,
    ).toBe("Value: Sum of Sales · Between 20 and 40");
    expect(
      within(menu).getByTestId("pivot-table-grid-rank-filter-summary")
        .textContent,
    ).toBe("Rank: Bottom 3 items · Sum of Sales");

    lastControl.focus();
    await user.tab();
    expect(document.activeElement).toBe(firstControl);
    await user.tab({ shift: true });
    expect(document.activeElement).toBe(lastControl);

    await user.keyboard("{Escape}");
    await waitFor(() => {
      expect(
        within(document.body).queryByTestId(
          "pivot-table-grid-field-menu",
        ),
      ).toBeNull();
      expect(document.activeElement).toBe(trigger);
    });
  });

  it("adds and configures another instance of a field in PivotTable Values", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({
      persistence: null,
      rows: 20,
      cols: 10,
      displayLanguage: "en",
    });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);
    let pivotTableId = "";
    let destinationSheetId = "";

    act(() => {
      [
        ["Region", "Units", "Sales"],
        ["East", "2", "20"],
        ["West", "3", "30"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => {
          setCellInput(rowIndex, colIndex, value);
        });
      });
      setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
      const created = createAutomaticPivot();
      if (!created.ok) throw new Error("Expected PivotTable creation");
      pivotTableId = created.pivotTable.id;
      destinationSheetId = created.pivotTable.sheetId;
    });

    const fieldList = await within(container).findByRole("complementary", {
      name: "PivotTable fields",
    });
    const addSales = within(fieldList).getByTestId(
      "pivot-add-pivot-source-1:field:3",
    );
    expect(
      within(addSales).getByRole("option", {
        name: "Values (add another)",
      }),
    ).toBeTruthy();

    await user.selectOptions(addSales, "values");
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable(pivotTableId)
          ?.definition.measures,
      ).toMatchObject([
        { id: "pivot-source-1:measure:1", caption: "Sum of Units" },
        { id: "pivot-source-1:measure:2", caption: "Sum of Sales" },
        { id: "pivot-source-1:measure:3", caption: "Sum of Sales2" },
      ]);
      expect(
        unwrapCellValue(
          getCellData(destinationSheetId, 0, 3)?.value ?? null,
        ),
      ).toBe("Sum of Sales2");
      expect(
        unwrapCellValue(
          getCellData(destinationSheetId, 1, 3)?.value ?? null,
        ),
      ).toBe(20);
    });

    const fieldActionsMenu = await openPivotFieldActions(
      user,
      fieldList,
      "pivot-source-1:measure:3",
    );
    await user.click(
      within(fieldActionsMenu).getByRole("menuitem", {
        name: "Value Field Settings for Sum of Sales2",
      }),
    );
    const settings = within(document.body).getByRole("dialog", {
      name: "Value Field Settings",
    });
    const customName = within(settings).getByRole("textbox", {
      name: "Custom name",
    });
    await user.clear(customName);
    await user.type(customName, "Sum of Sales");
    await user.click(
      within(settings).getByTestId("pivot-table-measure-caption-submit"),
    );
    expect((await within(settings).findByRole("alert")).textContent).toBe(
      "Use a unique value-field name.",
    );

    const showValuesAs = within(settings).getByRole("combobox", {
      name: "Show values as",
    }) as HTMLSelectElement;
    expect(showValuesAs.value).toBe("normal");
    expect(within(showValuesAs).getByRole("option", {
      name: "% of Grand Total",
    })).toBeTruthy();
    expect(within(showValuesAs).getByRole("option", {
      name: "% of Row Total",
    })).toBeTruthy();
    expect(within(showValuesAs).getByRole("option", {
      name: "% of Column Total",
    })).toBeTruthy();
    expect(within(showValuesAs).getByRole("option", {
      name: "% of Parent Row Total",
    })).toBeTruthy();
    expect(within(showValuesAs).getByRole("option", {
      name: "% of Parent Column Total",
    })).toBeTruthy();
    expect(within(showValuesAs).getByRole("option", {
      name: "Difference From",
    })).toBeTruthy();
    expect(within(showValuesAs).getByRole("option", {
      name: "% Difference From",
    })).toBeTruthy();
    expect(within(showValuesAs).getByRole("option", {
      name: "Running Total",
    })).toBeTruthy();
    expect(within(showValuesAs).getByRole("option", {
      name: "% Running Total",
    })).toBeTruthy();
    expect(within(showValuesAs).getByRole("option", {
      name: "Rank Smallest to Largest",
    })).toBeTruthy();
    expect(within(showValuesAs).getByRole("option", {
      name: "Rank Largest to Smallest",
    })).toBeTruthy();
    await user.selectOptions(showValuesAs, "percentOfRowTotal");
    expect(
      within(settings).getByTestId(
        "pivot-table-measure-display-format-button",
      ).textContent,
    ).toContain("Percent");
    await user.selectOptions(showValuesAs, "normal");
    expect(
      within(settings).getByTestId(
        "pivot-table-measure-display-format-button",
      ).textContent,
    ).toContain("Percent");
    await user.selectOptions(showValuesAs, "differenceFrom");
    const baseField = within(settings).getByRole("combobox", {
      name: "Base field",
    }) as HTMLSelectElement;
    expect(baseField.value).toBe("pivot-source-1:field:1");
    expect(within(baseField).getByRole("option", {
      name: "Region",
    })).toBeTruthy();
    const baseItem = within(settings).getByRole("combobox", {
      name: "Base item",
    }) as HTMLSelectElement;
    expect(baseItem.value).toBe("previous");
    expect(within(baseItem).getByRole("option", {
      name: "(previous)",
    })).toBeTruthy();
    expect(within(baseItem).getByRole("option", {
      name: "(next)",
    })).toBeTruthy();
    expect(within(baseItem).getByRole("option", {
      name: "East",
    })).toBeTruthy();
    expect(within(baseItem).getByRole("option", {
      name: "West",
    })).toBeTruthy();
    await user.selectOptions(showValuesAs, "percentDifferenceFrom");
    expect(showValuesAs.value).toBe("percentDifferenceFrom");
    expect(within(settings).getByRole("combobox", {
      name: "Base field",
    })).toBeTruthy();
    expect(
      within(settings).getByTestId(
        "pivot-table-measure-display-format-button",
      ).textContent,
    ).toContain("Percent");
    await user.selectOptions(showValuesAs, "runningTotal");
    expect(showValuesAs.value).toBe("runningTotal");
    expect(within(settings).getByRole("combobox", {
      name: "Base field",
    })).toBeTruthy();
    expect(within(settings).queryByRole("combobox", {
      name: "Base item",
    })).toBeNull();
    await user.selectOptions(showValuesAs, "percentRunningTotal");
    expect(showValuesAs.value).toBe("percentRunningTotal");
    expect(within(settings).getByRole("combobox", {
      name: "Base field",
    })).toBeTruthy();
    expect(within(settings).queryByRole("combobox", {
      name: "Base item",
    })).toBeNull();
    expect(
      within(settings).getByTestId(
        "pivot-table-measure-display-format-button",
      ).textContent,
    ).toContain("Percent");
    await user.selectOptions(showValuesAs, "rankSmallestToLargest");
    expect(showValuesAs.value).toBe("rankSmallestToLargest");
    expect(within(settings).getByRole("combobox", {
      name: "Base field",
    })).toBeTruthy();
    expect(within(settings).queryByRole("combobox", {
      name: "Base item",
    })).toBeNull();
    await user.selectOptions(showValuesAs, "rankLargestToSmallest");
    expect(showValuesAs.value).toBe("rankLargestToSmallest");
    expect(within(settings).getByRole("combobox", {
      name: "Base field",
    })).toBeTruthy();
    expect(within(settings).queryByRole("combobox", {
      name: "Base item",
    })).toBeNull();
    await user.selectOptions(showValuesAs, "percentOfParentRowTotal");
    expect(within(settings).queryByRole("combobox", {
      name: "Base field",
    })).toBeNull();

    await user.clear(customName);
    await user.type(customName, "% of Parent Row Total");
    await user.click(
      within(settings).getByTestId("pivot-table-measure-caption-submit"),
    );
    await waitFor(() => {
      expect(
        within(document.body).queryByTestId(
          "pivot-table-value-field-settings-dialog",
        ),
      ).toBeNull();
      expect(within(fieldList).getByText("Sum of Sales")).toBeTruthy();
      expect(
        within(fieldList).getByText("% of Parent Row Total"),
      ).toBeTruthy();
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable(pivotTableId)
          ?.definition.measures[2],
      ).toMatchObject({
        id: "pivot-source-1:measure:3",
        caption: "% of Parent Row Total",
        displayFormat: DISPLAY_FORMAT_PERCENT_VALUE,
        valueCalculation: { kind: "percentOfParentRowTotal" },
      });
      expect(
        unwrapCellValue(
          getCellData(destinationSheetId, 1, 2)?.value ?? null,
        ),
      ).toBe(20);
      expect(
        unwrapCellValue(
          getCellData(destinationSheetId, 1, 3)?.value ?? null,
        ),
      ).toBeCloseTo(0.4);
      expect(
        getCellData(destinationSheetId, 1, 3)?.format?.displayFormat,
      ).toBe(DISPLAY_FORMAT_PERCENT_VALUE);
    });

    act(() => undo());
    await waitFor(() => {
      expect(within(fieldList).getByText("Sum of Sales2")).toBeTruthy();
      expect(
        unwrapCellValue(
          getCellData(destinationSheetId, 1, 3)?.value ?? null,
        ),
      ).toBe(20);
    });
    act(() => undo());
    await waitFor(() => {
      expect(within(fieldList).queryByText("Sum of Sales2")).toBeNull();
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable(pivotTableId)
          ?.definition.measures,
      ).toHaveLength(2);
    });
  });

  it("controls PivotTable grand totals from the field panel with undo and redo", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({
      persistence: null,
      rows: 20,
      cols: 10,
      displayLanguage: "en",
    });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);
    let pivotTableId = "";
    let destinationSheetId = "";

    act(() => {
      [
        ["Region", "Units", "Sales"],
        ["East", "2", "20"],
        ["West", "3", "30"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => {
          setCellInput(rowIndex, colIndex, value);
        });
      });
      setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
      const created = createAutomaticPivot();
      if (!created.ok) throw new Error("Expected PivotTable creation");
      pivotTableId = created.pivotTable.id;
      destinationSheetId = created.pivotTable.sheetId;
    });

    const fieldList = await within(container).findByRole("complementary", {
      name: "PivotTable fields",
    });
    const grandTotalMode = within(fieldList).getByRole("combobox", {
      name: "Grand totals",
    }) as HTMLSelectElement;
    expect(grandTotalMode.value).toBe("rowsAndColumns");
    expect(
      unwrapCellValue(getCellData(destinationSheetId, 3, 0)?.value ?? null),
    ).toBe("Grand Total");

    await user.selectOptions(grandTotalMode, "off");
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable(pivotTableId)
          ?.definition.grandTotalMode,
      ).toBe("off");
      expect(getCellData(destinationSheetId, 3, 0)).toBeUndefined();
      expect(grandTotalMode.value).toBe("off");
    });

    act(() => undo());
    await waitFor(() => {
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 3, 0)?.value ?? null),
      ).toBe("Grand Total");
      expect(grandTotalMode.value).toBe("rowsAndColumns");
    });

    act(() => redo());
    await waitFor(() => {
      expect(getCellData(destinationSheetId, 3, 0)).toBeUndefined();
      expect(grandTotalMode.value).toBe("off");
    });
  });

  it("applies PivotTable style presets and banding from the field panel", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({
      persistence: null,
      rows: 20,
      cols: 10,
      displayLanguage: "en",
    });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);
    let pivotTableId = "";

    act(() => {
      [
        ["Region", "Units", "Sales"],
        ["East", "2", "20"],
        ["West", "3", "30"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => {
          setCellInput(rowIndex, colIndex, value);
        });
      });
      setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
      const created = createAutomaticPivot();
      if (!created.ok) throw new Error("Expected PivotTable creation");
      pivotTableId = created.pivotTable.id;
    });

    const fieldList = await within(container).findByRole("complementary", {
      name: "PivotTable fields",
    });
    const lightGreen = within(fieldList).getByRole("radio", {
      name: "Light green",
    });
    const mediumGreen = within(fieldList).getByRole("radio", {
      name: "Medium green",
    });
    const bandedColumns = within(fieldList).getByRole("checkbox", {
      name: "Banded columns",
    }) as HTMLInputElement;
    expect(lightGreen.getAttribute("aria-checked")).toBe("true");
    expect(bandedColumns.checked).toBe(false);

    await user.click(mediumGreen);
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable(pivotTableId)
          ?.definition.style?.styleId,
      ).toBe("mediumGreen");
      expect(mediumGreen.getAttribute("aria-checked")).toBe("true");
    });

    await user.click(bandedColumns);
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable(pivotTableId)
          ?.definition.style?.bandedColumns,
      ).toBe(true);
      expect(bandedColumns.checked).toBe(true);
    });

    await user.click(within(fieldList).getByRole("radio", { name: "None" }));
    await waitFor(() => {
      expect(bandedColumns.disabled).toBe(true);
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable(pivotTableId)
          ?.definition.style?.styleId,
      ).toBe("none");
    });

    act(() => undo());
    await waitFor(() => {
      expect(mediumGreen.getAttribute("aria-checked")).toBe("true");
      expect(bandedColumns.disabled).toBe(false);
      expect(bandedColumns.checked).toBe(true);
    });
  });

  it("copies displayed PivotTable results through toolbar and context-menu clipboard bridges", async () => {
    const user = userEvent.setup();
    const { clipboard, restore } = installMockBrowserClipboard();
    resetSpreadsheetStore({
      persistence: null,
      rows: 20,
      cols: 10,
      displayLanguage: "en",
    });
    mockGridLayout();

    try {
      const { container } = render(<Spreadsheet />);
      let pivotTableId = "";
      act(() => {
        [
          ["Region", "Units", "Sales"],
          ["East", "2", "20"],
          ["West", "3", "30"],
        ].forEach((row, rowIndex) => {
          row.forEach((value, colIndex) => {
            setCellInput(rowIndex, colIndex, value);
          });
        });
        setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
        const created = createAutomaticPivot();
        if (!created.ok) throw new Error("Expected PivotTable creation");
        pivotTableId = created.pivotTable.id;
        const pivotTable = getSpreadsheetRuntime()
          .engine.getPivotTable(pivotTableId)!;
        const formatted = getSpreadsheetRuntime()
          .engine.updatePivotTableDefinition(pivotTableId, {
            ...pivotTable.definition,
            measures: pivotTable.definition.measures.map((measure, index) => (
              index === 1
                ? { ...measure, displayFormat: "0.00" }
                : measure
            )),
          });
        if (!formatted.ok) throw new Error("Expected PivotTable formatting");
        setSelection({ row: 0, col: 0 }, { row: 3, col: 2 });
      });

      const expectedText = [
        "Region\tSum of Units\tSum of Sales",
        "East\t2\t20.00",
        "West\t3\t30.00",
        "Grand Total\t5\t50.00",
      ].join("\n");
      await user.click(within(container).getByTitle("Copy"));
      expect(clipboard.writeText).toHaveBeenLastCalledWith(expectedText);
      expect(
        getSpreadsheetStoreDebugSnapshot()
          .clipboard?.cells["1,2"]?.materializedValue,
      ).toMatchObject({
        source: {
          kind: "number",
          fractionDigits: 0,
          isPercent: false,
        },
      });

      act(() => {
        setSelection({ row: 0, col: 0 }, { row: 3, col: 2 });
      });
      rightClickCell(container, 1, 1);
      await user.click(
        within(document.body).getByRole("menuitem", { name: "Copy" }),
      );
      expect(clipboard.writeText).toHaveBeenLastCalledWith(expectedText);
      expect(clipboard.writeText).toHaveBeenCalledTimes(2);
    } finally {
      restore();
    }
  });

  it("switches PivotTable report layouts from the field panel with undo and redo", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({
      persistence: null,
      rows: 20,
      cols: 10,
      displayLanguage: "en",
    });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);
    let pivotTableId = "";
    let destinationSheetId = "";

    act(() => {
      [
        ["Region", "City", "Sales"],
        ["East", "Boston", "20"],
        ["West", "Miami", "30"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => {
          setCellInput(rowIndex, colIndex, value);
        });
      });
      setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
      const created = createAutomaticPivot();
      if (!created.ok) throw new Error("Expected PivotTable creation");
      pivotTableId = created.pivotTable.id;
      destinationSheetId = created.pivotTable.sheetId;
    });

    const fieldList = await within(container).findByRole("complementary", {
      name: "PivotTable fields",
    });
    const reportLayout = within(fieldList).getByRole("combobox", {
      name: "Report layout",
    }) as HTMLSelectElement;
    expect(reportLayout.value).toBe("tabular");
    expect(
      getSpreadsheetRuntime()
        .engine.getPivotTableResultState(pivotTableId)
        ?.layout,
    ).toMatchObject({ width: 3, height: 4 });
    expect(
      unwrapCellValue(getCellData(destinationSheetId, 1, 1)?.value ?? null),
    ).toBe("Boston");

    await user.selectOptions(reportLayout, "compact");
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable(pivotTableId)
          ?.definition.reportLayout,
      ).toBe("compact");
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTableResultState(pivotTableId)
          ?.layout,
      ).toMatchObject({ width: 2, height: 6 });
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 0, 0)?.value ?? null),
      ).toBe("Row Labels");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 1, 0)?.value ?? null),
      ).toBe("East");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
      ).toBe("Boston");
      expect(getCellData(destinationSheetId, 2, 0)?.format?.indent).toBe(3);
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 1)?.value ?? null),
      ).toBe(20);
      expect(reportLayout.value).toBe("compact");
    });

    await user.selectOptions(reportLayout, "outline");
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTableResultState(pivotTableId)
          ?.layout,
      ).toMatchObject({ width: 3, height: 6 });
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
      ).toBeNull();
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 1)?.value ?? null),
      ).toBe("Boston");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 2)?.value ?? null),
      ).toBe(20);
      expect(reportLayout.value).toBe("outline");
    });

    act(() => undo());
    await waitFor(() => {
      expect(reportLayout.value).toBe("compact");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
      ).toBe("Boston");
      expect(getCellData(destinationSheetId, 2, 0)?.format?.indent).toBe(3);
    });

    act(() => redo());
    await waitFor(() => {
      expect(reportLayout.value).toBe("outline");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 1)?.value ?? null),
      ).toBe("Boston");
    });
  });

  it("controls repeated PivotTable item labels from the field panel", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({
      persistence: null,
      rows: 20,
      cols: 10,
      displayLanguage: "en",
    });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);
    let pivotTableId = "";
    let destinationSheetId = "";

    act(() => {
      [
        ["Region", "City", "Sales"],
        ["East", "Boston", "20"],
        ["East", "Cambridge", "10"],
        ["West", "Miami", "30"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => {
          setCellInput(rowIndex, colIndex, value);
        });
      });
      setSelection({ row: 0, col: 0 }, { row: 3, col: 2 });
      const created = createAutomaticPivot();
      if (!created.ok) throw new Error("Expected PivotTable creation");
      pivotTableId = created.pivotTable.id;
      destinationSheetId = created.pivotTable.sheetId;
    });

    const fieldList = await within(container).findByRole("complementary", {
      name: "PivotTable fields",
    });
    const itemLabels = within(fieldList).getByRole("combobox", {
      name: "Item labels",
    }) as HTMLSelectElement;
    const reportLayout = within(fieldList).getByRole("combobox", {
      name: "Report layout",
    }) as HTMLSelectElement;
    expect(itemLabels.value).toBe("repeat");
    expect(itemLabels.disabled).toBe(false);
    expect(
      unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
    ).toBe("East");

    await user.selectOptions(itemLabels, "doNotRepeat");
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable(pivotTableId)
          ?.definition.repeatItemLabels,
      ).toBe(false);
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
      ).toBeNull();
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 1)?.value ?? null),
      ).toBe("Cambridge");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 2)?.value ?? null),
      ).toBe(10);
      expect(itemLabels.value).toBe("doNotRepeat");
    });

    act(() => undo());
    await waitFor(() => {
      expect(itemLabels.value).toBe("repeat");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
      ).toBe("East");
    });
    act(() => redo());
    await waitFor(() => {
      expect(itemLabels.value).toBe("doNotRepeat");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
      ).toBeNull();
    });

    await user.selectOptions(reportLayout, "compact");
    await waitFor(() => {
      expect(itemLabels.disabled).toBe(true);
      expect(itemLabels.value).toBe("doNotRepeat");
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable(pivotTableId)
          ?.definition.repeatItemLabels,
      ).toBe(false);
    });

    await user.selectOptions(reportLayout, "tabular");
    await waitFor(() => {
      expect(itemLabels.disabled).toBe(false);
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
      ).toBeNull();
    });
  });

  it("expands and collapses PivotTable row members from grid cells", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({
      persistence: null,
      rows: 20,
      cols: 10,
      displayLanguage: "en",
    });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);
    let pivotTableId = "";
    let destinationSheetId = "";
    let eastId = "";

    act(() => {
      [
        ["Region", "City", "Sales"],
        ["East", "Boston", "20"],
        ["East", "Cambridge", "10"],
        ["West", "Miami", "30"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => {
          setCellInput(rowIndex, colIndex, value);
        });
      });
      setSelection({ row: 0, col: 0 }, { row: 3, col: 2 });
      const created = createAutomaticPivot();
      if (!created.ok) throw new Error("Expected PivotTable creation");
      pivotTableId = created.pivotTable.id;
      destinationSheetId = created.pivotTable.sheetId;
      eastId = getSpreadsheetRuntime()
        .engine.getPivotTableResultState(pivotTableId)
        ?.result?.rowTree[0]?.id ?? "";
    });

    const collapseEast = await within(container).findByRole("button", {
      name: "Collapse East",
    });
    expect(collapseEast.getAttribute("aria-expanded")).toBe("true");
    expect(collapseEast.getAttribute("data-member-axis")).toBe("row");
    expect(
      getSpreadsheetRuntime()
        .engine.getPivotTableResultState(pivotTableId)
        ?.region?.range.end,
    ).toEqual({ row: 4, col: 2 });
    expect(
      unwrapCellValue(getCellData(destinationSheetId, 2, 1)?.value ?? null),
    ).toBe("Cambridge");

    await user.click(collapseEast);
    const expandEast = await within(container).findByRole("button", {
      name: "Expand East",
    });
    await waitFor(() => {
      expect(expandEast.getAttribute("aria-expanded")).toBe("false");
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable(pivotTableId)
          ?.definition.collapsedRowMemberIds,
      ).toEqual([eastId]);
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTableResultState(pivotTableId)
          ?.region?.range.end,
      ).toEqual({ row: 3, col: 2 });
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 1, 0)?.value ?? null),
      ).toBe("East");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 1, 1)?.value ?? null),
      ).toBeNull();
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 1, 2)?.value ?? null),
      ).toBe(30);
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
      ).toBe("West");
    });

    act(() => undo());
    await within(container).findByRole("button", { name: "Collapse East" });
    await waitFor(() => {
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 1)?.value ?? null),
      ).toBe("Cambridge");
    });

    act(() => redo());
    const redoExpandEast = await within(container).findByRole("button", {
      name: "Expand East",
    });
    await user.click(redoExpandEast);
    await within(container).findByRole("button", { name: "Collapse East" });
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable(pivotTableId)
          ?.definition.collapsedRowMemberIds,
      ).toEqual([]);
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 1)?.value ?? null),
      ).toBe("Cambridge");
    });
  });

  it("shows PivotTable details from the cell menu on a new worksheet", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({
      persistence: null,
      rows: 20,
      cols: 10,
      displayLanguage: "en",
    });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);
    let pivotSheetId = "";

    act(() => {
      [
        ["Region", "Sales"],
        ["East", "10"],
        ["West", "20"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => setCellInput(rowIndex, colIndex, value));
      });
      setSelection({ row: 0, col: 0 }, { row: 2, col: 1 });
      const created = createAutomaticPivot();
      if (!created.ok) throw new Error("Expected PivotTable creation");
      pivotSheetId = created.pivotTable.sheetId;
    });

    rightClickCell(container, 3, 1);
    const menu = within(document.body).getByRole("menu", {
      name: "Cell actions",
    });
    const showDetails = within(menu).getByRole("menuitem", {
      name: "Show Details",
    });
    expect(
      within(menu)
        .getByTestId("grid-context-menu-show-pivot-details")
        .querySelector("svg[aria-hidden='true']"),
    ).toBeTruthy();
    await user.click(showDetails);

    let detailsSheetId = "";
    await waitFor(() => {
      detailsSheetId = getActiveSheet().id;
      expect(detailsSheetId).not.toBe(pivotSheetId);
      expect(unwrapCellValue(getCellData(detailsSheetId, 0, 0)?.value ?? null))
        .toBe("Region");
      expect(unwrapCellValue(getCellData(detailsSheetId, 0, 1)?.value ?? null))
        .toBe("Sales");
      expect(unwrapCellValue(getCellData(detailsSheetId, 1, 0)?.value ?? null))
        .toBe("East");
      expect(unwrapCellValue(getCellData(detailsSheetId, 2, 1)?.value ?? null))
        .toBe(20);
    });

    act(() => undo());
    expect(getSpreadsheetRuntime().engine.getState().sheets[detailsSheetId])
      .toBeUndefined();
  });

  it("selects PivotTable labels, values, and the entire report from the cell menu", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({
      persistence: null,
      rows: 20,
      cols: 10,
      displayLanguage: "en",
    });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);

    act(() => {
      [
        ["Region", "Units", "Sales"],
        ["East", "2", "20"],
        ["West", "3", "30"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => setCellInput(rowIndex, colIndex, value));
      });
      setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
      const created = createAutomaticPivot();
      if (!created.ok) throw new Error("Expected PivotTable creation");
    });

    async function selectPivotTarget(row: number, col: number, target: string) {
      rightClickCell(container, row, col);
      const menu = within(document.body).getByRole("menu", { name: "Cell actions" });
      const select = within(menu).getByRole("menuitem", { name: "Select" });
      expect(select.getAttribute("aria-haspopup")).toBe("true");
      await user.click(select);
      const submenu = await within(document.body).findByRole("menu", {
        name: "PivotTable selection",
      });
      await user.click(within(submenu).getByRole("menuitem", { name: target }));
    }

    await selectPivotTarget(1, 2, "Values");
    expect(getSpreadsheetSessionRuntimeBinding().session.getState().selection).toEqual({
      activeCell: { row: 1, col: 2 },
      ranges: [{ start: { row: 1, col: 1 }, end: { row: 3, col: 2 } }],
    });

    await selectPivotTarget(1, 0, "Labels");
    expect(getSpreadsheetSessionRuntimeBinding().session.getState().selection).toEqual({
      activeCell: { row: 1, col: 0 },
      ranges: [
        { start: { row: 0, col: 0 }, end: { row: 0, col: 2 } },
        { start: { row: 1, col: 0 }, end: { row: 3, col: 0 } },
      ],
    });

    await selectPivotTarget(1, 0, "Entire PivotTable");
    expect(getSpreadsheetSessionRuntimeBinding().session.getState().selection).toEqual({
      activeCell: { row: 1, col: 0 },
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 3, col: 2 } }],
    });
  });

  it("groups and ungroups selected PivotTable members from the cell menu", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({
      persistence: null,
      rows: 20,
      cols: 10,
      displayLanguage: "en",
    });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);
    let pivotTableId = "";
    let destinationSheetId = "";

    act(() => {
      [
        ["Region", "Sales"],
        ["East", "10"],
        ["North", "20"],
        ["South", "30"],
        ["West", "40"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => {
          setCellInput(rowIndex, colIndex, value);
        });
      });
      setSelection({ row: 0, col: 0 }, { row: 4, col: 1 });
      const created = createAutomaticPivot();
      if (!created.ok) throw new Error("Expected PivotTable creation");
      pivotTableId = created.pivotTable.id;
      destinationSheetId = created.pivotTable.sheetId;
      setSelection({ row: 1, col: 0 }, { row: 2, col: 0 });
    });

    rightClickCell(container, 1, 0);
    let menu = within(document.body).getByRole("menu", {
      name: "Cell actions",
    });
    const group = within(menu).getByRole("menuitem", { name: "Group" });
    expect(
      within(menu)
        .getByTestId("grid-context-menu-group-pivot-items")
        .querySelector("svg[aria-hidden='true']"),
    ).toBeTruthy();
    await user.click(group);

    await waitFor(() => {
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable(pivotTableId)
          ?.definition.manualGroupings,
      ).toHaveLength(1);
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 1, 0)?.value ?? null),
      ).toBe("Group1");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 1, 1)?.value ?? null),
      ).toBe(30);
    });

    const fieldList = await within(container).findByRole("complementary", {
      name: "PivotTable fields",
    });
    await user.click(
      within(fieldList).getByTestId(
        "pivot-configure-pivot-source-1:field:1",
      ),
    );
    await user.click(
      within(document.body).getByRole("button", {
        name: "Manual group settings for Region",
      }),
    );
    const groupingDialog = within(document.body).getByRole("dialog", {
      name: "Manual group settings for Region",
    });
    const fieldNameInput = within(groupingDialog).getByRole("textbox", {
      name: "Grouped field name",
    });
    await waitFor(() => expect(document.activeElement).toBe(fieldNameInput));
    await user.keyboard("{Shift>}{Tab}{/Shift}");
    expect(
      document.activeElement,
    ).toBe(within(groupingDialog).getByRole("button", { name: "Save" }));
    await user.clear(fieldNameInput);
    await user.type(fieldNameInput, "Territories");
    const groupNameInput = within(groupingDialog).getByRole("textbox", {
      name: "Group 1 name",
    });
    await user.clear(groupNameInput);
    await user.type(groupNameInput, "Atlantic");
    await user.click(
      within(groupingDialog).getByRole("button", { name: "Save" }),
    );

    await waitFor(() => {
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 0, 0)?.value ?? null),
      ).toBe("Territories");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 1, 0)?.value ?? null),
      ).toBe("Atlantic");
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable(pivotTableId)
          ?.definition.manualGroupings[0],
      ).toMatchObject({
        fieldName: "Territories",
        groups: [{ name: "Atlantic" }],
      });
    });

    act(() => {
      setActiveCell({ row: 1, col: 0 });
    });
    rightClickCell(container, 1, 0);
    menu = within(document.body).getByRole("menu", { name: "Cell actions" });
    await user.click(
      within(menu).getByRole("menuitem", { name: "Ungroup" }),
    );

    await waitFor(() => {
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable(pivotTableId)
          ?.definition.manualGroupings,
      ).toEqual([]);
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 1, 0)?.value ?? null),
      ).toBe("East");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
      ).toBe("North");
    });
  });

  it("expands and collapses PivotTable column members from grid cells", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({
      persistence: null,
      rows: 20,
      cols: 10,
      displayLanguage: "en",
    });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);
    let pivotTableId = "";
    let destinationSheetId = "";
    let fy25Id = "";

    act(() => {
      [
        ["Region", "Year", "Quarter", "Sales"],
        ["East", "FY25", "Q1", "20"],
        ["East", "FY25", "Q2", "10"],
        ["West", "FY25", "Q1", "5"],
        ["West", "FY26", "Q1", "7"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => {
          setCellInput(rowIndex, colIndex, value);
        });
      });
      setSelection({ row: 0, col: 0 }, { row: 4, col: 3 });
      const pivotTables = getSpreadsheetSessionRuntimeBinding()
        .session.pivotTables;
      const created = createAutomaticPivot();
      if (!created.ok) throw new Error("Expected PivotTable creation");
      pivotTableId = created.pivotTable.id;
      destinationSheetId = created.pivotTable.sheetId;

      let fieldList = pivotTables.getFieldListReadModel();
      const yearMove = fieldList?.areas.rows
        .find((item) => item.fieldId === "pivot-source-1:field:2")
        ?.moveCommands.find((option) => option.area === "columns")?.command;
      if (!yearMove || !pivotTables.dispatchFieldCommand(yearMove).ok) {
        throw new Error("Expected Year to move to Columns");
      }
      fieldList = pivotTables.getFieldListReadModel();
      const quarterMove = fieldList?.areas.rows
        .find((item) => item.fieldId === "pivot-source-1:field:3")
        ?.moveCommands.find((option) => option.area === "columns")?.command;
      if (!quarterMove || !pivotTables.dispatchFieldCommand(quarterMove).ok) {
        throw new Error("Expected Quarter to move to Columns");
      }
      fy25Id = getSpreadsheetRuntime()
        .engine.getPivotTableResultState(pivotTableId)
        ?.result?.columnTree[0]?.id ?? "";
    });

    const collapseFy25 = await within(container).findByRole("button", {
      name: "Collapse FY25",
    });
    expect(collapseFy25.getAttribute("aria-expanded")).toBe("true");
    expect(collapseFy25.getAttribute("data-member-axis")).toBe("column");
    expect(
      getSpreadsheetRuntime()
        .engine.getPivotTableResultState(pivotTableId)
        ?.region?.range.end,
    ).toEqual({ row: 5, col: 4 });
    expect(
      unwrapCellValue(getCellData(destinationSheetId, 1, 1)?.value ?? null),
    ).toBe("Q1");

    await user.click(collapseFy25);
    const expandFy25 = await within(container).findByRole("button", {
      name: "Expand FY25",
    });
    await waitFor(() => {
      expect(expandFy25.getAttribute("aria-expanded")).toBe("false");
      expect(expandFy25.getAttribute("data-member-axis")).toBe("column");
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable(pivotTableId)
          ?.definition.collapsedColumnMemberIds,
      ).toEqual([fy25Id]);
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTableResultState(pivotTableId)
          ?.region?.range.end,
      ).toEqual({ row: 5, col: 3 });
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 0, 1)?.value ?? null),
      ).toBe("FY25");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 1, 1)?.value ?? null),
      ).toBeNull();
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 3, 0)?.value ?? null),
      ).toBe("East");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 3, 1)?.value ?? null),
      ).toBe(30);
    });

    act(() => undo());
    await within(container).findByRole("button", { name: "Collapse FY25" });
    await waitFor(() => {
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 1, 1)?.value ?? null),
      ).toBe("Q1");
    });

    act(() => redo());
    const redoExpandFy25 = await within(container).findByRole("button", {
      name: "Expand FY25",
    });
    await user.click(redoExpandFy25);
    await within(container).findByRole("button", { name: "Collapse FY25" });
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable(pivotTableId)
          ?.definition.collapsedColumnMemberIds,
      ).toEqual([]);
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 1, 1)?.value ?? null),
      ).toBe("Q1");
    });
  });

  it("controls automatic field subtotals from the field panel with undo and redo", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({
      persistence: null,
      rows: 20,
      cols: 10,
      displayLanguage: "en",
    });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);
    let pivotTableId = "";
    let destinationSheetId = "";

    act(() => {
      [
        ["Region", "City", "Sales"],
        ["East", "Boston", "20"],
        ["West", "Miami", "30"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => {
          setCellInput(rowIndex, colIndex, value);
        });
      });
      setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
      const created = createAutomaticPivot();
      if (!created.ok) throw new Error("Expected PivotTable creation");
      pivotTableId = created.pivotTable.id;
      destinationSheetId = created.pivotTable.sheetId;
    });

    const fieldList = await within(container).findByRole("complementary", {
      name: "PivotTable fields",
    });
    await user.click(
      within(fieldList).getByTestId(
        "pivot-configure-pivot-source-1:field:1",
      ),
    );
    const subtotalMode = within(fieldList).getByRole("combobox", {
      name: "Subtotals for Region",
    }) as HTMLSelectElement;
    expect(subtotalMode.value).toBe("none");
    expect(
      unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
    ).toBe("West");

    await user.selectOptions(subtotalMode, "automatic");
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable(pivotTableId)
          ?.definition.subtotals,
      ).toEqual([{
        fieldId: "pivot-source-1:field:1",
        mode: "automatic",
      }]);
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
      ).toBe("East Total");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 2)?.value ?? null),
      ).toBe(20);
      expect(subtotalMode.value).toBe("automatic");
    });

    act(() => undo());
    await waitFor(() => {
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
      ).toBe("West");
      expect(subtotalMode.value).toBe("none");
    });

    act(() => redo());
    await waitFor(() => {
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
      ).toBe("East Total");
      expect(subtotalMode.value).toBe("automatic");
    });
  });

  it("groups PivotTable numbers into intervals from an accessible dialog", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({
      persistence: null,
      rows: 20,
      cols: 10,
      displayLanguage: "en",
    });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);
    let pivotTableId = "";

    act(() => {
      [
        ["Amount", "Sales"],
        ["-5", "10"],
        ["0", "20"],
        ["9.5", "30"],
        ["10", "40"],
        ["19.99", "50"],
        ["20", "60"],
        ["30", "70"],
        ["35", "80"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => {
          setCellInput(rowIndex, colIndex, value);
        });
      });
      setSelection({ row: 0, col: 0 }, { row: 8, col: 1 });
      const created = createAutomaticPivot();
      if (!created.ok) throw new Error("Expected PivotTable creation");
      pivotTableId = created.pivotTable.id;
    });

    const fieldList = await within(container).findByRole("complementary", {
      name: "PivotTable fields",
    });
    await user.selectOptions(
      within(fieldList).getByTestId("pivot-add-pivot-source-1:field:1"),
      "rows",
    );
    await user.click(
      within(fieldList).getByTestId(
        "pivot-configure-pivot-source-1:field:1",
      ),
    );
    const groupingButton = await within(fieldList).findByRole("button", {
      name: "Group numbers for Amount",
    });
    expect(groupingButton.textContent).toBe("Group numbers…");
    await user.click(groupingButton);

    const dialog = within(document.body).getByRole("dialog", {
      name: "Group numbers for Amount",
    });
    const start = within(dialog).getByRole("textbox", {
      name: "Starting at",
    }) as HTMLInputElement;
    const end = within(dialog).getByRole("textbox", {
      name: "Ending at",
    }) as HTMLInputElement;
    const step = within(dialog).getByRole("textbox", {
      name: "By",
    }) as HTMLInputElement;
    await waitFor(() => {
      expect(document.activeElement).toBe(start);
    });
    expect(start.value).toBe("-5");
    expect(end.value).toBe("35");
    expect(step.value).toBe("5");

    await user.clear(step);
    await user.type(step, "0");
    await user.click(
      within(dialog).getByTestId("pivot-table-numeric-grouping-apply"),
    );
    expect((await within(dialog).findByRole("alert")).textContent).toContain(
      "By greater than zero",
    );

    await user.clear(start);
    await user.type(start, "0");
    await user.clear(end);
    await user.type(end, "30");
    await user.clear(step);
    await user.type(step, "10");
    await user.click(
      within(dialog).getByTestId("pivot-table-numeric-grouping-apply"),
    );

    await waitFor(() => {
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable(pivotTableId)
          ?.definition.numericGroupings,
      ).toEqual([{
        fieldId: "pivot-source-1:field:1",
        start: { kind: "number", value: 0 },
        end: { kind: "number", value: 30 },
        step: { kind: "number", value: 10 },
      }]);
      expect(groupingButton.textContent).toBe("0 to 30 by 10");
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTableResultState(pivotTableId)
          ?.result?.rowTree.map((group) => group.value),
      ).toEqual(["<0", "0–<10", "10–<20", "20–30", ">30"]);
    });

    await user.click(groupingButton);
    const activeDialog = within(document.body).getByRole("dialog", {
      name: "Group numbers for Amount",
    });
    expect((
      within(activeDialog).getByTestId(
        "pivot-table-numeric-grouping-clear",
      ) as HTMLButtonElement
    ).disabled).toBe(false);
    await user.click(
      within(activeDialog).getByTestId("pivot-table-numeric-grouping-clear"),
    );
    await waitFor(() => {
      expect(groupingButton.textContent).toBe("Group numbers…");
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable(pivotTableId)
          ?.definition.numericGroupings,
      ).toEqual([]);
    });
  });

  it("groups PivotTable dates into a calendar hierarchy from the field panel", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({
      persistence: null,
      rows: 20,
      cols: 10,
      displayLanguage: "en",
    });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);
    let pivotTableId = "";

    act(() => {
      [
        ["Date", "Sales"],
        [String(buildDateSerial(2024, 1, 5)), "10"],
        [String(buildDateSerial(2024, 3, 15)), "20"],
        [String(buildDateSerial(2025, 1, 10)), "30"],
        [String(buildDateSerial(2025, 4, 2)), "40"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => {
          setCellInput(rowIndex, colIndex, value);
        });
      });
      getSpreadsheetRuntime().engine.formatCells(
        getActiveSheet().id,
        [
          { row: 1, col: 0 },
          { row: 2, col: 0 },
          { row: 3, col: 0 },
          { row: 4, col: 0 },
        ],
        { displayFormat: "yyyy-mm-dd" },
      );
      setSelection({ row: 0, col: 0 }, { row: 4, col: 1 });
      const created = createAutomaticPivot();
      if (!created.ok) throw new Error("Expected PivotTable creation");
      pivotTableId = created.pivotTable.id;
    });

    const fieldList = await within(container).findByRole("complementary", {
      name: "PivotTable fields",
    });
    await user.click(
      within(fieldList).getByTestId(
        "pivot-configure-pivot-source-1:field:1",
      ),
    );
    const grouping = within(fieldList).getByRole("combobox", {
      name: "Group dates for Date",
    }) as HTMLSelectElement;
    expect(grouping.value).toBe("none");
    expect(Array.from(grouping.options).map((option) => option.text)).toContain(
      "Years, Quarters, Months",
    );

    await user.selectOptions(grouping, "yearsQuartersMonths");
    await waitFor(() => {
      expect(grouping.value).toBe("yearsQuartersMonths");
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable(pivotTableId)
          ?.definition.dateGroupings,
      ).toEqual([{
        fieldId: "pivot-source-1:field:1",
        levels: ["year", "quarter", "month"],
      }]);
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTableResultState(pivotTableId)
          ?.layout?.cells
          .filter((cell) => cell.role === "rowFieldHeader")
          .map((cell) => cell.value),
      ).toEqual(["Years", "Quarters", "Months"]);
    });

    act(() => undo());
    await waitFor(() => {
      expect(grouping.value).toBe("none");
    });
    act(() => redo());
    await waitFor(() => {
      expect(grouping.value).toBe("yearsQuartersMonths");
    });
  });

  it("shows filtered-out PivotTable items as blank rows from the field panel", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({
      persistence: null,
      rows: 20,
      cols: 10,
      displayLanguage: "en",
    });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);
    let pivotTableId = "";
    let destinationSheetId = "";

    act(() => {
      [
        ["Region", "Channel", "Sales"],
        ["East", "Online", "10"],
        ["West", "Retail", "20"],
        ["North", "Online", "30"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => {
          setCellInput(rowIndex, colIndex, value);
        });
      });
      setSelection({ row: 0, col: 0 }, { row: 3, col: 2 });
      const created = createAutomaticPivot();
      if (!created.ok) throw new Error("Expected PivotTable creation");
      pivotTableId = created.pivotTable.id;
      destinationSheetId = created.pivotTable.sheetId;
      const updated = getSpreadsheetRuntime().engine.updatePivotTableDefinition(
        pivotTableId,
        {
          ...created.pivotTable.definition,
          rowFieldIds: ["pivot-source-1:field:1"],
          filters: [{
            id: `${pivotTableId}:filter:1`,
            kind: "items",
            fieldId: "pivot-source-1:field:2",
            mode: "include",
            items: ["Online"],
          }],
        },
      );
      if (!updated.ok) throw new Error("Expected PivotTable filter update");
    });

    const fieldList = await within(container).findByRole("complementary", {
      name: "PivotTable fields",
    });
    await user.click(
      within(fieldList).getByTestId(
        "pivot-configure-pivot-source-1:field:1",
      ),
    );
    const showItems = within(fieldList).getByRole("checkbox", {
      name: "Show items with no data for Region",
    }) as HTMLInputElement;
    expect(showItems.checked).toBe(false);
    expect(
      unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
    ).toBe("North");

    await user.click(showItems);
    await waitFor(() => {
      expect(showItems.checked).toBe(true);
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable(pivotTableId)
          ?.definition.showItemsWithNoDataFieldIds,
      ).toEqual(["pivot-source-1:field:1"]);
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
      ).toBe("West");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 1)?.value ?? null),
      ).toBeNull();
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 4, 1)?.value ?? null),
      ).toBe(40);
    });

    act(() => undo());
    await waitFor(() => {
      expect(showItems.checked).toBe(false);
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
      ).toBe("North");
    });

    act(() => redo());
    await waitFor(() => {
      expect(showItems.checked).toBe(true);
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
      ).toBe("West");
    });
  });

  it("creates on an existing worksheet and moves the PivotTable through its action menu", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({
      persistence: null,
      rows: 20,
      cols: 10,
      displayLanguage: "en",
    });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);
    const sourceSheet = getActiveSheet();
    let moveSheetId = "";

    act(() => {
      [
        ["Region", "Units", "Sales"],
        ["East", "2", "20"],
        ["West", "3", "30"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => {
          setCellInput(rowIndex, colIndex, value);
        });
      });
      setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
      moveSheetId = getSpreadsheetRuntime().engine.addSheet();
    });

    await user.click(
      within(container).getByRole("button", { name: "Insert PivotTable" }),
    );
    const createDialog = within(document.body).getByRole("dialog", {
      name: "Create PivotTable",
    });
    await user.click(
      within(createDialog).getByLabelText("Existing worksheet"),
    );
    expect(
      (within(createDialog).getByRole("combobox", {
        name: "Worksheet",
      }) as HTMLSelectElement).value,
    ).toBe(sourceSheet.id);
    const createLocation = within(createDialog).getByRole("textbox", {
      name: "Location",
    });
    await user.clear(createLocation);
    await user.click(
      within(createDialog).getByTestId("create-pivot-table-submit"),
    );
    expect(within(createDialog).getByRole("alert").textContent).toBe(
      "Choose a worksheet and enter a valid cell, like E1.",
    );
    expect(
      within(container).queryByTestId("pivot-table-field-list"),
    ).toBeNull();
    await user.type(createLocation, "E1");
    await user.click(
      within(createDialog).getByTestId("create-pivot-table-submit"),
    );

    await waitFor(() => {
      expect(getActiveSheet().id).toBe(sourceSheet.id);
      expect(
        within(container).getByTestId("pivot-table-field-list"),
      ).toBeTruthy();
      expect(
        getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel()?.areas,
      ).toMatchObject({
        filters: [],
        columns: [],
        rows: [],
        values: [],
      });
      expect(
        unwrapCellValue(getCellData(sourceSheet.id, 0, 4)?.value ?? null),
      ).toBeNull();
    });
    expect(within(container).getAllByTestId("sheet-tab")).toHaveLength(2);
    expect(
      (within(container).getByTestId("active-cell-label") as HTMLInputElement)
        .value,
    ).toBe("E1");

    act(() => {
      const pivotTables = getSpreadsheetSessionRuntimeBinding()
        .session.pivotTables;
      for (const [fieldName, area] of [
        ["Region", "rows"],
        ["Units", "values"],
        ["Sales", "values"],
      ] as const) {
        const command = pivotTables.getFieldListReadModel()?.fields
          .find((field) => field.name === fieldName)
          ?.addCommands.find((option) => option.area === area)?.command;
        if (!command || !pivotTables.dispatchFieldCommand(command).ok) {
          throw new Error(`Expected ${fieldName} to be added to ${area}`);
        }
      }
    });
    await waitFor(() => {
      expect(
        unwrapCellValue(getCellData(sourceSheet.id, 0, 4)?.value ?? null),
      ).toBe("Region");
    });

    const fieldList = within(container).getByRole("complementary", {
      name: "PivotTable fields",
    });
    await user.click(
      within(fieldList).getByRole("button", { name: "PivotTable actions" }),
    );
    await user.click(
      within(document.body).getByRole("menuitem", {
        name: "Move PivotTable…",
      }),
    );
    const moveDialog = within(document.body).getByRole("dialog", {
      name: "Move PivotTable",
    });
    expect(
      (within(moveDialog).getByRole("textbox", {
        name: "Location",
      }) as HTMLInputElement).value,
    ).toBe("E1");
    await user.selectOptions(
      within(moveDialog).getByRole("combobox", { name: "Worksheet" }),
      moveSheetId,
    );
    const moveLocation = within(moveDialog).getByRole("textbox", {
      name: "Location",
    });
    await user.clear(moveLocation);
    await user.type(moveLocation, "B2");
    await user.click(
      within(moveDialog).getByTestId("move-pivot-table-submit"),
    );

    await waitFor(() => {
      expect(getActiveSheet().id).toBe(moveSheetId);
      expect(
        unwrapCellValue(getCellData(moveSheetId, 1, 1)?.value ?? null),
      ).toBe("Region");
      expect(getCellData(sourceSheet.id, 0, 4)).toBeUndefined();
      expect(
        within(document.body).queryByTestId("move-pivot-table-dialog"),
      ).toBeNull();
    });
    const pivotTableId = Object.keys(
      getSpreadsheetRuntime().engine.getPivotTables(),
    )[0]!;

    act(() => undo());
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime().engine.getPivotTable(pivotTableId),
      ).toMatchObject({
        sheetId: sourceSheet.id,
        anchor: { row: 0, col: 4 },
      });
      expect(
        unwrapCellValue(getCellData(sourceSheet.id, 0, 4)?.value ?? null),
      ).toBe("Region");
      expect(getCellData(moveSheetId, 1, 1)).toBeUndefined();
    });

    act(() => redo());
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime().engine.getPivotTable(pivotTableId),
      ).toMatchObject({
        sheetId: moveSheetId,
        anchor: { row: 1, col: 1 },
      });
      expect(
        unwrapCellValue(getCellData(moveSheetId, 2, 3)?.value ?? null),
      ).toBe(20);
      expect(
        within(container).getByTestId("pivot-table-field-list"),
      ).toBeTruthy();
    });
  });

  it("duplicates a PivotTable through its action menu and keeps one shared source", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({
      persistence: null,
      rows: 20,
      cols: 10,
      displayLanguage: "en",
    });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);
    let destinationSheetId = "";
    let sourceSheetId = "";

    act(() => {
      sourceSheetId = getActiveSheet().id;
      [
        ["Region", "Units", "Sales"],
        ["East", "2", "20"],
        ["West", "3", "30"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => {
          setCellInput(rowIndex, colIndex, value);
        });
      });
      setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
      const created = createAutomaticPivot();
      if (!created.ok) throw new Error("Expected PivotTable creation");
      destinationSheetId = created.pivotTable.sheetId;
      getSpreadsheetRuntime().engine.setCellInput(sourceSheetId, 1, 2, "25");
    });

    const fieldList = await within(container).findByRole("complementary", {
      name: "PivotTable fields",
    });
    await user.click(
      within(fieldList).getByRole("button", { name: "PivotTable actions" }),
    );
    await user.click(
      within(document.body).getByRole("menuitem", {
        name: "Duplicate PivotTable…",
      }),
    );
    const duplicateDialog = within(document.body).getByRole("dialog", {
      name: "Duplicate PivotTable",
    });
    expect(
      (within(duplicateDialog).getByRole("textbox", {
        name: "Location",
      }) as HTMLInputElement).value,
    ).toBe("A6");
    await user.click(
      within(duplicateDialog).getByTestId("duplicate-pivot-table-submit"),
    );

    await waitFor(() => {
      expect(Object.values(
        getSpreadsheetRuntime().engine.getPivotTables(),
      )).toMatchObject([
        { id: "pivot-table-1", name: "PivotTable1" },
        {
          id: "pivot-table-2",
          name: "PivotTable2",
          sourceId: "pivot-source-1",
          sheetId: destinationSheetId,
          anchor: { row: 5, col: 0 },
        },
      ]);
      expect(Object.keys(getSpreadsheetRuntime().engine.getPivotSources()))
        .toEqual(["pivot-source-1"]);
      expect(
        unwrapCellValue(
          getCellData(destinationSheetId, 6, 2)?.value ?? null,
        ),
      ).toBe(20);
      expect(
        within(document.body).queryByTestId("duplicate-pivot-table-dialog"),
      ).toBeNull();
    });
    expect(within(fieldList).getByText("PivotTable2")).toBeTruthy();

    act(() => undo());
    await waitFor(() => {
      expect(getSpreadsheetRuntime().engine.getPivotTable("pivot-table-2"))
        .toBeUndefined();
      expect(getSpreadsheetRuntime().engine.getPivotSource("pivot-source-1"))
        .toBeDefined();
      expect(getCellData(destinationSheetId, 5, 0)).toBeUndefined();
    });

    act(() => redo());
    await waitFor(() => {
      expect(getSpreadsheetRuntime().engine.getPivotTable("pivot-table-2"))
        .toMatchObject({ sourceId: "pivot-source-1" });
      expect(
        unwrapCellValue(
          getCellData(destinationSheetId, 6, 2)?.value ?? null,
        ),
      ).toBe(25);
    });
  });

  it("uses virtual scroll state for pointer hit testing after wheel scrolling", async () => {
    resetSpreadsheetStore({ persistence: null, rows: 100, cols: 30 });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);
    const grid = getGrid(container);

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
      expect(getSpreadsheetStoreDebugSnapshot().selection.activeCell).toEqual({
        row: 3,
        col: 2,
      });
    });
    expect((within(container).getByTestId("active-cell-label") as HTMLInputElement).value).toBe("C4");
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

    const store = getSpreadsheetStoreDebugSnapshot();
    expect(store.activeSheetId).toBe("sheet1");
    expect(unwrapCellValue(getCellData("sheet1", 0, 0)?.value ?? null)).toBe(3);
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

    const tables = Object.values(getSpreadsheetStoreDebugSnapshot().tables);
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
      setActiveCell({ row: 2, col: 1 });
    });

    await user.click(within(container).getByRole("button", { name: "Freeze panes" }));
    await user.click(within(container).getByRole("menuitemradio", { name: "Freeze panes at active cell" }));

    expect(getActiveSheet()).toMatchObject({
      frozenRows: 2,
      frozenColumns: 1,
    });
    expect(getOverlayCanvasFillRects(container, "freeze-pane-divider-canvas")).toHaveLength(2);

    await user.click(within(container).getByRole("button", { name: "Freeze panes" }));
    await user.click(within(container).getByRole("menuitemradio", { name: "Unfreeze panes" }));

    expect(getActiveSheet()).toMatchObject({
      frozenRows: 0,
      frozenColumns: 0,
    });
    expect(within(container).queryByTestId("freeze-pane-divider-canvas")).toBeNull();
  });

  it("creates horizontal, vertical, and combined split panes from the View menu", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    act(() => setActiveCell({ row: 3, col: 2 }));

    let splitMenu = openAppSubmenu(container, "View", "Split");
    await user.click(within(splitMenu).getByRole("menuitemcheckbox", {
      name: "Split horizontally",
    }));
    expect(within(container).getByTestId("grid-horizontal-split-bar")).toBeTruthy();
    expect(within(container).queryByTestId("grid-vertical-split-bar")).toBeNull();

    splitMenu = openAppSubmenu(container, "View", "Split");
    await user.click(within(splitMenu).getByRole("menuitemcheckbox", {
      name: "Split vertically",
    }));

    expect(within(container).getByTestId("grid-horizontal-split-bar")).toBeTruthy();
    expect(within(container).getByTestId("grid-vertical-split-bar")).toBeTruthy();
    expect(within(container).getByTestId("grid-horizontal-split-bar").style.left)
      .toBe("0px");
    expect(within(container).getByTestId("grid-vertical-split-bar").style.top)
      .toBe("0px");
    expect(within(container).getByTestId("grid-page-view").getAttribute(
      "data-split-pane-count",
    )).toBe("4");
    expect((within(container).getByTestId("active-cell-label") as HTMLInputElement).value)
      .toBe("C4");
    const snapshot = getSpreadsheetStoreDebugSnapshot();
    const persistedSplits = JSON.parse(
      localStorage.getItem("msheet-split-pane-preferences") ?? "{}",
    );
    expect(persistedSplits[snapshot.activeSheetId]).toEqual({
      horizontalRatio: 0.5,
      verticalRatio: 0.5,
    });
    expect(snapshot.undoStack).toHaveLength(0);
    expect("splitPane" in snapshot.sheets[snapshot.activeSheetId]!).toBe(false);

    splitMenu = openAppSubmenu(container, "View", "Split");
    await user.click(within(splitMenu).getByRole("menuitem", { name: "Remove split" }));
    expect(within(container).queryByTestId("grid-split-pane-overlay")).toBeNull();
  });

  it("moves a renderer-positioned split bar without changing the selection", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    act(() => setActiveCell({ row: 4, col: 1 }));

    const splitMenu = openAppSubmenu(container, "View", "Split");
    await user.click(within(splitMenu).getByRole("menuitemcheckbox", {
      name: "Split vertically",
    }));
    const bar = within(container).getByTestId("grid-vertical-split-bar");
    const originalLeft = bar.style.left;

    fireEvent.pointerDown(bar, {
      button: 0,
      clientX: 250,
      clientY: 100,
      isPrimary: true,
      pointerId: 19,
    });
    fireEvent.pointerMove(bar, {
      clientX: 360,
      clientY: 100,
      isPrimary: true,
      pointerId: 19,
    });
    fireEvent.pointerUp(bar, {
      clientX: 360,
      clientY: 100,
      isPrimary: true,
      pointerId: 19,
    });

    await waitFor(() => {
      expect(within(container).getByTestId("grid-vertical-split-bar").style.left)
        .not.toBe(originalLeft);
    });
    expect((within(container).getByTestId("active-cell-label") as HTMLInputElement).value)
      .toBe("B5");
  });

  it("clears split view preferences when creating a new workbook", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    const splitMenu = openAppSubmenu(container, "View", "Split");
    await user.click(within(splitMenu).getByRole("menuitemcheckbox", {
      name: "Split vertically",
    }));
    expect(within(container).getByTestId("grid-vertical-split-bar")).toBeTruthy();

    await user.click(within(container).getByRole("menuitem", { name: "File" }));
    await user.click(within(container).getByRole("menuitem", { name: /^New workbook/ }));

    await waitFor(() => {
      expect(within(container).queryByTestId("grid-split-pane-overlay")).toBeNull();
    });
    expect(JSON.parse(
      localStorage.getItem("msheet-split-pane-preferences") ?? "null",
    )).toEqual({});
  });

  it("keeps split panes and frozen panes mutually exclusive", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    const splitMenu = openAppSubmenu(container, "View", "Split");
    await user.click(within(splitMenu).getByRole("menuitemcheckbox", {
      name: "Split vertically",
    }));
    expect(within(container).getByTestId("grid-vertical-split-bar")).toBeTruthy();

    await user.click(within(container).getByRole("button", { name: "Freeze panes" }));
    await user.click(within(container).getByRole("menuitemradio", { name: "Freeze top row" }));

    await waitFor(() => {
      expect(within(container).queryByTestId("grid-split-pane-overlay")).toBeNull();
    });
    expect(getActiveSheet()).toMatchObject({
      frozenRows: 1,
      frozenColumns: 0,
    });
  });

  it("restores cell-editor focus after enabling a split", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const grid = getGrid(container);
    (grid as HTMLDivElement).focus();
    await user.keyboard("=");
    const editor = within(grid).getByLabelText("Cell editor") as HTMLTextAreaElement;

    const splitMenu = openAppSubmenu(container, "View", "Split");
    await user.click(within(splitMenu).getByRole("menuitemcheckbox", {
      name: "Split horizontally",
    }));

    await waitFor(() => expect(document.activeElement).toBe(editor));
    expect(editor.value).toBe("=");
    expect(within(container).getByTestId("grid-horizontal-split-bar")).toBeTruthy();
  });

  it("keeps the in-cell editor focused after clicking a formula reference", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const grid = getGrid(container);

    act(() => {
      setActiveCell({ row: 0, col: 2 });
      setCellInput(0, 0, "10");
      setCellInput(0, 1, "20");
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
    expect(getSpreadsheetStoreDebugSnapshot().editValue).toBe("=A1+");
  });

  it("keeps the clipboard overlay visible while navigating to a paste destination", async () => {
    const { container } = render(<Spreadsheet />);
    const grid = getGrid(container);

    act(() => {
      setCellInput(0, 0, "Hello");
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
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
      setActiveCell({ row: 0, col: 2 });
      setCellInput(0, 0, "10");
      setCellInput(0, 1, "20");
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
    expect(getSpreadsheetStoreDebugSnapshot().editValue).toBe("=A1+");
  });

  it("shows a cell context menu with clear actions and structural actions", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({ persistence: null, rows: 20, cols: 10, displayLanguage: "en" });
    mockGridLayout();

    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "=1+1");
    });

    rightClickCell(container, 0, 0);
    let menu = within(document.body).getByRole("menu", { name: "Cell actions" });
    expect(within(menu).getByRole("menuitem", { name: "Clear content" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Clear formatting" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Clear all" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Insert rows above" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Insert columns left" })).toBeTruthy();
    expect(
      within(menu).getByRole("menuitem", { name: "Insert rows above" })
        .getAttribute("data-command-id"),
    ).toBe("insert-rows-above");
    expect(within(menu).getByTestId("grid-context-menu-copy").querySelector("svg[aria-hidden='true']")).toBeTruthy();
    expect(within(menu).getByTestId("grid-context-menu-clear-content").querySelector("svg[aria-hidden='true']")).toBeTruthy();
    expect(within(menu).getByTestId("grid-context-menu-clear-formatting").querySelector("svg[aria-hidden='true']")).toBeTruthy();
    expect(within(menu).getByTestId("grid-context-menu-clear-all").querySelector("svg[aria-hidden='true']")).toBeTruthy();
    await user.click(within(menu).getByRole("menuitem", { name: "Copy" }));
    await waitFor(() => {
      expect(getSpreadsheetStoreDebugSnapshot().clipboardMode).toBe("copy");
    });

    rightClickCell(container, 0, 1);
    await waitFor(() => {
      expect(getSpreadsheetStoreDebugSnapshot().selection.activeCell).toEqual({ row: 0, col: 1 });
    });

    menu = within(document.body).getByRole("menu", { name: "Cell actions" });
    await user.hover(within(menu).getByRole("menuitem", { name: "Paste special" }));
    const pasteSpecialMenu = await within(document.body).findByTestId("grid-context-menu-paste-special");
    expect(
      within(pasteSpecialMenu).getByTestId("grid-context-menu-paste-special-values").querySelector("svg[aria-hidden='true']"),
    ).toBeTruthy();
    fireEvent.click(within(pasteSpecialMenu).getByRole("menuitem", { name: "Values" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.cells["0,0"]?.input).toBe("=1+1");
      expect(sheet.cells["0,1"]?.input).toBe("2");
    });

    rightClickCell(container, 0, 1);
    menu = within(document.body).getByRole("menu", { name: "Cell actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Clear content" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.cells["0,1"]).toBeUndefined();
    });

    expect(within(document.body).queryByTestId("grid-context-menu")).toBeNull();
  });

  it("inserts copied cells from the cell context menu", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({ persistence: null, rows: 20, cols: 10, displayLanguage: "en" });
    mockGridLayout();

    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "10");
      setCellInput(1, 0, "20");
      setCellInput(0, 2, "Copied");
    });

    rightClickCell(container, 0, 2);
    await user.click(within(document.body).getByRole("menuitem", { name: "Copy" }));

    rightClickCell(container, 0, 0);
    const menu = within(document.body).getByRole("menu", { name: "Cell actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Insert copied cells" }));

    await waitFor(() => {
      const state = getSpreadsheetStoreDebugSnapshot();
      expect(getCellData(state.activeSheetId, 0, 0)?.input).toBe("Copied");
      expect(getCellData(state.activeSheetId, 1, 0)?.input).toBe("10");
      expect(getCellData(state.activeSheetId, 2, 0)?.input).toBe("20");
    });
  });

  it("opens a row header context menu with row insertion commands", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(1, 0, "20");
    });

    rightClickRowHeader(container, 1);
    const menu = within(document.body).getByRole("menu", { name: "Row actions" });
    expect(within(menu).getByRole("menuitem", { name: "Cut" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Copy" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Paste" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Paste special" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Hide rows" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Group rows" })).toBeTruthy();
    expect(within(menu).queryByRole("menuitem", { name: "Insert columns left" })).toBeNull();
    expect(within(menu).getByRole("menuitem", { name: "Clear content" })).toBeTruthy();

    await user.click(within(menu).getByRole("menuitem", { name: "Insert rows above" }));

    await waitFor(() => {
      const state = getSpreadsheetStoreDebugSnapshot();
      expect(getCellData(state.activeSheetId, 2, 0)?.input).toBe("20");
      expect(getCellData(state.activeSheetId, 1, 0)).toBeUndefined();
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
      setCellInput(0, 1, "20");
    });

    rightClickColumnHeader(container, 1);
    const menu = within(document.body).getByRole("menu", { name: "Column actions" });
    expect(within(menu).getByRole("menuitem", { name: "Cut" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Copy" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Paste" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Paste special" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Hide columns" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Group columns" })).toBeTruthy();
    expect(within(menu).queryByRole("menuitem", { name: "Insert rows above" })).toBeNull();
    expect(within(menu).getByRole("menuitem", { name: "Clear content" })).toBeTruthy();

    await user.click(within(menu).getByRole("menuitem", { name: "Insert columns left" }));

    await waitFor(() => {
      const state = getSpreadsheetStoreDebugSnapshot();
      expect(getCellData(state.activeSheetId, 0, 2)?.input).toBe("20");
      expect(getCellData(state.activeSheetId, 0, 1)).toBeUndefined();
      expect(state.selection.ranges[0]).toEqual({
        start: { row: 0, col: 1 },
        end: { row: 19, col: 1 },
      });
    });
  });

  it("groups a row and toggles its renderer-owned outline control", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({ persistence: null, rows: 20, cols: 10, displayLanguage: "en" });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);

    rightClickRowHeader(container, 1);
    const menu = within(document.body).getByRole("menu", { name: "Row actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Group rows" }));

    let groupId = "";
    await waitFor(() => {
      const group = getActiveSheet().rowGroups?.[0];
      expect(group).toMatchObject({ start: 1, end: 1, collapsed: false });
      groupId = group!.id;
      expect(
        within(container)
          .getByTestId(`outline-control-row-${groupId}`)
          .getAttribute("aria-label"),
      ).toBe("Collapse rows 2–2");
    });

    await user.click(within(container).getByTestId(`outline-control-row-${groupId}`));
    await waitFor(() => {
      expect(getActiveSheet().rowGroups?.[0]?.collapsed).toBe(true);
      expect(getSpreadsheetSessionRuntimeBinding().session.getState().selection)
        .toMatchObject({
          activeCell: { row: 2, col: 0 },
          ranges: [{
            start: { row: 2, col: 0 },
            end: { row: 2, col: 9 },
          }],
        });
      expect(
        within(container)
          .getByTestId(`outline-control-row-${groupId}`)
          .getAttribute("aria-label"),
      ).toBe("Expand rows 2–2");
    });

    act(() => undo());
    await waitFor(() => {
      expect(getActiveSheet().rowGroups?.[0]?.collapsed).toBe(false);
    });
  });

  it("keeps adjacent collapsed groups independently expandable", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({ persistence: null, rows: 20, cols: 10, displayLanguage: "en" });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);
    let firstGroupId = "";
    let secondGroupId = "";

    act(() => {
      const session = getSpreadsheetSessionRuntimeBinding().session;
      session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 9 });
      expect(session.structural.dispatch({ kind: "groupRows" })).toBe(true);
      session.selection.setRange({ row: 3, col: 0 }, { row: 5, col: 9 });
      expect(session.structural.dispatch({ kind: "groupRows" })).toBe(true);
      const groups = getActiveSheet().rowGroups ?? [];
      firstGroupId = groups[0]!.id;
      secondGroupId = groups[1]!.id;
      expect(session.structural.dispatch({
        kind: "setOutlineGroupCollapsed",
        axis: "row",
        groupId: firstGroupId,
        collapsed: true,
      })).toBe(true);
      expect(session.structural.dispatch({
        kind: "setOutlineGroupCollapsed",
        axis: "row",
        groupId: secondGroupId,
        collapsed: true,
      })).toBe(true);
    });

    await waitFor(() => {
      expect(within(container).getByTestId(`outline-control-row-${firstGroupId}`))
        .toBeTruthy();
      expect(within(container).getByTestId(`outline-control-row-${secondGroupId}`))
        .toBeTruthy();
    });
    await user.click(within(container).getByTestId(`outline-control-row-${firstGroupId}`));
    await waitFor(() => {
      const groups = getActiveSheet().rowGroups ?? [];
      expect(groups.find((group) => group.id === firstGroupId)?.collapsed).toBe(false);
      expect(groups.find((group) => group.id === secondGroupId)?.collapsed).toBe(true);
    });
  });

  it("renders Excel-style outline brackets and applies numbered depth controls", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({ persistence: null, rows: 20, cols: 10, displayLanguage: "en" });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);

    act(() => {
      const session = getSpreadsheetSessionRuntimeBinding().session;
      session.selection.setRange({ row: 1, col: 0 }, { row: 6, col: 9 });
      expect(session.structural.dispatch({ kind: "groupRows" })).toBe(true);
      session.selection.setRange({ row: 2, col: 0 }, { row: 3, col: 9 });
      expect(session.structural.dispatch({ kind: "groupRows" })).toBe(true);
    });

    await waitFor(() => {
      expect(within(container).getAllByTestId(/^outline-bracket-row-/)).toHaveLength(2);
      expect(within(container).getByRole("button", {
        name: "Show row outline level 1",
      })).toBeTruthy();
      expect(within(container).getByRole("button", {
        name: "Show row outline level 2",
      })).toBeTruthy();
      expect(within(container).getByRole("button", {
        name: "Show row outline level 3",
        pressed: true,
      })).toBeTruthy();
    });

    await user.click(within(container).getByRole("button", {
      name: "Show row outline level 2",
    }));
    await waitFor(() => {
      expect(getActiveSheet().rowGroups).toMatchObject([
        { start: 1, end: 6, collapsed: false },
        { start: 2, end: 3, collapsed: true },
      ]);
      expect(within(container).getByRole("button", {
        name: "Show row outline level 2",
        pressed: true,
      })).toBeTruthy();
    });

    act(() => undo());
    await waitFor(() => {
      expect(getActiveSheet().rowGroups?.every((group) => !group.collapsed)).toBe(true);
      expect(within(container).getByRole("button", {
        name: "Show row outline level 3",
        pressed: true,
      })).toBeTruthy();
    });
  });

  it("copies a selected row from the row context menu", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(1, 0, "20");
      setCellInput(1, 1, "30");
    });

    rightClickRowHeader(container, 1);
    const menu = within(document.body).getByRole("menu", { name: "Row actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Copy" }));

    await waitFor(() => {
      const state = getSpreadsheetStoreDebugSnapshot();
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
      setCellInput(0, 1, "20");
      setCellInput(1, 1, "30");
    });

    rightClickColumnHeader(container, 1);
    const menu = within(document.body).getByRole("menu", { name: "Column actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Cut" }));

    await waitFor(() => {
      const state = getSpreadsheetStoreDebugSnapshot();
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
      setCellInput(0, 0, "20");
      setCellInput(0, 1, "30");
      setSelection({ row: 0, col: 0 }, { row: 0, col: 1 });
    });

    rightClickCell(container, 0, 0);
    await user.click(within(document.body).getByRole("menuitem", { name: "Copy" }));

    rightClickRowHeader(container, 2);
    const menu = within(document.body).getByRole("menu", { name: "Row actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Paste" }));

    await waitFor(() => {
      const state = getSpreadsheetStoreDebugSnapshot();
      expect(getCellData(state.activeSheetId, 2, 0)?.input).toBe("20");
      expect(getCellData(state.activeSheetId, 2, 1)?.input).toBe("30");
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
      setCellInput(0, 0, "20");
      setCellInput(0, 1, "30");
      setSelection({ row: 0, col: 0 }, { row: 0, col: 1 });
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
    expect(within(pasteSpecialMenu).getByRole("menuitem", { name: "Validation" })).toBeTruthy();
    expect(within(pasteSpecialMenu).queryByRole("menuitem", { name: "Column widths" })).toBeNull();
  });

  it("pastes values from the row context menu using the row anchor", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "=1+1");
      setCellInput(0, 1, "=2+2");
      setSelection({ row: 0, col: 0 }, { row: 0, col: 1 });
    });

    rightClickCell(container, 0, 0);
    await user.click(within(document.body).getByRole("menuitem", { name: "Copy" }));

    rightClickRowHeader(container, 2);
    const menu = within(document.body).getByRole("menu", { name: "Row actions" });
    await user.hover(within(menu).getByRole("menuitem", { name: "Paste special" }));
    const pasteSpecialMenu = await within(document.body).findByTestId("grid-context-menu-paste-special");
    fireEvent.click(within(pasteSpecialMenu).getByRole("menuitem", { name: "Values" }));

    await waitFor(() => {
      const state = getSpreadsheetStoreDebugSnapshot();
      expect(getCellData(state.activeSheetId, 2, 0)?.input).toBe("2");
      expect(getCellData(state.activeSheetId, 2, 1)?.input).toBe("4");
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
      setCellInput(0, 0, "20");
      setCellInput(1, 0, "30");
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
    });

    rightClickCell(container, 0, 0);
    await user.click(within(document.body).getByRole("menuitem", { name: "Copy" }));

    rightClickColumnHeader(container, 2);
    const menu = within(document.body).getByRole("menu", { name: "Column actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Paste" }));

    await waitFor(() => {
      const state = getSpreadsheetStoreDebugSnapshot();
      expect(getCellData(state.activeSheetId, 0, 2)?.input).toBe("20");
      expect(getCellData(state.activeSheetId, 1, 2)?.input).toBe("30");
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
      setCellInput(0, 0, "20");
      setCellInput(1, 0, "30");
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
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
    expect(within(pasteSpecialMenu).getByRole("menuitem", { name: "Validation" })).toBeTruthy();
    expect(within(pasteSpecialMenu).getByRole("menuitem", { name: "Column widths" })).toBeTruthy();
  });

  it("shows a column-scoped menu when right-clicking inside a selected whole column", () => {
    resetSpreadsheetStore({ persistence: null, rows: 20, cols: 10, displayLanguage: "en" });
    mockGridLayout();

    const { container } = render(<Spreadsheet />);

    act(() => {
      setSelection(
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
      setSelection(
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
      setCellInput(0, 0, "Status");
      setCellInput(1, 0, "Open");
      setCellInput(2, 0, "Closed");
      setCellInput(3, 0, "Open");
      setActiveCell({ row: 2, col: 0 });
    });

    rightClickCell(container, 2, 0);
    let menu = within(document.body).getByRole("menu", { name: "Cell actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Filter by cell value" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.filters?.criteria[0]).toEqual({ type: "equals", value: "Closed" });
      expect(sheet.filteredRows).toEqual({ 1: true, 3: true });
    });

    rightClickCell(container, 0, 0);
    menu = within(document.body).getByRole("menu", { name: "Cell actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Clear filter" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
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
      setCellInput(0, 0, "Scenario");
      setCellInput(1, 0, "Keep me");
      setCellInput(2, 0, "Also keep me");

      setCellInput(21, 5, "P1");
      setCellInput(21, 6, "12");
      setCellInput(22, 5, "P3");
      setCellInput(22, 6, "44");
      setCellInput(23, 5, "P1");
      setCellInput(23, 6, "55");
      setCellInput(24, 5, "P2");
      setCellInput(24, 6, "66");
      setCellInput(25, 5, "P3");
      setCellInput(25, 6, "77");
      setCellInput(26, 5, "P1");
      setCellInput(26, 6, "9");
      setActiveCell({ row: 23, col: 5 });
    });

    rightClickCell(container, 23, 5);
    const menu = within(document.body).getByRole("menu", { name: "Cell actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Filter by cell value" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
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
      setCellInput(0, 0, "Status");
      setCellInput(0, 1, "Amount");
      setCellInput(1, 0, "Open");
      setCellInput(1, 1, "10");
      setCellInput(2, 0, "Closed");
      setCellInput(2, 1, "20");
      setCellInput(3, 0, "Pending");
      setCellInput(3, 1, "30");
      setCellInput(4, 0, "Open");
      setCellInput(4, 1, "40");
      setSelection({ row: 0, col: 0 }, { row: 4, col: 1 });
    });

    rightClickCell(container, 2, 0);
    let menu = within(document.body).getByRole("menu", { name: "Cell actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Create filter" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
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
      const sheet = getActiveSheet();
      expect(sheet.filters?.criteria[0]).toEqual({ type: "equals", value: "Closed" });
      expect(sheet.filteredRows).toEqual({ 1: true, 3: true, 4: true });
    });

    filterDialog = within(document.body).getByRole("dialog", { name: "Filter Status" });
    await user.click(within(filterDialog).getByRole("button", { name: "Clear Filter" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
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
      setCellInput(0, 0, "Status");
      setCellInput(1, 0, "Open");
      setCellInput(2, 0, "Closed");
      setCellInput(3, 0, "Pending");
      setSelection({ row: 0, col: 0 }, { row: 3, col: 0 });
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
      expect(getActiveSheet().filters?.criteria[0]).toEqual({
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

  it("keeps the filter menu open for checklist scrolling and closes for grid scrolling", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({ persistence: null, rows: 20, cols: 10, displayLanguage: "en" });
    mockGridLayout();

    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "Status");
      setCellInput(1, 0, "Open");
      setCellInput(2, 0, "Closed");
      setCellInput(3, 0, "Pending");
      setSelection({ row: 0, col: 0 }, { row: 3, col: 0 });
    });

    rightClickCell(container, 1, 0);
    const contextMenu = within(document.body).getByRole("menu", { name: "Cell actions" });
    await user.click(within(contextMenu).getByRole("menuitem", { name: "Create filter" }));
    const trigger = await within(container).findByTestId("filter-header-button-0");
    await user.click(trigger);

    const filterDialog = within(document.body).getByRole("dialog", { name: "Filter Status" });
    const selectAll = within(filterDialog).getByTestId("filter-header-menu-select-all-checkbox");
    const checklistScroller = selectAll.closest("label")?.parentElement;
    expect(checklistScroller).toBeInstanceOf(HTMLElement);

    fireEvent.scroll(checklistScroller!);
    expect(within(document.body).getByRole("dialog", { name: "Filter Status" })).toBe(filterDialog);

    fireEvent.scroll(within(container).getByTestId("grid-root"));
    await waitFor(() => {
      expect(within(document.body).queryByRole("dialog", { name: "Filter Status" })).toBeNull();
    });
  });

  it("auto-applies compound text filters from the header button menu", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({ persistence: null, rows: 20, cols: 10, displayLanguage: "en" });
    mockGridLayout();

    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "Status");
      setCellInput(1, 0, "P1");
      setCellInput(2, 0, "Q1");
      setCellInput(3, 0, "P2");
      setCellInput(4, 0, "R3");
      setSelection({ row: 0, col: 0 }, { row: 4, col: 0 });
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
      const sheet = getActiveSheet();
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
      const sheet = getActiveSheet();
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
      setCellInput(0, 0, "Status");
      setCellInput(1, 0, "P1");
      setCellInput(2, 0, "P2");
      setCellInput(3, 0, "P3");

      setSelection({ row: 1, col: 0 }, { row: 1, col: 0 });
      formatSelectedCells({ bgColor: "#34A853" });
      setSelection({ row: 3, col: 0 }, { row: 3, col: 0 });
      formatSelectedCells({ bgColor: "#34A853" });
      setSelection({ row: 0, col: 0 }, { row: 3, col: 0 });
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
      const sheet = getActiveSheet();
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
      setCellInput(0, 0, "Status");
      setCellInput(1, 0, "P1");
      setCellInput(2, 0, "P2");
      setCellInput(3, 0, "P3");

      setSelection({ row: 1, col: 0 }, { row: 1, col: 0 });
      formatSelectedCells({ bgColor: "#34A853" });
      setSelection({ row: 0, col: 0 }, { row: 3, col: 0 });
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
      setCellInput(0, 0, "Status");
      setCellInput(1, 0, "Pending");
      setCellInput(2, 0, "Open");
      setCellInput(3, 0, "Closed");

      setSelection({ row: 2, col: 0 }, { row: 2, col: 0 });
      formatSelectedCells({ bgColor: "#34A853" });
      setSelection({ row: 0, col: 0 }, { row: 3, col: 0 });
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
      const store = getSpreadsheetStoreDebugSnapshot();
      expect(getCellData(store.activeSheetId, 1, 0)?.input).toBe("Open");
      expect(getCellData(store.activeSheetId, 1, 0)?.format?.bgColor).toBe("#34A853");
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
      setCellInput(0, 0, "Status");
      setCellInput(0, 1, "Amount");
      setCellInput(1, 0, "Pending");
      setCellInput(1, 1, "30");
      setCellInput(2, 0, "Open");
      setCellInput(2, 1, "10");
      setCellInput(3, 0, "Closed");
      setCellInput(3, 1, "20");
      setSelection({ row: 0, col: 0 }, { row: 3, col: 1 });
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
      const store = getSpreadsheetStoreDebugSnapshot();
      expect(getCellData(store.activeSheetId, 1, 0)?.input).toBe("Closed");
      expect(getCellData(store.activeSheetId, 2, 0)?.input).toBe("Open");
      expect(getCellData(store.activeSheetId, 3, 0)?.input).toBe("Pending");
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
      setCellInput(0, 0, "Product");
      setCellInput(0, 1, "Amount");
      setCellInput(1, 0, "P1");
      setCellInput(1, 1, "1,5");
      setCellInput(2, 0, "P2");
      setCellInput(2, 1, "3");
      setCellInput(3, 0, "P3");
      setCellInput(3, 1, "12,5");
      setSelection({ row: 0, col: 0 }, { row: 3, col: 1 });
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
    expect(getSpreadsheetStoreDebugSnapshot().decimalSeparator).toBe(",");
    expect(getSpreadsheetStoreDebugSnapshot().thousandsSeparator).toBe(".");

    await waitFor(() => {
      const sheet = getActiveSheet();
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
      const state = getSpreadsheetStoreDebugSnapshot();
      expect(getActiveSheet().hiddenRows?.[2]).toBe(true);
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
      const state = getSpreadsheetStoreDebugSnapshot();
      expect(getActiveSheet().hiddenRows?.[2]).toBeUndefined();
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
      const state = getSpreadsheetStoreDebugSnapshot();
      expect(getActiveSheet().hiddenColumns?.[2]).toBe(true);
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
      const state = getSpreadsheetStoreDebugSnapshot();
      expect(getActiveSheet().hiddenColumns?.[2]).toBeUndefined();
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
      setActiveCell({ row: 0, col: 2 });
      setCellInput(0, 0, "10");
      setCellInput(0, 1, "20");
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
      const store = getSpreadsheetStoreDebugSnapshot();
      expect(getCellData(store.activeSheetId, 0, 2)?.input).toBe("=SUM(A1,B1)");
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
      const store = getSpreadsheetStoreDebugSnapshot();
      expect(store.selection.activeCell).toEqual({ row: 0, col: 0 });
      expect(getCellData(store.activeSheetId, 0, 0)?.input).toBe("12");
      expect(unwrapCellValue(getCellData(store.activeSheetId, 0, 0)?.value ?? null)).toBe(12);
      expect(formulaBarInput.value).toBe("12");
    });

    clickCell(container, 0, 1);
    await waitFor(() => {
      expect(getSpreadsheetStoreDebugSnapshot().selection.activeCell).toEqual({ row: 0, col: 1 });
    });

    await user.click(formulaBarInput);
    await user.keyboard("=A1^2{Enter}");

    await waitFor(() => {
      const store = getSpreadsheetStoreDebugSnapshot();
      expect(store.selection.activeCell).toEqual({ row: 0, col: 1 });
      expect(getCellData(store.activeSheetId, 0, 1)?.input).toBe("=A1^2");
      expect(unwrapCellValue(getCellData(store.activeSheetId, 0, 1)?.value ?? null)).toBe(144);
      expect(formulaBarInput.value).toBe("=A1^2");
    });

    clickCell(container, 0, 2);
    await waitFor(() => {
      expect(getSpreadsheetStoreDebugSnapshot().selection.activeCell).toEqual({ row: 0, col: 2 });
    });

    await user.click(formulaBarInput);
    await user.keyboard("=(A1+5)%{Enter}");

    await waitFor(() => {
      const store = getSpreadsheetStoreDebugSnapshot();
      expect(store.selection.activeCell).toEqual({ row: 0, col: 2 });
      expect(getCellData(store.activeSheetId, 0, 2)?.input).toBe("=(A1+5)%");
      expect(unwrapCellValue(getCellData(store.activeSheetId, 0, 2)?.value ?? null)).toBe(0.17);
      expect(formulaBarInput.value).toBe("=(A1+5)%");
    });
  });

  it("keeps arrow-based formula ref insertion moving after hitting a named cell", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const grid = getGrid(container);

    act(() => {
      setActiveCell({ row: 3, col: 1 });
      setSelection({ row: 1, col: 1 }, { row: 1, col: 1 });
      expect(defineNamedRange("Revenue")).toBe(true);
      setActiveCell({ row: 3, col: 1 });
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
      setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
    });

    expect(nameBox.value).toBe("A1:B2");

    await user.click(nameBox);
    await user.clear(nameBox);
    await user.type(nameBox, "Sales");
    expect(nameBox.value).toBe("Sales");
    await user.type(nameBox, "{Enter}");

    await waitFor(() => {
      expect(getSpreadsheetStoreDebugSnapshot().namedRanges.SALES).toMatchObject({
        name: "Sales",
        sheetId: getSpreadsheetStoreDebugSnapshot().activeSheetId,
        start: { row: 0, col: 0 },
        end: { row: 1, col: 1 },
      });
    });
    expect(nameBox.value).toBe("Sales");

    act(() => {
      setActiveCell({ row: 2, col: 2 });
    });
    expect(nameBox.value).toBe("C3");

    act(() => {
      setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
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
      expect(getSpreadsheetStoreDebugSnapshot().namedRanges.SALES).toMatchObject({
        name: "Sales",
        sheetId: getSpreadsheetStoreDebugSnapshot().activeSheetId,
        start: { row: 0, col: 0 },
        end: { row: 0, col: 0 },
      });
    });

    act(() => {
      setActiveCell({ row: 2, col: 2 });
    });
    expect(nameBox.value).toBe("C3");

    await user.click(nameBox);
    await user.clear(nameBox);
    await user.type(nameBox, "Sales{Enter}");

    await waitFor(() => {
      expect(getSpreadsheetStoreDebugSnapshot().selection).toMatchObject({
        activeCell: { row: 0, col: 0 },
        ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      });
    });
    expect(getSpreadsheetStoreDebugSnapshot().namedRanges.SALES).toMatchObject({
      name: "Sales",
      sheetId: getSpreadsheetStoreDebugSnapshot().activeSheetId,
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
      targetSheetId = getSpreadsheetStoreDebugSnapshot().activeSheetId;
    });

    act(() => {
      const store = getSpreadsheetStoreDebugSnapshot();
      renameSheet(targetSheetId, "Input");
      setActiveSheet(targetSheetId);
      setSelection({ row: 1, col: 1 }, { row: 2, col: 2 });
      expect(defineNamedRange("Budget")).toBe(true);
      setActiveSheet(store.sheetOrder[0]!);
      setActiveCell({ row: 4, col: 4 });
    });

    expect(getSpreadsheetStoreDebugSnapshot().activeSheetId).not.toBe(targetSheetId);
    expect(nameBox.value).toBe("E5");

    await user.click(nameBox);
    await user.clear(nameBox);
    await user.type(nameBox, "Budget{Enter}");

    await waitFor(() => {
      expect(getSpreadsheetStoreDebugSnapshot().activeSheetId).toBe(targetSheetId);
      expect(getSpreadsheetStoreDebugSnapshot().selection).toMatchObject({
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
      expect(getSpreadsheetStoreDebugSnapshot().selection).toMatchObject({
        activeCell: { row: 3, col: 2 },
        ranges: [{ start: { row: 3, col: 2 }, end: { row: 3, col: 2 } }],
      });
    });
    expect(getSpreadsheetStoreDebugSnapshot().namedRanges.C4).toBeUndefined();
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
      expect(getSpreadsheetStoreDebugSnapshot().selection).toMatchObject({
        activeCell: { row: 4, col: 3 },
        ranges: [{ start: { row: 4, col: 3 }, end: { row: 4, col: 3 } }],
      });
    });
    expect(within(document.body).queryByRole("dialog", { name: "Go To" })).toBeNull();
    expect(getSpreadsheetStoreDebugSnapshot().recentGoToTargets).toEqual(["D5"]);
  });

  it("opens compact Find from the keyboard and selects matches", async () => {
    const user = userEvent.setup();
    render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "needle");
      setCellInput(0, 2, "needle");
      setCellInput(1, 0, "=SUM(2,3)");
      setActiveCell({ row: 0, col: 0 });
    });

    fireEvent.keyDown(document, { key: "f", ctrlKey: true });

    const dialog = within(document.body).getByRole("dialog", { name: "Find" });
    const input = within(dialog).getByLabelText("Find what") as HTMLInputElement;
    await user.type(input, "needle");
    await user.click(within(dialog).getByRole("button", { name: "Find Next" }));

    await waitFor(() => {
      expect(getSpreadsheetStoreDebugSnapshot().selection).toMatchObject({
        activeCell: { row: 0, col: 2 },
        ranges: [{ start: { row: 0, col: 2 }, end: { row: 0, col: 2 } }],
      });
    });
    expect(within(document.body).getByRole("dialog", { name: "Find" })).toBeTruthy();

    await user.click(within(dialog).getByRole("button", { name: "Find All" }));
    expect(within(dialog).getByText("2 cell(s) found")).toBeTruthy();
    await user.click(within(dialog).getByText("Sheet1!A1"));
    await waitFor(() => {
      expect(getSpreadsheetStoreDebugSnapshot().selection).toMatchObject({
        activeCell: { row: 0, col: 0 },
        ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      });
    });
    expect(getSpreadsheetStoreDebugSnapshot().recentGoToTargets).toEqual([]);

    await user.clear(input);
    await user.type(input, "SUM");
    await user.click(within(dialog).getByRole("button", { name: "Find Next" }));

    await waitFor(() => {
      expect(getSpreadsheetStoreDebugSnapshot().selection).toMatchObject({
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
    await user.click(within(panel).getByRole("button", { name: "Close inspector" }));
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
      setCellInput(0, 0, "old old");
      setCellInput(0, 1, "old");
    });

    fireEvent.keyDown(document, { key: "h", ctrlKey: true });

    const dialog = within(document.body).getByRole("dialog", { name: "Replace" });
    await user.type(within(dialog).getByLabelText("Find what"), "old");
    await user.type(within(dialog).getByLabelText("Replace with"), "new");
    await user.click(within(dialog).getByRole("button", { name: "Replace All" }));

    expect(within(dialog).getByText("3 replacement(s) made")).toBeTruthy();
    await waitFor(() => {
      const state = getSpreadsheetStoreDebugSnapshot();
      const sheet = state.sheets[state.activeSheetId]!;
      expect(sheet.cells[cellKey(0, 0)]?.input).toBe("new new");
      expect(sheet.cells[cellKey(0, 1)]?.input).toBe("new");
    });

    act(() => {
      undo();
    });

    await waitFor(() => {
      const state = getSpreadsheetStoreDebugSnapshot();
      const sheet = state.sheets[state.activeSheetId]!;
      expect(sheet.cells[cellKey(0, 0)]?.input).toBe("old old");
      expect(sheet.cells[cellKey(0, 1)]?.input).toBe("old");
    });
  });

  it("replaces the highlighted Find match and advances to the next match", async () => {
    const user = userEvent.setup();
    render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "old");
      setCellInput(0, 1, "old");
      setActiveCell({ row: 0, col: 0 });
    });

    fireEvent.keyDown(document, { key: "f", ctrlKey: true });

    const dialog = within(document.body).getByRole("dialog", { name: "Find" });
    await user.type(within(dialog).getByLabelText("Find what"), "old");
    await user.click(within(dialog).getByRole("button", { name: "Find Next" }));

    await waitFor(() => {
      expect(getSpreadsheetStoreDebugSnapshot().selection.activeCell).toEqual({ row: 0, col: 1 });
    });

    await user.click(within(dialog).getByRole("button", { name: "Replace" }));
    await user.type(within(dialog).getByLabelText("Replace with"), "new");
    let replaceButtons = within(dialog).getAllByRole("button", { name: "Replace" });
    await user.click(replaceButtons[replaceButtons.length - 1]!);

    await waitFor(() => {
      const state = getSpreadsheetStoreDebugSnapshot();
      const sheet = state.sheets[state.activeSheetId]!;
      expect(sheet.cells[cellKey(0, 0)]?.input).toBe("old");
      expect(sheet.cells[cellKey(0, 1)]?.input).toBe("new");
      expect(state.selection.activeCell).toEqual({ row: 0, col: 0 });
    });

    replaceButtons = within(dialog).getAllByRole("button", { name: "Replace" });
    await user.click(replaceButtons[replaceButtons.length - 1]!);

    await waitFor(() => {
      const state = getSpreadsheetStoreDebugSnapshot();
      const sheet = state.sheets[state.activeSheetId]!;
      expect(sheet.cells[cellKey(0, 0)]?.input).toBe("new");
      expect(sheet.cells[cellKey(0, 1)]?.input).toBe("new");
      expect(state.selection.activeCell).toEqual({ row: 0, col: 0 });
    });
  });

  it("keeps the modeless Find and Replace panel compact and matches settings label styling", async () => {
    const user = userEvent.setup();
    render(<Spreadsheet />);

    fireEvent.keyDown(document, { key: "f", ctrlKey: true });

    const dialog = within(document.body).getByRole("dialog", { name: "Find" });
    const findWhatLabel = within(dialog).getByText("Find what");
    expect(dialog.getAttribute("aria-modal")).toBe("false");
    expect(within(document.body).getByTestId("find-panel-layer").className)
      .toContain("pointer-events-none");
    expect(dialog.className).toContain("max-h-[calc(100vh-96px)]");
    expect(findWhatLabel.className).toContain("text-[13px]");
    expect(findWhatLabel.className).toContain("font-medium");
    expect(findWhatLabel.className).toContain("text-gray-700");
    expect(findWhatLabel.className).not.toContain("uppercase");
    expect(findWhatLabel.className).not.toContain("tracking-");

    await user.click(within(dialog).getByRole("button", { name: "Replace" }));

    expect(dialog.className).not.toContain("h-[300px]");
    const replaceWithLabel = within(dialog).getByText("Replace with");
    expect(replaceWithLabel.className).toContain("text-[13px]");
    expect(replaceWithLabel.className).toContain("font-medium");
    expect(replaceWithLabel.className).toContain("text-gray-700");
    expect(replaceWithLabel.className).not.toContain("uppercase");
    expect(replaceWithLabel.className).not.toContain("tracking-");

    await user.click(within(dialog).getByRole("button", { name: "Options >>" }));

    expect(dialog.className).not.toContain("h-[456px]");
    const optionsLabel = within(dialog).getByText("Options", { selector: "div" });
    expect(optionsLabel.className).toContain("text-[13px]");
    expect(optionsLabel.className).toContain("font-medium");
    expect(optionsLabel.className).toContain("text-gray-700");
    expect(optionsLabel.className).not.toContain("uppercase");
    expect(optionsLabel.className).not.toContain("tracking-");

    await user.click(within(dialog).getByRole("button", { name: "Find" }));

    expect(dialog.className).not.toContain("h-[456px]");
  });

  it("creates a table from the compact Create Table dialog", async () => {
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "Product");
      setCellInput(0, 1, "Qty");
      setCellInput(1, 0, "Tea");
      setCellInput(1, 1, "3");
      setActiveCell({ row: 1, col: 1 });
    });

    fireEvent.keyDown(document, { key: "t", ctrlKey: true });

    const dialog = within(document.body).getByRole("dialog", { name: "Create Table" });
    const input = within(dialog).getByTestId("create-table-range-input") as HTMLInputElement;
    expect(input.value).toBe("=$A$1:$B$2");
    expect(
      within(dialog).getByRole("button", { name: "Use current selection" }).getAttribute("aria-pressed"),
    ).toBeNull();

    fireEvent.click(within(dialog).getByRole("button", { name: "OK" }));

    await waitFor(() => {
      expect(Object.values(getSpreadsheetStoreDebugSnapshot().tables)).toHaveLength(1);
    });
    const table = Object.values(getSpreadsheetStoreDebugSnapshot().tables)[0];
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
    expect(getSpreadsheetStoreDebugSnapshot().selection).toMatchObject({
      activeCell: { row: 0, col: 0 },
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 1, col: 1 } }],
    });
    const canvas = getGridCanvas(container);
    await waitFor(() => {
      expect(getCurrentCanvasFillRectOperations(canvas).length).toBeGreaterThan(0);
      expect(findLastCanvasTextOperation(canvas, "Product")).toBeTruthy();
    });
    expect(within(document.body).queryByRole("dialog", { name: "Create Table" })).toBeNull();
    expect(within(container).getByRole("button", { name: "Create table" })).toBeTruthy();
  });

  it("renames and converts the active table from the toolbar", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "Product");
      setCellInput(0, 1, "Qty");
      setCellInput(1, 0, "Tea");
      setCellInput(1, 1, "3");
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
      const table = Object.values(getSpreadsheetStoreDebugSnapshot().tables)[0];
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
      expect(Object.values(getSpreadsheetStoreDebugSnapshot().tables)[0]?.name).toBe("SalesData");
    });

    await user.click(within(tableMenu).getByRole("button", { name: "Convert to range" }));

    await waitFor(() => {
      expect(Object.values(getSpreadsheetStoreDebugSnapshot().tables)).toHaveLength(0);
    });
    expect(getCellData(
      getSpreadsheetStoreDebugSnapshot().activeSheetId,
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
      setCellInput(0, 0, "Product");
      setCellInput(0, 1, "Qty");
      setCellInput(0, 2, "Price");
      setCellInput(1, 0, "Tea");
      setCellInput(1, 1, "2");
      setCellInput(1, 2, "5");
      setCellInput(2, 0, "Coffee");
      setCellInput(2, 1, "3");
      setCellInput(2, 2, "7");
      setCellInput(3, 0, "Tea");
      setCellInput(3, 1, "2");
      setCellInput(3, 2, "9");
      setCellInput(3, 4, "outside");
      setCellInput(4, 0, "Mint");
      setCellInput(4, 1, "4");
      setCellInput(4, 2, "11");
      expect(createTableFromReference("A1:C5", true).ok).toBe(true);
      setActiveCell({ row: 1, col: 0 });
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
      const state = getSpreadsheetStoreDebugSnapshot();
      const table = Object.values(state.tables)[0];
      expect(table?.range).toEqual({
        start: { row: 0, col: 0 },
        end: { row: 3, col: 2 },
      });
      expect(getCellData(state.activeSheetId, 1, 0)?.input).toBe("Tea");
      expect(getCellData(state.activeSheetId, 2, 0)?.input).toBe("Coffee");
      expect(getCellData(state.activeSheetId, 3, 0)?.input).toBe("Mint");
      expect(getCellData(state.activeSheetId, 3, 4)?.input).toBe("outside");
      expect(getCellData(state.activeSheetId, 4, 0)).toBeUndefined();
    });
    await waitFor(() => {
      expect(within(document.body).queryByRole("dialog", { name: "Remove Duplicates" })).toBeNull();
      expect(within(document.body).getByTestId("grid-root")).toBe(document.activeElement);
    });
  });

  it("removes duplicates from an ordinary range through shared cleanup entry points", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "Product");
      setCellInput(0, 1, "Qty");
      setCellInput(0, 2, "Price");
      setCellInput(1, 0, "Tea");
      setCellInput(1, 1, "2");
      setCellInput(1, 2, "5");
      setCellInput(2, 0, "Coffee");
      setCellInput(2, 1, "3");
      setCellInput(2, 2, "7");
      setCellInput(3, 0, "tea");
      setCellInput(3, 1, "2");
      setCellInput(3, 2, "9");
      setCellInput(4, 0, "Mint");
      setCellInput(4, 1, "4");
      setCellInput(4, 2, "11");
      setCellInput(4, 4, "outside");
      setSelection({ row: 0, col: 0 }, { row: 4, col: 2 });
    });

    const toolbarCommand = within(container).getByRole("button", {
      name: "Remove duplicates...",
    });
    expect(toolbarCommand.getAttribute("data-command-id")).toBe("remove-duplicates");

    const cleanupMenu = openAppSubmenu(container, "Data", "Data cleanup");
    const dataCommand = within(cleanupMenu).getByRole("menuitem", {
      name: "Remove duplicates...",
    });
    expect(dataCommand.getAttribute("data-command-id")).toBe("remove-duplicates");
    await user.keyboard("{Escape}");

    fireEvent.keyDown(document, { key: "/", altKey: true });
    const finder = within(document.body).getByRole("dialog", { name: "Command finder" });
    await user.type(within(finder).getByTestId("command-finder-input"), "remove duplicates");
    expect(within(finder).getByRole("option", { name: /Remove duplicates/ })
      .getAttribute("data-command-id")).toBe("remove-duplicates");
    await user.keyboard("{Escape}");

    rightClickCell(container, 2, 1);
    const contextMenu = within(document.body).getByRole("menu", { name: "Cell actions" });
    const contextCommand = within(contextMenu).getByRole("menuitem", {
      name: "Remove duplicates...",
    });
    expect(contextCommand.getAttribute("data-command-id")).toBe("remove-duplicates");
    await user.click(contextCommand);

    const dialog = within(document.body).getByRole("dialog", { name: "Remove Duplicates" });
    expect(within(dialog).getByText(/A1:C5/)).toBeTruthy();
    expect((within(dialog).getByTestId("remove-duplicates-has-headers") as HTMLInputElement)
      .checked).toBe(true);
    await user.click(within(dialog).getByRole("checkbox", { name: "Price" }));
    await user.click(within(dialog).getByRole("button", { name: "OK" }));

    await waitFor(() => {
      const state = getSpreadsheetStoreDebugSnapshot();
      expect(getCellData(state.activeSheetId, 1, 0)?.input).toBe("Tea");
      expect(getCellData(state.activeSheetId, 2, 0)?.input).toBe("Coffee");
      expect(getCellData(state.activeSheetId, 3, 0)?.input).toBe("Mint");
      expect(getCellData(state.activeSheetId, 4, 0)).toBeUndefined();
      expect(getCellData(state.activeSheetId, 4, 4)?.input).toBe("outside");
      expect(state.selection.ranges[0]).toEqual({
        start: { row: 0, col: 0 },
        end: { row: 3, col: 2 },
      });
    });
    expect(within(document.body).queryByRole("dialog", { name: "Remove Duplicates" }))
      .toBeNull();
  });

  it("trims whitespace through one shared cleanup command without changing formulas", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "  Tea   house  ");
      setCellInput(0, 1, '=\"  formula   text  \"');
      setSelection({ row: 0, col: 0 }, { row: 0, col: 1 });
    });

    const toolbarCommand = within(container).getByRole("button", {
      name: "Trim whitespace",
    });
    expect(toolbarCommand.getAttribute("data-command-id")).toBe("trim-whitespace");

    const cleanupMenu = openAppSubmenu(container, "Data", "Data cleanup");
    const dataCommand = within(cleanupMenu).getByRole("menuitem", { name: "Trim whitespace" });
    expect(dataCommand.getAttribute("data-command-id")).toBe("trim-whitespace");
    await user.keyboard("{Escape}");

    fireEvent.keyDown(document, { key: "/", altKey: true });
    const finder = within(document.body).getByRole("dialog", { name: "Command finder" });
    await user.type(within(finder).getByTestId("command-finder-input"), "trim whitespace");
    expect(within(finder).getByRole("option", { name: /Trim whitespace/ })
      .getAttribute("data-command-id")).toBe("trim-whitespace");
    await user.keyboard("{Escape}");

    rightClickCell(container, 0, 0);
    const contextMenu = within(document.body).getByRole("menu", { name: "Cell actions" });
    const contextCommand = within(contextMenu).getByRole("menuitem", {
      name: "Trim whitespace",
    });
    expect(contextCommand.getAttribute("data-command-id")).toBe("trim-whitespace");
    await user.click(contextCommand);

    await waitFor(() => {
      const state = getSpreadsheetStoreDebugSnapshot();
      expect(getCellData(state.activeSheetId, 0, 0)?.input).toBe("Tea house");
      expect(getCellData(state.activeSheetId, 0, 1)).toMatchObject({
        input: '=\"  formula   text  \"',
        source: { kind: "formula" },
        value: "  formula   text  ",
      });
      expect(within(document.body).queryByRole("menu", { name: "Cell actions" })).toBeNull();
      expect(within(document.body).getByTestId("grid-root")).toBe(document.activeElement);
    });

    act(() => undo());
    expect(getCellData(getSpreadsheetStoreDebugSnapshot().activeSheetId, 0, 0)?.input)
      .toBe("  Tea   house  ");
    act(() => redo());
    expect(getCellData(getSpreadsheetStoreDebugSnapshot().activeSheetId, 0, 0)?.input)
      .toBe("Tea house");
  });

  it("executes Trim Whitespace from Data and restores grid focus", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    act(() => {
      setCellInput(0, 0, "  Data   menu  ");
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });

    const cleanupMenu = openAppSubmenu(container, "Data", "Data cleanup");
    await user.click(within(cleanupMenu).getByRole("menuitem", { name: "Trim whitespace" }));

    await waitFor(() => {
      const state = getSpreadsheetStoreDebugSnapshot();
      expect(getCellData(state.activeSheetId, 0, 0)?.input).toBe("Data menu");
      expect(within(document.body).getByTestId("grid-root")).toBe(document.activeElement);
    });
  });

  it("executes Trim Whitespace from the command finder and restores grid focus", async () => {
    const user = userEvent.setup();
    render(<Spreadsheet />);
    act(() => {
      setCellInput(0, 0, "  Command   finder  ");
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });

    fireEvent.keyDown(document, { key: "/", altKey: true });
    const finder = within(document.body).getByRole("dialog", { name: "Command finder" });
    await user.type(within(finder).getByTestId("command-finder-input"), "trim whitespace");
    await user.click(within(finder).getByRole("option", { name: /Trim whitespace/ }));

    await waitFor(() => {
      const state = getSpreadsheetStoreDebugSnapshot();
      expect(getCellData(state.activeSheetId, 0, 0)?.input).toBe("Command finder");
      expect(within(document.body).queryByRole("dialog", { name: "Command finder" }))
        .toBeNull();
      expect(within(document.body).getByTestId("grid-root")).toBe(document.activeElement);
    });
  });

  it("executes Trim Whitespace from the compact toolbar and restores grid focus", async () => {
    vi.stubGlobal("matchMedia", vi.fn((query: string): MediaQueryList => ({
      matches: true,
      media: query,
      onchange: null,
      addEventListener: vi.fn(),
      removeEventListener: vi.fn(),
      addListener: vi.fn(),
      removeListener: vi.fn(),
      dispatchEvent: vi.fn(() => true),
    })));
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    act(() => {
      setCellInput(0, 0, "  Compact   toolbar  ");
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });

    const moreTools = await within(container).findByRole("button", { name: "More tools" });
    await user.click(moreTools);
    const menu = within(document.body).getByRole("menu", { name: "More tools" });
    const command = within(menu).getByRole("menuitem", { name: "Trim whitespace" });
    expect(command.getAttribute("data-command-id")).toBe("trim-whitespace");
    await user.click(command);

    await waitFor(() => {
      const state = getSpreadsheetStoreDebugSnapshot();
      expect(getCellData(state.activeSheetId, 0, 0)?.input).toBe("Compact toolbar");
      expect(within(document.body).queryByRole("menu", { name: "More tools" })).toBeNull();
      expect(within(document.body).getByTestId("grid-root")).toBe(document.activeElement);
    });
  });

  it("groups the compact toolbar menu and supports menu keyboard navigation", async () => {
    vi.stubGlobal("matchMedia", vi.fn((query: string): MediaQueryList => ({
      matches: true,
      media: query,
      onchange: null,
      addEventListener: vi.fn(),
      removeEventListener: vi.fn(),
      addListener: vi.fn(),
      removeListener: vi.fn(),
      dispatchEvent: vi.fn(() => true),
    })));
    const { container } = render(<Spreadsheet />);
    const trigger = await within(container).findByRole("button", { name: "More tools" });

    trigger.focus();
    fireEvent.keyDown(trigger, { key: "ArrowDown" });
    const menu = await within(document.body).findByRole("menu", { name: "More tools" });
    expect(within(menu).getByRole("group", { name: "Data" })).toBeTruthy();
    expect(within(menu).getByRole("group", { name: "Format" })).toBeTruthy();
    expect(within(menu).getByRole("group", { name: "View" })).toBeTruthy();
    expect(within(menu).getByRole("group", { name: "Insert" })).toBeTruthy();

    const enabledItems = Array.from(
      menu.querySelectorAll<HTMLElement>('[role^="menuitem"]:not(:disabled)'),
    );
    await waitFor(() => expect(document.activeElement).toBe(enabledItems[0]));

    fireEvent.keyDown(document.activeElement!, { key: "End" });
    expect(document.activeElement).toBe(enabledItems[enabledItems.length - 1]);
    fireEvent.keyDown(document.activeElement!, { key: "Home" });
    expect(document.activeElement).toBe(enabledItems[0]);

    const alignment = within(menu).getByRole("menuitem", { name: "Alignment" });
    alignment.focus();
    fireEvent.keyDown(alignment, { key: "ArrowRight" });
    const alignLeft = await within(menu).findByRole("menuitemradio", { name: "Align Left" });
    await waitFor(() => expect(document.activeElement).toBe(alignLeft));
    fireEvent.keyDown(alignLeft, { key: "ArrowLeft" });
    await waitFor(() => expect(document.activeElement).toBe(alignment));
    expect(within(menu).queryByRole("group", { name: "Alignment" })).toBeNull();

    fireEvent.keyDown(document.activeElement!, { key: "Escape" });

    await waitFor(() => {
      expect(within(document.body).queryByRole("menu", { name: "More tools" })).toBeNull();
      expect(document.activeElement).toBe(trigger);
    });
  });

  it("localizes the Trim Whitespace command label without changing spreadsheet locale", async () => {
    resetSpreadsheetStore({
      persistence: null,
      rows: 20,
      cols: 10,
      displayLanguage: "fr",
      locale: "en-US",
    });
    const { container } = render(<Spreadsheet />);

    const cleanupMenu = openAppSubmenu(container, "Données", "Nettoyage des données");
    expect(within(cleanupMenu).getByRole("menuitem", {
      name: "Supprimer les espaces superflus",
    }).getAttribute("data-command-id")).toBe("trim-whitespace");
    expect(getSpreadsheetStoreDebugSnapshot().locale).toBe("en-US");
  });

  it("sorts the active table from the toolbar dialog", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "Region");
      setCellInput(0, 1, "Product");
      setCellInput(0, 2, "Qty");
      setCellInput(1, 0, "West");
      setCellInput(1, 1, "Tea");
      setCellInput(1, 2, "1");
      setCellInput(2, 0, "East");
      setCellInput(2, 1, "Pear");
      setCellInput(2, 2, "2");
      setCellInput(2, 4, "outside");
      setCellInput(3, 0, "East");
      setCellInput(3, 1, "Banana");
      setCellInput(3, 2, "5");
      expect(createTableFromReference("A1:C4", true).ok).toBe(true);
      setActiveCell({ row: 1, col: 0 });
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
      const state = getSpreadsheetStoreDebugSnapshot();
      expect(getCellData(state.activeSheetId, 1, 1)?.input).toBe("Banana");
      expect(getCellData(state.activeSheetId, 2, 1)?.input).toBe("Pear");
      expect(getCellData(state.activeSheetId, 3, 1)?.input).toBe("Tea");
      expect(getCellData(state.activeSheetId, 2, 4)?.input).toBe("outside");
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
      setCellInput(0, 0, "Region");
      setCellInput(0, 1, "Product");
      setCellInput(1, 0, "West");
      setCellInput(1, 1, "Tea");
      expect(createTableFromReference("A1:B2", true).ok).toBe(true);
      setActiveCell({ row: 1, col: 0 });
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
      setCellInput(0, 0, "Product");
      setCellInput(0, 1, "Qty");
      setCellInput(1, 0, "Tea");
      setCellInput(1, 1, "3");
      expect(createTableFromReference("A1:B2", true).ok).toBe(true);
      setActiveCell({ row: 0, col: 1 });
    });

    await user.click(within(container).getByTestId("toolbar-table-options"));

    const tableMenu = await within(container).findByTestId("toolbar-table-menu");
    const totalToggle = within(tableMenu).getByRole("checkbox", { name: "Total row" }) as HTMLInputElement;
    expect(totalToggle.checked).toBe(false);
    expect(totalToggle.closest("label")?.className).toContain("whitespace-nowrap");

    await user.click(totalToggle);

    await waitFor(() => {
      const state = getSpreadsheetStoreDebugSnapshot();
      const table = Object.values(state.tables)[0];
      expect(table?.showTotals).toBe(true);
      expect(getCellData(state.activeSheetId, 2, 0)?.input).toBe("Total");
    });

    expect(within(tableMenu).queryByTestId("toolbar-table-total-function")).toBeNull();

    const canvas = getGridCanvas(container);
    await waitFor(() => {
      expect(findLastCanvasTextOperation(canvas, "Total")).toBeTruthy();
      expect(getCurrentCanvasFillRectOperations(canvas).length).toBeGreaterThan(0);
    });
  });

  it("updates table style options from the toolbar", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "Product");
      setCellInput(0, 1, "Qty");
      setCellInput(0, 2, "Amount");
      setCellInput(0, 3, "Tax");
      setCellInput(1, 0, "Tea");
      setCellInput(1, 1, "3");
      setCellInput(1, 2, "30");
      setCellInput(1, 3, "3");
      setCellInput(2, 0, "Coffee");
      setCellInput(2, 1, "2");
      setCellInput(2, 2, "20");
      setCellInput(2, 3, "2");
      expect(createTableFromReference("A1:D3", true).ok).toBe(true);
      setActiveCell({ row: 1, col: 0 });
    });

    let tableId = "";
    await waitFor(() => {
      const table = Object.values(getSpreadsheetStoreDebugSnapshot().tables)[0];
      expect(table).toBeTruthy();
      tableId = table!.id;
      expect(within(container).getByTestId("filter-header-button-0")).toBeTruthy();
    });
    const canvas = getGridCanvas(container);
    await waitFor(() => {
      expect(findLastCanvasTextOperation(canvas, "Product")).toBeTruthy();
      expect(findLastCanvasTextOperation(canvas, "Tea")).toBeTruthy();
    });

    act(() => {
      const store = getSpreadsheetStoreDebugSnapshot();
      expect(dispatchFilterHeaderMenuCommand({
        kind: "setFilterCriterion",
        filterTarget: { kind: "table", sheetId: store.activeSheetId, tableId },
        col: 0,
        criterion: { type: "equals", value: "Tea" },
      })).toBe(true);
    });
    await waitFor(() => {
      const state = getSpreadsheetStoreDebugSnapshot();
      expect(state.tables[tableId]?.filter?.criteria[0]).toEqual({ type: "equals", value: "Tea" });
      expect(getActiveSheet().filteredRows).toEqual({ 2: true });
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
      const state = getSpreadsheetStoreDebugSnapshot();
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
      expect(getActiveSheet().filteredRows).toEqual({});
    });
    expect(within(container).queryByTestId("filter-header-button-0")).toBeNull();

    await waitFor(() => {
      expect(getCurrentCanvasFillRectOperations(canvas).length).toBeGreaterThan(0);
      expect(findLastCanvasTextOperation(canvas, "Tea")?.font).toContain("700");
      expect(findLastCanvasTextOperation(canvas, "Product")).toBeUndefined();
      expect(findLastCanvasTextOperation(canvas, "Amount")).toBeUndefined();
    });
  });

  it("fills calculated table columns from formula bar edits", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "Product");
      setCellInput(0, 1, "Qty");
      setCellInput(0, 2, "Price");
      setCellInput(0, 3, "Amount");
      setCellInput(1, 0, "Tea");
      setCellInput(1, 1, "2");
      setCellInput(1, 2, "5");
      setCellInput(2, 0, "Coffee");
      setCellInput(2, 1, "3");
      setCellInput(2, 2, "7");
      expect(createTableFromReference("A1:D3", true).ok).toBe(true);
      setActiveCell({ row: 1, col: 3 });
    });

    const formulaBarInput = getFormulaBarInput(container);
    await user.click(formulaBarInput);
    fireEvent.change(formulaBarInput, {
      target: { value: "=[@Qty]*[@Price]" },
    });
    fireEvent.keyDown(formulaBarInput, { key: "Enter", code: "Enter" });

    await waitFor(() => {
      const state = getSpreadsheetStoreDebugSnapshot();
      const table = Object.values(state.tables)[0];
      expect(table?.columns[3]?.calculatedFormula).toBe("=[@Qty]*[@Price]");
      expect(getCellData(state.activeSheetId, 1, 3)?.input).toBe("=[@Qty]*[@Price]");
      expect(getCellData(state.activeSheetId, 2, 3)?.input).toBe("=[@Qty]*[@Price]");
      expect(unwrapCellValue(getCellData(state.activeSheetId, 1, 3)?.value ?? null)).toBe(10);
      expect(unwrapCellValue(getCellData(state.activeSheetId, 2, 3)?.value ?? null)).toBe(21);
    });
  });

  it("edits table body rows from the cell context menu", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "Product");
      setCellInput(0, 1, "Qty");
      setCellInput(1, 0, "Tea");
      setCellInput(1, 1, "3");
      setCellInput(2, 0, "Coffee");
      setCellInput(2, 1, "4");
      expect(createTableFromReference("A1:B3", true).ok).toBe(true);
      const table = Object.values(getSpreadsheetStoreDebugSnapshot().tables)[0];
      expect(table).toBeTruthy();
      expect(dispatchToolbarTableCommand({
        kind: "setTableTotalRow",
        tableId: table!.id,
        value: true,
      })).toBe(true);
      expect(setTableColumnTotal(table!.id, 1, "sum")).toBeTruthy();
      setActiveCell({ row: 1, col: 0 });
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
      const state = getSpreadsheetStoreDebugSnapshot();
      const table = Object.values(state.tables)[0];
      expect(table?.range).toEqual({
        start: { row: 0, col: 0 },
        end: { row: 4, col: 1 },
      });
      expect(getCellData(state.activeSheetId, 2, 0)).toBeUndefined();
      expect(getCellData(state.activeSheetId, 4, 1)?.input).toBe("=SUBTOTAL(109,[Qty])");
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
      const state = getSpreadsheetStoreDebugSnapshot();
      const table = Object.values(state.tables)[0];
      expect(table?.range).toEqual({
        start: { row: 0, col: 0 },
        end: { row: 3, col: 1 },
      });
      expect(getCellData(state.activeSheetId, 3, 1)?.input).toBe("=SUBTOTAL(109,[Qty])");
    });
  });

  it("edits table columns from the cell context menu", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "Product");
      setCellInput(0, 1, "Qty");
      setCellInput(0, 2, "Price");
      setCellInput(1, 0, "Tea");
      setCellInput(1, 1, "2");
      setCellInput(1, 2, "5");
      setCellInput(2, 0, "Coffee");
      setCellInput(2, 1, "3");
      setCellInput(2, 2, "7");
      expect(createTableFromReference("A1:C3", true).ok).toBe(true);
      const table = Object.values(getSpreadsheetStoreDebugSnapshot().tables)[0];
      expect(table).toBeTruthy();
      expect(dispatchToolbarTableCommand({
        kind: "setTableTotalRow",
        tableId: table!.id,
        value: true,
      })).toBe(true);
      expect(setTableColumnTotal(table!.id, 2, "sum")).toBeTruthy();
      setActiveCell({ row: 1, col: 1 });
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
      const state = getSpreadsheetStoreDebugSnapshot();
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
      expect(getCellData(state.activeSheetId, 0, 1)?.input).toBe("Column2");
      expect(getCellData(state.activeSheetId, 3, 3)?.input).toBe("=SUBTOTAL(109,[Price])");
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
      const state = getSpreadsheetStoreDebugSnapshot();
      const table = Object.values(state.tables)[0];
      expect(table?.range).toEqual({
        start: { row: 0, col: 0 },
        end: { row: 3, col: 2 },
      });
      expect(table?.columns.map((column) => column.name)).toEqual(["Product", "Qty", "Price"]);
      expect(getCellData(state.activeSheetId, 3, 2)?.input).toBe("=SUBTOTAL(109,[Price])");
    });
  });

  it("uses visible table bounds for hidden-header table column context actions", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "Product");
      setCellInput(0, 1, "Qty");
      setCellInput(0, 2, "Price");
      setCellInput(1, 0, "Tea");
      setCellInput(1, 1, "2");
      setCellInput(1, 2, "5");
      setCellInput(2, 0, "Coffee");
      setCellInput(2, 1, "3");
      setCellInput(2, 2, "7");
      expect(createTableFromReference("A1:C3", true).ok).toBe(true);
      const table = Object.values(getSpreadsheetStoreDebugSnapshot().tables)[0];
      expect(table).toBeTruthy();
      expect(dispatchToolbarTableCommand({
        kind: "setTableStyleOption",
        option: "showHeaderRow",
        tableId: table!.id,
        value: false,
      })).toBe(true);
      setActiveCell({ row: 1, col: 1 });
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
      const state = getSpreadsheetStoreDebugSnapshot();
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
      const state = getSpreadsheetStoreDebugSnapshot();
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
      setCellInput(0, 0, "Product");
      setCellInput(0, 1, "Qty");
      setCellInput(1, 0, "Tea");
      setCellInput(1, 1, "3");
      expect(createTableFromReference("A1:B2", true).ok).toBe(true);
      const table = Object.values(getSpreadsheetStoreDebugSnapshot().tables)[0];
      expect(table).toBeTruthy();
      expect(dispatchToolbarTableCommand({
        kind: "setTableTotalRow",
        tableId: table!.id,
        value: true,
      })).toBe(true);
      expect(getSpreadsheetStoreDebugSnapshot().tables[table!.id]?.showTotals).toBe(true);
      setActiveCell({ row: 2, col: 1 });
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
      const state = getSpreadsheetStoreDebugSnapshot();
      const table = Object.values(state.tables)[0];
      expect(table?.columns[1].total).toEqual({ function: "average" });
      expect(getCellData(state.activeSheetId, 2, 1)?.input).toBe("=SUBTOTAL(101,[Qty])");
      expect(within(container).queryByTestId("table-total-function-menu")).toBeNull();
    });
  });

  it("keeps localized table total function menu labels unwrapped", async () => {
    resetSpreadsheetStore({ persistence: null, rows: 20, cols: 10, displayLanguage: "fr" });
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "Produit");
      setCellInput(0, 1, "Quantite");
      setCellInput(1, 0, "P1");
      setCellInput(1, 1, "3");
      expect(createTableFromReference("A1:B2", true).ok).toBe(true);
      const table = Object.values(getSpreadsheetStoreDebugSnapshot().tables)[0];
      expect(table).toBeTruthy();
      expect(dispatchToolbarTableCommand({
        kind: "setTableTotalRow",
        tableId: table!.id,
        value: true,
      })).toBe(true);
      expect(getSpreadsheetStoreDebugSnapshot().tables[table!.id]?.showTotals).toBe(true);
      setActiveCell({ row: 2, col: 1 });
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
      setCellInput(0, 0, "Status");
      setCellInput(0, 1, "Amount");
      setCellInput(1, 0, "Open");
      setCellInput(1, 1, "10");
      setCellInput(2, 0, "Closed");
      setCellInput(2, 1, "20");
      setCellInput(3, 0, "Open");
      setCellInput(3, 1, "30");
      expect(createTableFromReference("A1:B4", true).ok).toBe(true);
    });

    let tableId = "";
    await waitFor(() => {
      const table = Object.values(getSpreadsheetStoreDebugSnapshot().tables)[0];
      expect(table).toBeTruthy();
      tableId = table!.id;
      const trigger = within(container).getByTestId("filter-header-button-0");
      expect(trigger.getAttribute("data-filter-target")).toBe(
        `table:${getSpreadsheetStoreDebugSnapshot().activeSheetId}:${tableId}`,
      );
    });

    await user.click(within(container).getByTestId("filter-header-button-0"));
    const filterDialog = within(document.body).getByRole("dialog", { name: "Filter Status" });
    await user.click(within(filterDialog).getByRole("checkbox", { name: /Closed/ }));

    await waitFor(() => {
      const state = getSpreadsheetStoreDebugSnapshot();
      const table = state.tables[tableId];
      expect(table?.filter?.criteria[0]).toEqual({
        type: "equals",
        value: "Open",
      });
      expect(getActiveSheet().filters).toBeUndefined();
      expect(getActiveSheet().filteredRows).toEqual({ 2: true });
      expect(createToolbarActionsViewModel().filter.canClearFilters).toBe(false);
    });

    await user.click(within(filterDialog).getByRole("button", { name: "Clear Filter" }));
    await waitFor(() => {
      const state = getSpreadsheetStoreDebugSnapshot();
      expect(state.tables[tableId]?.filter).toBeUndefined();
      expect(getActiveSheet().filteredRows).toEqual({});
    });
  });

  it("sorts a table from its header dropdown and marks the sorted header", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "Status");
      setCellInput(0, 1, "Amount");
      setCellInput(1, 0, "Pending");
      setCellInput(1, 1, "30");
      setCellInput(2, 0, "Open");
      setCellInput(2, 1, "10");
      setCellInput(3, 0, "Closed");
      setCellInput(3, 1, "20");
      expect(createTableFromReference("A1:B4", true).ok).toBe(true);
    });

    let tableId = "";
    await waitFor(() => {
      const table = Object.values(getSpreadsheetStoreDebugSnapshot().tables)[0];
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
      const state = getSpreadsheetStoreDebugSnapshot();
      expect(getCellData(state.activeSheetId, 1, 0)?.input).toBe("Open");
      expect(getCellData(state.activeSheetId, 2, 0)?.input).toBe("Closed");
      expect(getCellData(state.activeSheetId, 3, 0)?.input).toBe("Pending");
      expect(state.tables[tableId]?.filter?.sort).toEqual({
        kind: "value",
        col: 1,
        order: "asc",
      });
      expect(getActiveSheet().filters).toBeUndefined();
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
      setCellInput(0, 0, "Product");
      setCellInput(0, 1, "Qty");
      setCellInput(0, 2, "Region");
      setCellInput(1, 0, "Tea");
      setCellInput(1, 1, "3");
      setCellInput(1, 2, "West");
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
    fireEvent.pointerMove(document, {
      clientX: nearTargetX,
      clientY: nearTargetY,
      button: 0,
      buttons: 1,
      isPrimary: true,
      pointerId: 3,
      pointerType: "mouse",
    });

    expect(hasTableResizePreviewCanvas(container)).toBe(true);
    expect(Object.values(getSpreadsheetStoreDebugSnapshot().tables)[0]?.range).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 1, col: 1 },
    });

    fireEvent.pointerUp(document, {
      clientX: nearTargetX,
      clientY: nearTargetY,
      button: 0,
      buttons: 0,
      isPrimary: true,
      pointerId: 3,
      pointerType: "mouse",
    });
    expect(Object.values(getSpreadsheetStoreDebugSnapshot().tables)[0]?.range).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 1, col: 1 },
    });

    pointerDownGridCanvas(container, {
      clientX: startX,
      clientY: startY,
      pointerId: 4,
    });
    fireEvent.pointerMove(document, {
      clientX: targetX,
      clientY: targetY,
      button: 0,
      buttons: 1,
      isPrimary: true,
      pointerId: 4,
      pointerType: "mouse",
    });
    fireEvent.pointerUp(document, {
      clientX: targetX,
      clientY: targetY,
      button: 0,
      buttons: 0,
      isPrimary: true,
      pointerId: 4,
      pointerType: "mouse",
    });

    const table = Object.values(getSpreadsheetStoreDebugSnapshot().tables)[0];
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
      setCellInput(0, 0, "Product");
      setCellInput(0, 1, "Qty");
      setCellInput(0, 2, "Region");
      setCellInput(1, 0, "Tea");
      setCellInput(1, 1, "3");
      setCellInput(1, 2, "West");
      setCellInput(2, 0, "Coffee");
      setCellInput(2, 1, "7");
      setCellInput(2, 2, "East");
      expect(createTableFromReference("A1:C3", true).ok).toBe(true);
    });

    const clientX = ROW_HEADER_WIDTH + DEFAULT_COL_WIDTH + 12;
    const clientY = COL_HEADER_HEIGHT + 2;
    clickGridCanvasPoint(container, clientX, clientY);

    expect(getSpreadsheetStoreDebugSnapshot().selection).toEqual({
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

    expect(getSpreadsheetStoreDebugSnapshot().selection).toEqual({
      activeCell: { row: 0, col: 1 },
      ranges: [{
        start: { row: 0, col: 1 },
        end: { row: 2, col: 1 },
      }],
    });
    expect(getSpreadsheetStoreDebugSnapshot().editingCell).toBeNull();
  });

  it("keeps table edge selections on table fills instead of the normal range fill", async () => {
    const { container } = render(<Spreadsheet />);
    const canvas = getGridCanvas(container);

    act(() => {
      setCellInput(0, 0, "Product");
      setCellInput(0, 1, "Qty");
      setCellInput(0, 2, "Region");
      setCellInput(1, 0, "Tea");
      setCellInput(1, 1, "3");
      setCellInput(1, 2, "West");
      setCellInput(2, 0, "Coffee");
      setCellInput(2, 1, "7");
      setCellInput(2, 2, "East");
      expect(createTableFromReference("A1:C3", true).ok).toBe(true);
      setSelection({ row: 4, col: 4 }, { row: 5, col: 4 });
    });

    await waitFor(() => {
      expect(getSelectionCanvasFillRects(container).some((operation) =>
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
      const selectedTableCellFill = fillRects.find((operation) =>
        operation.x === DEFAULT_COL_WIDTH
        && operation.y === DEFAULT_ROW_HEIGHT
        && operation.width === DEFAULT_COL_WIDTH
        && operation.height === DEFAULT_ROW_HEIGHT
      );
      expect(selectedTableCellFill).toBeTruthy();
      expect(selectedTableCellFill?.fillStyle).not.toBe(NORMAL_RANGE_SELECTION_FILL);
      expect(getSelectionCanvasFillRects(container).some((operation) =>
        operation.fillStyle === NORMAL_RANGE_SELECTION_FILL
      )).toBe(false);
    });
  });

  it("selects table rows from the left edge", () => {
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "Product");
      setCellInput(0, 1, "Qty");
      setCellInput(0, 2, "Region");
      setCellInput(1, 0, "Tea");
      setCellInput(1, 1, "3");
      setCellInput(1, 2, "West");
      setCellInput(2, 0, "Coffee");
      setCellInput(2, 1, "7");
      setCellInput(2, 2, "East");
      expect(createTableFromReference("A1:C3", true).ok).toBe(true);
    });

    clickGridCanvasPoint(
      container,
      ROW_HEADER_WIDTH + 2,
      COL_HEADER_HEIGHT + (DEFAULT_ROW_HEIGHT * 2) + 8,
    );

    expect(getSpreadsheetStoreDebugSnapshot().selection).toEqual({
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
      setCellInput(0, 0, "Product");
      setCellInput(0, 1, "Qty");
      setCellInput(0, 2, "Region");
      setCellInput(1, 0, "Tea");
      setCellInput(1, 1, "3");
      setCellInput(1, 2, "West");
      setCellInput(2, 0, "Coffee");
      setCellInput(2, 1, "7");
      setCellInput(2, 2, "East");
      expect(createTableFromReference("A1:C3", true).ok).toBe(true);
    });

    const clientX = ROW_HEADER_WIDTH + 2;
    const clientY = COL_HEADER_HEIGHT + 2;
    clickGridCanvasPoint(container, clientX, clientY);

    expect(getSpreadsheetStoreDebugSnapshot().selection).toEqual({
      activeCell: { row: 1, col: 0 },
      ranges: [{
        start: { row: 1, col: 0 },
        end: { row: 2, col: 2 },
      }],
    });

    clickGridCanvasPoint(container, clientX, clientY);

    expect(getSpreadsheetStoreDebugSnapshot().selection).toEqual({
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
      setCellInput(0, 0, "Region");
      setCellInput(0, 1, "Value");
      setCellInput(1, 0, "North");
      setCellInput(1, 1, "10");
      setCellInput(6, 3, "Tail");
      setActiveCell({ row: 1, col: 1 });
    });

    fireEvent.keyDown(document, { key: "F5" });
    let dialog = within(document.body).getByRole("dialog", { name: "Go To" });
    fireEvent.click(within(dialog).getByRole("button", { name: "Special..." }));
    let specialDialog = within(document.body).getByRole("dialog", { name: "Go To Special" });
    fireEvent.click(within(specialDialog).getByLabelText("Current region"));
    fireEvent.click(within(specialDialog).getByRole("button", { name: "OK" }));

    await waitFor(() => {
      expect(getSpreadsheetStoreDebugSnapshot().selection).toMatchObject({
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
      expect(getSpreadsheetStoreDebugSnapshot().selection).toMatchObject({
        activeCell: { row: 6, col: 3 },
        ranges: [{ start: { row: 6, col: 3 }, end: { row: 6, col: 3 } }],
      });
    });
    expect(getSpreadsheetStoreDebugSnapshot().recentGoToTargets).toEqual(["D7", "A1:B2"]);
    expect((within(container).getByTestId("active-cell-label") as HTMLInputElement).value).toBe("D7");
  });

  it("uses the active cell as the current region when no data region exists", async () => {
    resetSpreadsheetStore({ persistence: null, rows: 120, cols: 20 });
    const { container } = render(<Spreadsheet />);

    act(() => {
      setActiveCell({ row: 99, col: 15 });
    });

    fireEvent.keyDown(document, { key: "F5" });
    const dialog = within(document.body).getByRole("dialog", { name: "Go To" });
    fireEvent.click(within(dialog).getByRole("button", { name: "Special..." }));
    const specialDialog = within(document.body).getByRole("dialog", { name: "Go To Special" });
    fireEvent.click(within(specialDialog).getByLabelText("Current region"));
    fireEvent.click(within(specialDialog).getByRole("button", { name: "OK" }));

    await waitFor(() => {
      expect(getSpreadsheetStoreDebugSnapshot().selection).toMatchObject({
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
      setCellInput(0, 0, "10");
      setCellInput(0, 1, "=A1+5");
      setActiveCell({ row: 0, col: 0 });
    });

    fireEvent.keyDown(document, { key: "F5" });
    const dialog = within(document.body).getByRole("dialog", { name: "Go To" });
    fireEvent.click(within(dialog).getByRole("button", { name: "Special..." }));
    const specialDialog = within(document.body).getByRole("dialog", { name: "Go To Special" });
    fireEvent.click(within(specialDialog).getByLabelText("Formulas"));
    fireEvent.click(within(specialDialog).getByRole("button", { name: "OK" }));

    await waitFor(() => {
      expect(getSpreadsheetStoreDebugSnapshot().selection).toMatchObject({
        activeCell: { row: 0, col: 1 },
        ranges: [{ start: { row: 0, col: 1 }, end: { row: 0, col: 1 } }],
      });
    });
    expect((within(container).getByTestId("active-cell-label") as HTMLInputElement).value).toBe("B1");
    expect(within(document.body).queryByRole("dialog", { name: "Go To" })).toBeNull();
  });

  it("selects coalesced data-validation ranges and localizes the special target", async () => {
    const { engine, session } = getSpreadsheetRuntime();
    const sheetId = session.getState().activeSheetId;
    render(<Spreadsheet />);

    act(() => {
      engine.addListDataValidationRule(sheetId, {
        ranges: [
          { start: { row: 1, col: 1 }, end: { row: 2, col: 1 } },
          { start: { row: 1, col: 2 }, end: { row: 2, col: 2 } },
        ],
        values: ["North", "South"],
      });
      engine.addBooleanDataValidationRule(sheetId, {
        ranges: [{ start: { row: 1, col: 4 }, end: { row: 2, col: 4 } }],
      });
      setActiveCell({ row: 0, col: 0 });
    });

    fireEvent.keyDown(document, { key: "F5" });
    let dialog = within(document.body).getByRole("dialog", { name: "Go To" });
    fireEvent.click(within(dialog).getByRole("button", { name: "Special..." }));
    let specialDialog = within(document.body).getByRole("dialog", { name: "Go To Special" });
    const dataValidationOption = within(specialDialog).getByLabelText("Data validation") as HTMLInputElement;
    expect(dataValidationOption.disabled).toBe(false);
    fireEvent.click(dataValidationOption);
    fireEvent.click(within(specialDialog).getByRole("button", { name: "OK" }));

    await waitFor(() => {
      expect(getSpreadsheetStoreDebugSnapshot().selection).toEqual({
        activeCell: { row: 1, col: 1 },
        ranges: [
          { start: { row: 1, col: 1 }, end: { row: 2, col: 2 } },
          { start: { row: 1, col: 4 }, end: { row: 2, col: 4 } },
        ],
      });
    });

    act(() => setDisplayLanguage("fr"));
    fireEvent.keyDown(document, { key: "F5" });
    dialog = within(document.body).getByRole("dialog", { name: "Atteindre" });
    fireEvent.click(within(dialog).getByRole("button", { name: "Spécial..." }));
    specialDialog = within(document.body).getByRole("dialog", { name: "Atteindre spécial" });
    expect((within(specialDialog).getByLabelText("Validation des données") as HTMLInputElement).disabled)
      .toBe(false);
    act(() => setDisplayLanguage("en"));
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
      expect(getSpreadsheetStoreDebugSnapshot().editingCell).toEqual({ row: 0, col: 0 });
    });

    await user.keyboard("world");
    expect(editor.value).toBe("hello\nworld");

    await user.keyboard("{Enter}");

    const store = getSpreadsheetStoreDebugSnapshot();
    expect(store.editingCell).toBeNull();
    expect(getCellData(store.activeSheetId, 0, 0)?.input).toBe("hello\nworld");
    await waitFor(() => {
      const textOps = getCurrentCanvasTextOperations(getGridCanvas(container));
      expect(textOps.some((operation) => operation.text === "hello")).toBe(true);
      expect(textOps.some((operation) => operation.text === "world")).toBe(true);
    });
  });

  it("returns focus to the grid after committing or cancelling in-cell edits", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const grid = getGrid(container);

    grid.focus();
    await user.keyboard("value{Enter}");

    await waitFor(() => {
      expect(within(grid).queryByLabelText("Cell editor")).toBeNull();
      expect(document.activeElement).toBe(grid);
      expect(getSpreadsheetStoreDebugSnapshot().selection.activeCell).toEqual({ row: 1, col: 0 });
    });

    await user.keyboard("{ArrowRight}");
    await waitFor(() => {
      expect(getSpreadsheetStoreDebugSnapshot().selection.activeCell).toEqual({ row: 1, col: 1 });
    });

    await user.keyboard("draft{Escape}");
    await waitFor(() => {
      expect(within(grid).queryByLabelText("Cell editor")).toBeNull();
      expect(document.activeElement).toBe(grid);
      expect(getSpreadsheetStoreDebugSnapshot().selection.activeCell).toEqual({ row: 1, col: 1 });
    });

    await user.keyboard("{ArrowDown}");
    await waitFor(() => {
      expect(getSpreadsheetStoreDebugSnapshot().selection.activeCell).toEqual({ row: 2, col: 1 });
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
      expect(getSpreadsheetStoreDebugSnapshot().editingCell).toEqual({ row: 0, col: 0 });
      expect(formulaBar.style.height).toBe("28px");
    });

    await user.keyboard("world");
    expect(formulaBarInput.value).toBe("hello\nworld");
    expect(formulaBar.style.height).toBe("28px");

    await user.keyboard("{Enter}");

    const store = getSpreadsheetStoreDebugSnapshot();
    expect(store.editingCell).toBeNull();
    expect(store.selection.activeCell).toEqual({ row: 0, col: 0 });
    expect(getCellData(store.activeSheetId, 0, 0)?.input).toBe("hello\nworld");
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
      expect(defineNamedRange("Budget")).toBe(true);
      setActiveCell({ row: 0, col: 1 });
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
      expect(getSpreadsheetStoreDebugSnapshot().editValue).toBe("=Budget");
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
      setCellInput(0, 0, "Product");
      setCellInput(0, 1, "Qty");
      setCellInput(0, 2, "Amount");
      setCellInput(1, 0, "Tea");
      setCellInput(1, 1, "3");
      expect(createTableFromReference("A1:C2", true).ok).toBe(true);
      setActiveCell({ row: 1, col: 2 });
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
      expect(getSpreadsheetStoreDebugSnapshot().editValue).toBe("=[@Qty]");
    });
    expect((within(grid).getByLabelText("Cell editor") as HTMLTextAreaElement).value).toBe("=[@Qty]");
  });

  it("autocompletes explicit table current-row refs in two steps", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const grid = getGrid(container);
    let tableName = "Table1";

    act(() => {
      setCellInput(0, 0, "Product");
      setCellInput(0, 1, "Qty");
      setCellInput(0, 2, "Amount");
      setCellInput(1, 0, "Tea");
      setCellInput(1, 1, "3");
      expect(createTableFromReference("A1:C2", true).ok).toBe(true);
      tableName = Object.values(getSpreadsheetStoreDebugSnapshot().tables)[0]?.name ?? tableName;
      setActiveCell({ row: 4, col: 0 });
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
      expect(getSpreadsheetStoreDebugSnapshot().editValue).toBe(`=${tableName}[@`);
    });
    const qtyOption = within(getFormulaAutocompleteMenu())
      .getByText("Qty")
      .closest('[role="option"]');
    expect(qtyOption?.textContent).toContain("Column");
    expect(qtyOption?.textContent).not.toContain(tableName);

    await user.click(qtyOption as HTMLElement);

    await waitFor(() => {
      expect(getSpreadsheetStoreDebugSnapshot().editValue).toBe(`=${tableName}[@Qty]`);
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
      setSettings({ decimalSeparator: "," });
      setCellInput(0, 0, "=SUM(A1;B1)");
      setActiveCell({ row: 0, col: 0 });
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
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
      expect(defineNamedRange("HT")).toBe(true);
      setCellInput(0, 1, '=IF(HT>100, "gt 100", "lt 100")');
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
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
      expect(defineNamedRange("HT")).toBe(true);
      setCellInput(0, 1, '=IF(HT>100, "gt 100", "lt 100")');
      setActiveCell({ row: 0, col: 1 });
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
    expect(getSpreadsheetStoreDebugSnapshot().editValue).toBe("=su");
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
      expect(getActiveSheet().rowHeights[0]).toBe(44);
    });
  });

  it("shrinks a previously auto-expanded multiline row back to its base height", async () => {
    const { container } = render(<Spreadsheet />);
    const grid = getGrid(container);

    act(() => {
      setActiveCell({ row: 0, col: 0 });
      startEditingFromUi("hello\nworld");
      setEditorSelection(11, 11);
    });

    let editor = await within(grid).findByLabelText("Cell editor") as HTMLTextAreaElement;
    expect(editor.value).toBe("hello\nworld");
    act(() => {
      commitEdit();
    });

    await waitFor(() => {
      expect(getActiveSheet().rowHeights[0]).toBe(44);
    });

    act(() => {
      setActiveCell({ row: 0, col: 0 });
      startEditingFromUi("x");
    });
    editor = await within(grid).findByLabelText("Cell editor") as HTMLTextAreaElement;
    expect(editor.value).toBe("x");
    act(() => {
      commitEdit();
    });

    await waitFor(() => {
      expect(getActiveSheet().rowHeights[0]).toBe(DEFAULT_ROW_HEIGHT);
    });
  });

  it("shrinks a previously auto-expanded multiline row back to a manual base height", async () => {
    const { container } = render(<Spreadsheet />);
    const grid = getGrid(container);

    act(() => {
      setRowHeight(0, 40);
      setActiveCell({ row: 0, col: 0 });
      startEditingFromUi("hello\nworld");
      setEditorSelection(11, 11);
    });

    let editor = await within(grid).findByLabelText("Cell editor") as HTMLTextAreaElement;
    expect(editor.value).toBe("hello\nworld");
    act(() => {
      commitEdit();
    });

    await waitFor(() => {
      expect(getActiveSheet().rowHeights[0]).toBe(60);
    });

    act(() => {
      setActiveCell({ row: 0, col: 0 });
      startEditingFromUi("x");
    });
    editor = await within(grid).findByLabelText("Cell editor") as HTMLTextAreaElement;
    expect(editor.value).toBe("x");
    act(() => {
      commitEdit();
    });

    await waitFor(() => {
      expect(getActiveSheet().rowHeights[0]).toBe(40);
    });
  });

  it("keeps cross-sheet formula editing on the formula bar when the in-cell editor is hidden", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const formulaBarInput = getFormulaBarInput(container);
    let sheet1Id = "";
    let sheet2Id = "";

    act(() => {
      const store = getSpreadsheetStoreDebugSnapshot();
      sheet1Id = store.activeSheetId;
      setCellInput(0, 0, "50");
      addSheet();
      sheet2Id = getSpreadsheetStoreDebugSnapshot().activeSheetId;
      setActiveCell({ row: 0, col: 0 });
    });

    await user.click(formulaBarInput);
    await user.keyboard("=");

    act(() => {
      setActiveSheet(sheet1Id);
    });

    await waitFor(() => {
      expect(document.activeElement).toBe(formulaBarInput);
      expect(getSpreadsheetStoreDebugSnapshot().editingSheetId).toBe(sheet2Id);
      expect(within(getGrid(container)).queryByLabelText("Cell editor")).toBeNull();
    });

    clickCell(container, 0, 0);

    await waitFor(() => {
      expect(document.activeElement).toBe(formulaBarInput);
      expect(formulaBarInput.value).toBe("=Sheet1!A1");
    });

    await user.keyboard("+1{Enter}");

    expect(getSpreadsheetStoreDebugSnapshot().editingCell).toBeNull();
    expect(getCellData(sheet2Id, 0, 0)?.input).toBe("=Sheet1!A1+1");
    expect(unwrapCellValue(getCellData(sheet2Id, 0, 0)?.value ?? null)).toBe(51);
  });

  it("activates the merge anchor when clicking a covered merged cell", async () => {
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "Merged");
      setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
      dispatchToolbarMergeCommand({ kind: "mergeSelection", mode: "all" });
    });

    clickCell(container, 0, 1);

    expect(getSpreadsheetStoreDebugSnapshot().selection.activeCell).toEqual({ row: 0, col: 0 });
    expect(getSpreadsheetStoreDebugSnapshot().selection.ranges[0].end).toEqual({ row: 1, col: 1 });
  });

  it("toggles the merge toolbar button between merge and split modes", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
    });

    const mergeButton = within(container).getByRole("button", { name: "Merge selected cells" });
    expect((mergeButton as HTMLButtonElement).disabled).toBe(false);
    expect((mergeButton as HTMLButtonElement).className).not.toContain("bg-blue-100");

    await user.click(mergeButton);

    await waitFor(() => {
      expect(getActiveSheet().merges["0,0"]).toBeDefined();
    });

    const splitButton = within(container).getByRole("button", { name: "Split merged cells in selection" });
    expect((splitButton as HTMLButtonElement).className).toContain("bg-blue-100");
    expect((splitButton as HTMLButtonElement).className).toContain("text-blue-900");

    await user.click(splitButton);

    await waitFor(() => {
      expect(getActiveSheet().merges).toEqual({});
    });

    expect((within(container).getByRole("button", { name: "Merge selected cells" }) as HTMLButtonElement).disabled).toBe(false);
  });

  it("merges the selection horizontally from the merge options menu", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
    });

    await user.click(within(container).getByRole("button", { name: "Merge options" }));
    const mergeHorizontally = within(container).getByRole("menuitem", { name: "Merge horizontally" });
    expect(mergeHorizontally.getAttribute("data-command-id")).toBe("merge-horizontal");
    await user.click(mergeHorizontally);

    await waitFor(() => {
      expect(getActiveSheet().merges).toEqual({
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
    expect(getSpreadsheetStoreDebugSnapshot().selection.ranges[0]).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 1, col: 1 },
    });
  });

  it("merges the selection vertically from the merge options menu", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
    });

    await user.click(within(container).getByRole("button", { name: "Merge options" }));
    await user.click(within(container).getByRole("menuitem", { name: "Merge vertically" }));

    await waitFor(() => {
      expect(getActiveSheet().merges).toEqual({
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
    expect(getSpreadsheetStoreDebugSnapshot().selection.ranges[0]).toEqual({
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

    expect(getSpreadsheetStoreDebugSnapshot().selection.activeCell).toEqual({ row: 0, col: 0 });
    expect(getSpreadsheetStoreDebugSnapshot().selection.ranges[0].end).toEqual({ row: 19, col: 9 });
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

    expect(getSpreadsheetStoreDebugSnapshot().selection).toEqual({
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

  it("autofills from the fill handle without starting a neighboring selection", async () => {
    const { container } = render(<Spreadsheet />);
    const startX = ROW_HEADER_WIDTH + DEFAULT_COL_WIDTH - 1;
    const startY = COL_HEADER_HEIGHT + DEFAULT_ROW_HEIGHT - 1;
    const targetX = startX;
    const targetY = COL_HEADER_HEIGHT + DEFAULT_ROW_HEIGHT + 6;

    act(() => {
      setCellInput(0, 1, "7");
      setCellInput(0, 0, "=B1");
      const { engine, session } = getSpreadsheetRuntime();
      engine.addCustomFormulaDataValidationRule(session.getState().activeSheetId, {
        ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
        formula: "=A1=B1",
        allowBlank: false,
      });
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });
    expect(within(container).queryByTestId("fill-handle")).toBeNull();
    expect(getSelectionCanvasFillRects(container).some((operation) => operation.fillStyle === "#1a73e8")).toBe(true);

    pointerDownGridCanvas(container, {
      clientX: startX,
      clientY: startY,
      pointerId: 2,
    });
    fireEvent.pointerMove(document, {
      clientX: targetX,
      clientY: targetY,
      button: 0,
      buttons: 1,
      isPrimary: true,
      pointerId: 2,
      pointerType: "mouse",
    });
    await waitFor(() => {
      expect(getSelectionCanvasFillRects(container).some((operation) =>
        operation.fillStyle === "rgba(26, 115, 232, 0.06)"
      )).toBe(true);
    });
    fireEvent.pointerUp(document, {
      clientX: targetX,
      clientY: targetY,
      button: 0,
      buttons: 0,
      isPrimary: true,
      pointerId: 2,
      pointerType: "mouse",
    });

    const state = getSpreadsheetStoreDebugSnapshot();
    expect(state.selection.activeCell).toEqual({ row: 0, col: 0 });
    expect(state.selection.ranges[0].end).toEqual({ row: 1, col: 0 });
    expect(getCellData(state.activeSheetId, 1, 0)?.input).toBe("=B2");
    expect(getSpreadsheetRuntime().engine.getDataValidationRule(
      state.activeSheetId,
      { row: 1, col: 0 },
    )?.condition).toEqual({
      kind: "customFormula",
      formula: "=A2=B2",
      formulaAnchor: { row: 1, col: 0 },
    });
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

    expect(getActiveSheet().columnWidths[0]).toBeUndefined();
    expect((within(container).getByTestId("resize-ghost-line") as HTMLDivElement).style.left).toBe(`${nextX}px`);
    expect(within(container).getByTestId("resize-size-badge").textContent).toBe("140px");

    fireEvent.mouseUp(document, {
      clientX: nextX,
      clientY: COL_HEADER_HEIGHT / 2,
      button: 0,
    });

    expect(getActiveSheet().columnWidths[0]).toBe(140);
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

    expect(getActiveSheet().rowHeights[0]).toBeUndefined();
    expect((within(container).getByTestId("resize-ghost-line") as HTMLDivElement).style.top).toBe(`${nextY}px`);
    expect(within(container).getByTestId("resize-size-badge").textContent).toBe("42px");

    fireEvent.mouseUp(document, {
      clientX: ROW_HEADER_WIDTH / 2,
      clientY: nextY,
      button: 0,
    });

    expect(getActiveSheet().rowHeights[0]).toBe(42);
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

    expect(getActiveSheet().rowHeights[0]).toBe(MIN_ROW_HEIGHT);
  });

  it("resizes all selected columns when dragging a selected column handle", () => {
    const { container } = render(<Spreadsheet />);

    act(() => {
      setSelection({ row: 0, col: 1 }, { row: 19, col: 1 });
      addSelectionRange({ row: 0, col: 3 }, { row: 19, col: 3 });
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

    const sheet = getActiveSheet();
    expect(sheet.columnWidths[1]).toBe(120);
    expect(sheet.columnWidths[3]).toBe(120);
    expect(sheet.columnWidths[2]).toBeUndefined();
  });

  it("resizes all selected rows when dragging a selected row handle", () => {
    const { container } = render(<Spreadsheet />);

    act(() => {
      setSelection({ row: 1, col: 0 }, { row: 3, col: 9 });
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

    const sheet = getActiveSheet();
    expect(sheet.rowHeights[1]).toBe(42);
    expect(sheet.rowHeights[2]).toBe(42);
    expect(sheet.rowHeights[3]).toBe(42);
    expect(sheet.rowHeights[0]).toBeUndefined();
  });

  it("double-click auto-fits a column to the natural content width", () => {
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "A somewhat longer value");
      setColumnWidth(0, 260);
    });

    doubleClickColumnResizeHandle(container, 0);

    expect(getActiveSheet().columnWidths[0]).toBe(196);
  });

  it("double-click auto-fits a column narrower than the default width", () => {
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "B");
    });

    doubleClickColumnResizeHandle(container, 0);

    expect(getActiveSheet().columnWidths[0]).toBe(30);
  });

  it("double-click auto-fits all selected columns", () => {
    const { container } = render(<Spreadsheet />);

    act(() => {
      setSelection({ row: 0, col: 1 }, { row: 19, col: 2 });
      setCellInput(0, 1, "ABCDEFGHIJKLM");
      setCellInput(0, 2, "ABCDEFGHIJKLMNOPQRST");
      setColumnWidth(1, 260);
      setColumnWidth(2, 260);
    });

    doubleClickColumnResizeHandle(container, 1);

    const sheet = getActiveSheet();
    expect(sheet.columnWidths[1]).toBe(116);
    expect(sheet.columnWidths[2]).toBe(172);
  });

  it("double-click auto-fits a row to the natural content height", () => {
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "Row content");
      setRowHeight(0, 60);
    });

    doubleClickRowResizeHandle(container, 0);

    expect(getActiveSheet().rowHeights[0]).toBe(32);
  });

  it("double-click auto-fits all selected rows", () => {
    const { container } = render(<Spreadsheet />);

    act(() => {
      setSelection({ row: 1, col: 0 }, { row: 2, col: 9 });
      setCellInput(1, 0, "Row content");
      setCellInput(2, 0, "line1\nline2");
      setRowHeight(1, 60);
      setRowHeight(2, 60);
    });

    doubleClickRowResizeHandle(container, 1);

    const sheet = getActiveSheet();
    expect(sheet.rowHeights[1]).toBe(32);
    expect(sheet.rowHeights[2]).toBe(72);
  });

  it("selects an entire column from the header and shift-extends across columns", () => {
    const { container } = render(<Spreadsheet />);

    mouseDownColumnHeader(container, 1);

    expect(getSpreadsheetStoreDebugSnapshot().selection.activeCell).toEqual({ row: 0, col: 1 });
    expect(getSpreadsheetStoreDebugSnapshot().selection.ranges[0]).toEqual({
      start: { row: 0, col: 1 },
      end: { row: 19, col: 1 },
    });

    mouseDownColumnHeader(container, 3, {
      shiftKey: true,
    });

    expect(getSpreadsheetStoreDebugSnapshot().selection.activeCell).toEqual({ row: 0, col: 1 });
    expect(getSpreadsheetStoreDebugSnapshot().selection.ranges[0]).toEqual({
      start: { row: 0, col: 1 },
      end: { row: 19, col: 3 },
    });
  });

  it("selects an entire row from the header and shift-extends across rows", () => {
    const { container } = render(<Spreadsheet />);

    mouseDownRowHeader(container, 2);

    expect(getSpreadsheetStoreDebugSnapshot().selection.activeCell).toEqual({ row: 2, col: 0 });
    expect(getSpreadsheetStoreDebugSnapshot().selection.ranges[0]).toEqual({
      start: { row: 2, col: 0 },
      end: { row: 2, col: 9 },
    });

    mouseDownRowHeader(container, 4, {
      shiftKey: true,
    });

    expect(getSpreadsheetStoreDebugSnapshot().selection.activeCell).toEqual({ row: 2, col: 0 });
    expect(getSpreadsheetStoreDebugSnapshot().selection.ranges[0]).toEqual({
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

    expect(getSpreadsheetStoreDebugSnapshot().selection.activeCell).toEqual({ row: 0, col: 1 });
    expect(getSpreadsheetStoreDebugSnapshot().selection.ranges[0]).toEqual({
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

    expect(getSpreadsheetStoreDebugSnapshot().selection.activeCell).toEqual({ row: 2, col: 0 });
    expect(getSpreadsheetStoreDebugSnapshot().selection.ranges[0]).toEqual({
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

    expect(getSpreadsheetStoreDebugSnapshot().selection).toEqual({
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

    expect(getSpreadsheetStoreDebugSnapshot().selection).toEqual({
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
      setSelection({ row: 2, col: 2 }, { row: 4, col: 4 });
    });

    fireEvent.mouseDown(getGrid(container), {
      clientX: ROW_HEADER_WIDTH / 2,
      clientY: COL_HEADER_HEIGHT / 2,
      button: 0,
    });

    expect(getSpreadsheetStoreDebugSnapshot().selection).toEqual({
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

    const sheet = getActiveSheet();
    expect(getCellBorderStyle(sheet.borderEdges, 0, 0, "top")).toMatchObject({ color: "#111827", width: 1 });
    expect(getCellBorderStyle(sheet.borderEdges, 0, 0, "right")).toMatchObject({ color: "#111827", width: 1 });
    expect(getCellBorderStyle(sheet.borderEdges, 0, 0, "bottom")).toMatchObject({ color: "#111827", width: 1 });
    expect(getCellBorderStyle(sheet.borderEdges, 0, 0, "left")).toMatchObject({ color: "#111827", width: 1 });
  });

  it("applies inner horizontal borders from the toolbar", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
    });

    await user.click(within(container).getByRole("button", { name: "Borders" }));
    await user.click(within(container).getByRole("menuitem", { name: "Inner Horizontal Borders" }));

    const sheet = getActiveSheet();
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

    const sheet = getActiveSheet();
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

    const sheet = getActiveSheet();
    expect(getCellBorderStyle(sheet.borderEdges, 1, 1, "top")).toMatchObject({ color: "#ff0000", width: 1, lineStyle: "dashed" });

    const redSegments = getBorderCanvasFillRects(container).filter((operation) =>
      operation.fillStyle === "#ff0000" && operation.y === 48 && operation.height === 1
    );
    expect(redSegments.length).toBeGreaterThan(1);
    expect(redSegments[0]).toMatchObject({ x: 149.5, y: 48, width: 4, height: 1 });
  });

  it("keeps existing inner border styles when outside borders are restyled from the toolbar", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
      applyBorderPreset("all");
    });

    await user.click(within(container).getByRole("button", { name: "Borders" }));
    fireEvent.change(within(container).getByLabelText("Border Color"), {
      target: { value: "#ff0000" },
    });
    await chooseBorderStroke(container, user, "Thick");
    await user.click(within(container).getByRole("menuitem", { name: "Outside Borders" }));

    const sheet = getActiveSheet();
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
      expect.objectContaining({ x: 148.5, y: 46.5, width: 103, height: 3 }),
      expect.objectContaining({ x: 248.5, y: 46.5, width: 3, height: 27 }),
      expect.objectContaining({ x: 148.5, y: 70.5, width: 103, height: 3 }),
      expect.objectContaining({ x: 148.5, y: 46.5, width: 3, height: 27 }),
    ]));
  });

  it("hides internal border overlay seams inside merged cells", () => {
    const { container } = render(<Spreadsheet />);

    act(() => {
      setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
      applyBorderPreset("all");
      dispatchToolbarMergeCommand({ kind: "mergeSelection", mode: "all" });
    });

    const sheet = getActiveSheet();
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
      setActiveCell({ row: 1, col: 2 });
      applyBorderPreset("right");
    });

    expect(findBorderCanvasFillRect(container, {
      fillStyle: "#111827",
      height: 25,
      width: 1,
      x: 350,
      y: 48,
    })).toBeTruthy();

    act(() => {
      setSelection({ row: 0, col: 2 }, { row: 19, col: 2 });
      hideColumns();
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
      setActiveCell({ row: 1, col: 3 });
      applyBorderPreset("left");
      setSelection({ row: 0, col: 2 }, { row: 19, col: 2 });
      hideColumns();
    });

    await waitFor(() => {
      expect(findBorderCanvasFillRect(container, {
        fillStyle: "#111827",
        height: 25,
        width: 1,
        x: 250,
        y: 48,
      })).toBeTruthy();
    });
  });

  it("drops a collapsed row seam when the hidden row owns the border", async () => {
    const { container } = render(<Spreadsheet />);

    act(() => {
      setActiveCell({ row: 2, col: 1 });
      applyBorderPreset("bottom");
    });

    expect(findBorderCanvasFillRect(container, {
      fillStyle: "#111827",
      height: 1,
      width: 101,
      x: 150,
      y: 96,
    })).toBeTruthy();

    act(() => {
      setSelection({ row: 2, col: 0 }, { row: 2, col: 9 });
      hideRows();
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
      setActiveCell({ row: 3, col: 1 });
      applyBorderPreset("top");
      setSelection({ row: 2, col: 0 }, { row: 2, col: 9 });
      hideRows();
    });

    await waitFor(() => {
      expect(findBorderCanvasFillRect(container, {
        fillStyle: "#111827",
        height: 1,
        width: 101,
        x: 150,
        y: 72,
      })).toBeTruthy();
    });
  });

  it("renders the active selection outline as a centered overlay", () => {
    const { container } = render(<Spreadsheet />);

    clickCell(container, 0, 0);

    expect(container.querySelector('[data-row="0"][data-col="0"]')).toBeNull();
    expect(within(container).queryByTestId("selection-hit-region")).toBeNull();
    expect(getSelectionCanvasFillRects(container)).toEqual(expect.arrayContaining([
      expect.objectContaining({ fillStyle: "#2563eb", x: 50, y: 47, width: 101, height: 2 }),
      expect.objectContaining({ fillStyle: "#2563eb", x: 49, y: 24, width: 2, height: 25 }),
    ]));
  });

  it("keeps spill children active while showing the spill footprint outline", async () => {
    const { container } = render(<Spreadsheet />);
    const grid = getGrid(container);

    act(() => {
      setCellInput(5, 3, "1");
      setCellInput(6, 3, "2");
      setCellInput(7, 3, "3");
      setCellInput(8, 3, "4");
      setCellInput(9, 3, "5");
      setCellInput(10, 3, "6");
      setCellInput(11, 3, "7");
      setCellInput(13, 3, "=FILTER(D6:D12,D6:D12>0)");
    });

    clickCell(container, 15, 3);

    await waitFor(() => {
      expect((within(container).getByTestId("active-cell-label") as HTMLInputElement).value).toBe("D16");
    });
    expect(getFormulaBarInput(container).value).toBe("3");
    expect(getSpreadsheetStoreDebugSnapshot().selection.activeCell).toEqual({ row: 15, col: 3 });
    expect(
      getSpreadsheetStoreDebugSnapshot().sheets[
        getSpreadsheetStoreDebugSnapshot().activeSheetId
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

    await waitFor(() => {
      expect((within(container).getByTestId("active-cell-label") as HTMLInputElement).value).toBe("D17");
    });
    expect(getSpreadsheetStoreDebugSnapshot().selection.activeCell).toEqual({ row: 16, col: 3 });
    expect(within(container).queryByTestId("selection-hit-region")).toBeNull();
    expect(findSelectionCanvasFillRect(container, {
      fillStyle: "#10b981",
      height: 1,
      width: 101,
      x: 350,
      y: 336,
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
      setActiveCell({ row: 0, col: 2 });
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
      x: 50,
      y: 23,
    })).toBeTruthy();
    expect(findFormulaReferenceCanvasFillRect(container, {
      height: 6,
      width: 2,
      x: 49,
      y: 24,
    })).toBeTruthy();
  });

  it("renders formula reference highlights for named refs inserted while editing", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const grid = getGrid(container);

    act(() => {
      expect(defineNamedRange("Revenue")).toBe(true);
      setActiveCell({ row: 0, col: 2 });
    });

    grid.focus();
    await user.keyboard("=");
    clickCell(container, 0, 0);

    await waitFor(() => {
      expectFormulaReferenceCanvas(container);
      expect(getSpreadsheetStoreDebugSnapshot().editValue).toBe("=Revenue");
    });

    expect(findFormulaReferenceCanvasFillRect(container, {
      height: 2,
      width: 6,
      x: 50,
      y: 23,
    })).toBeTruthy();
    expect(findFormulaReferenceCanvasFillRect(container, {
      height: 6,
      width: 2,
      x: 49,
      y: 24,
    })).toBeTruthy();
  });

  it("renders formula reference highlights for same-row structured refs", async () => {
    const user = userEvent.setup();

    act(() => {
      setCellInput(0, 0, "Product");
      setCellInput(0, 1, "Qty");
      setCellInput(0, 2, "Amount");
      setCellInput(1, 0, "Tea");
      setCellInput(1, 1, "3");
      expect(createTableFromReference("A1:C2", true).ok).toBe(true);
      setActiveCell({ row: 1, col: 2 });
    });

    const { container } = render(<Spreadsheet />);
    const grid = getGrid(container);

    grid.focus();
    await user.keyboard("=");
    clickCell(container, 1, 1);

    await waitFor(() => {
      expectFormulaReferenceCanvas(container);
      expect(getSpreadsheetStoreDebugSnapshot().editValue).toBe("=[@Qty]");
    });

    expect(findFormulaReferenceCanvasFillRect(container, {
      height: 2,
      width: 6,
      x: 150,
      y: 47,
    })).toBeTruthy();
    expect(findFormulaReferenceCanvasFillRect(container, {
      height: 6,
      width: 2,
      x: 149,
      y: 48,
    })).toBeTruthy();
  });

  it("virtualizes offscreen cells and mounts them after scrolling into view", async () => {
    resetSpreadsheetStore({ persistence: null, rows: 100, cols: 40 });

    act(() => {
      setCellInput(50, 20, "FarCell");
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

  it("highlights the selected row and column headers", () => {
    const { container } = render(<Spreadsheet />);

    act(() => {
      setSelection({ row: 1, col: 1 }, { row: 2, col: 3 });
    });

    expect(getCurrentCanvasFillRectOperations(getColumnHeaderCanvas(container)))
      .toEqual(expect.arrayContaining([
        expect.objectContaining({ fillStyle: "#dbeafe", x: 100, y: 0, width: 100, height: 24 }),
        expect.objectContaining({ fillStyle: "#dbeafe", x: 300, y: 0, width: 100, height: 24 }),
      ]));
    expect(getCurrentCanvasFillRectOperations(getRowHeaderCanvas(container)))
      .toEqual(expect.arrayContaining([
        expect.objectContaining({ fillStyle: "#dbeafe", x: 0, y: 24, width: 50, height: 24 }),
        expect.objectContaining({ fillStyle: "#dbeafe", x: 0, y: 48, width: 50, height: 24 }),
      ]));
  });

  it("copies and pastes through the toolbar clipboard commands", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "Hello");
    });

    clickCell(container, 0, 0);
    await user.click(within(container).getByTitle("Copy"));

    clickCell(container, 2, 2);
    await user.click(within(container).getByTitle("Paste"));

    await waitFor(() => {
      expect(getActiveSheet().cells["2,2"]?.input).toBe("Hello");
    });
  });

  it("paints formatting through the toolbar drag mode and cancels from the command finder", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const { engine, session, interaction } = getSpreadsheetRuntime();
    const sheetId = session.getState().activeSheetId;

    act(() => {
      setCellInput(0, 0, "Source A");
      setCellInput(0, 1, "Source B");
      session.selection.setActiveCell({ row: 0, col: 0 });
      session.toolbar.formatSelectedCells({ bold: true, displayFormat: "#,##0.00" });
      session.selection.setActiveCell({ row: 0, col: 1 });
      session.toolbar.formatSelectedCells({ bgColor: "#ffee88", italic: true });
      session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 1 });
      setCellInput(3, 3, "Keep A");
      setCellInput(3, 4, "=D4&\" Keep B\"");
    });

    const formatPainter = within(container).getByTitle("Format Painter");
    expect(formatPainter.getAttribute("data-command-id")).toBe("format-painter");
    await user.click(formatPainter);

    await waitFor(() => {
      expect(formatPainter.getAttribute("aria-pressed")).toBe("true");
      expect(getGrid(container).getAttribute("data-format-painter-active")).toBe("true");
      expect(getGridCanvas(container).style.cursor).toBe("copy");
      expect(interaction.getState().pointerMode).toBe("formatPainter");
    });

    dragCells(container, 3, 3, 4, 6);

    await waitFor(() => {
      expect(engine.getCellData(sheetId, 3, 3)).toMatchObject({
        input: "Keep A",
        format: { bold: true, displayFormat: "#,##0.00" },
      });
      expect(engine.getCellData(sheetId, 3, 4)).toMatchObject({
        input: "=D4&\" Keep B\"",
        format: { bgColor: "#ffee88", italic: true },
      });
      expect(engine.getCellData(sheetId, 4, 5)?.format?.bold).toBe(true);
      expect(engine.getCellData(sheetId, 4, 6)?.format?.bgColor).toBe("#ffee88");
      expect(formatPainter.getAttribute("aria-pressed")).toBe("false");
      expect(getGrid(container).hasAttribute("data-format-painter-active")).toBe(false);
      expect(interaction.getState().pointerMode).toBe("idle");
    });

    act(() => session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 1 }));
    fireEvent.keyDown(document, { key: "/", altKey: true });
    const finder = within(document.body).getByRole("dialog", { name: "Command finder" });
    await user.type(
      within(finder).getByTestId("command-finder-input"),
      "format painter",
    );
    const finderCommand = within(finder).getByRole("option", { name: /^Format Painter/ });
    expect(finderCommand.getAttribute("data-command-id")).toBe("format-painter");
    await user.click(finderCommand);
    expect(interaction.getState().pointerMode).toBe("formatPainter");

    fireEvent.keyDown(getGrid(container), { key: "Escape" });
    await waitFor(() => {
      expect(interaction.getState().pointerMode).toBe("idle");
      expect(session.formatPainter.getReadModel().active).toBe(false);
      expect(getGrid(container).hasAttribute("data-format-painter-active")).toBe(false);
    });
  });

  it("writes blank toolbar copy and cut results to the browser clipboard", async () => {
    const user = userEvent.setup();
    const { clipboard, restore } = installMockBrowserClipboard();

    try {
      const { container } = render(<Spreadsheet />);

      clickCell(container, 0, 0);
      await user.click(within(container).getByTitle("Copy"));
      expect(clipboard.writeText).toHaveBeenLastCalledWith("");

      await user.click(within(container).getByTitle("Cut"));
      expect(clipboard.writeText).toHaveBeenLastCalledWith("");
      expect(clipboard.writeText).toHaveBeenCalledTimes(2);
    } finally {
      restore();
    }
  });

  it("runs paste special values from the toolbar menu", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "10");
      setCellInput(0, 1, "=A1*2");
    });

    clickCell(container, 0, 1);
    await user.click(within(container).getByTitle("Copy"));

    act(() => {
      setCellInput(0, 0, "30");
    });

    clickCell(container, 2, 2);
    await user.click(within(container).getByTitle("Paste special"));
    await user.click(within(container).getByRole("menuitem", { name: "Values" }));

    await waitFor(() => {
      expect(getActiveSheet().cells["2,2"]?.input).toBe("20");
    });
  });

  it("runs paste special validation from the toolbar menu without replacing content", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const { engine, session } = getSpreadsheetRuntime();
    const sheetId = session.getState().activeSheetId;

    act(() => {
      setCellInput(0, 0, "Allowed");
      engine.addListDataValidationRule(sheetId, {
        ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
        source: { kind: "literal", values: ["Allowed"] },
        invalidBehavior: "reject",
        allowBlank: false,
      });
      setCellInput(2, 2, "Keep");
    });

    clickCell(container, 0, 0);
    await user.click(within(container).getByTitle("Copy"));
    clickCell(container, 2, 2);
    await user.click(within(container).getByTitle("Paste special"));
    await user.click(within(container).getByRole("menuitem", { name: "Validation" }));

    await waitFor(() => {
      expect(getCellData(sheetId, 2, 2)?.input).toBe("Keep");
      expect(engine.getDataValidationRule(sheetId, { row: 2, col: 2 })?.condition)
        .toMatchObject({
          kind: "list",
          source: { kind: "literal", values: ["Allowed"] },
        });
    });
  });

  it("runs paste special values from formulas using localized frozen numbers", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({ persistence: null, rows: 20, cols: 10, locale: "fr-FR", decimalSeparator: "," });
    mockGridLayout();

    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "120000");
      setCellInput(1, 0, "=A1/1,3");
      setSelection({ row: 1, col: 0 }, { row: 1, col: 0 });
      formatSelectedCells({ displayFormat: "#,##0.00" });
    });

    clickCell(container, 1, 0);
    await user.click(within(container).getByTitle("Copy"));

    clickCell(container, 3, 0);
    await user.click(within(container).getByTitle("Paste special"));
    await user.click(within(container).getByRole("menuitem", { name: "Values" }));

    await waitFor(() => {
      const pasted = getActiveSheet().cells["3,0"];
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
      setCellInput(0, 0, "Status");
      setCellInput(0, 1, "Amount");
      setCellInput(1, 0, "Open");
      setCellInput(1, 1, "10");
      setCellInput(2, 0, "Closed");
      setCellInput(2, 1, "20");
      setCellInput(3, 0, "Pending");
      setCellInput(3, 1, "30");
      setSelection({ row: 2, col: 1 }, { row: 2, col: 1 });
    });

    const createButton = within(container).getByTestId("toolbar-filter-toggle");
    expect(createButton.getAttribute("aria-label")).toBe("Create filter");
    await user.click(createButton);

    await waitFor(() => {
      const sheet = getActiveSheet();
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
      const sheet = getActiveSheet();
      expect(sheet.filters).toBeUndefined();
      expect(sheet.filteredRows).toEqual({});
    });
  });

  it("applies horizontal alignment from the toolbar", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const canvas = getGridCanvas(container);

    act(() => {
      setCellInput(0, 0, "Hello");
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
      setCellInput(0, 0, "Hello");
    });

    clickCell(container, 0, 0);
    await user.click(within(container).getByRole("button", { name: "Font family: Default" }));
    await user.click(within(container).getByRole("menuitemradio", { name: "Font family option: Georgia" }));
    await waitFor(() => {
      expect(findLastCanvasTextOperation(canvas, "Hello")?.font).toContain("Georgia, serif");
      expect(getActiveSheet().cells["0,0"]?.format?.fontFamily).toBe("Georgia, serif");
      expect(within(container).getByRole("button", { name: "Font family: Georgia" })).toBeTruthy();
    });

    await user.click(within(container).getByRole("button", { name: "Font family: Georgia" }));
    await user.click(within(container).getByRole("menuitemradio", { name: "Font family option: Default" }));
    await waitFor(() => {
      expect(getActiveSheet().cells["0,0"]?.format?.fontFamily).toBeUndefined();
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
        setCellInput(0, 0, "Hello");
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
      setCellInput(0, 0, "Hello");
    });

    clickCell(container, 0, 0);
    const fontSizeInput = within(container).getByLabelText("Font size");
    await user.clear(fontSizeInput);
    await user.type(fontSizeInput, "18{enter}");
    await waitFor(() => {
      expect(findLastCanvasTextOperation(canvas, "Hello")?.font).toContain("18px");
      expect(getActiveSheet().cells["0,0"]?.format?.fontSize).toBe(18);
    });

    await user.click(within(container).getByTitle("Decrease font size"));
    await waitFor(() => {
      expect(findLastCanvasTextOperation(canvas, "Hello")?.font).toContain("17px");
      expect(getActiveSheet().cells["0,0"]?.format?.fontSize).toBe(17);
    });

    await user.clear(fontSizeInput);
    await user.type(fontSizeInput, "13{enter}");
    await waitFor(() => {
      expect(findLastCanvasTextOperation(canvas, "Hello")?.font).toContain("13px");
      expect(getActiveSheet().cells["0,0"]?.format?.fontSize).toBeUndefined();
    });
  });

  it("applies display format presets from the toolbar menu", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const canvas = getGridCanvas(container);

    act(() => {
      setCellInput(0, 0, "1000.12");
    });

    clickCell(container, 0, 0);
    await user.click(within(container).getByRole("button", { name: "Number format: Automatic" }));

    const automaticOption = within(container).getByRole("menuitemradio", { name: /Automatic/ });
    expect(automaticOption.getAttribute("aria-checked")).toBe("true");

    await user.click(within(container).getByRole("menuitemradio", { name: /Scientific/ }));
    await waitFor(() => {
      expect(findLastCanvasTextOperation(canvas, "1.00E+03")).toBeDefined();
      expect(getActiveSheet().cells["0,0"]?.format?.displayFormat).toBe("0.00E+00");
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
      setCellInput(0, 0, "0.1012");
    });

    clickCell(container, 0, 0);
    await user.click(within(container).getByTitle("Percent format"));
    await waitFor(() => {
      expect(findLastCanvasTextOperation(canvas, "10.12%")).toBeDefined();
      expect(getActiveSheet().cells["0,0"]?.format?.displayFormat).toBe("0.00%");
    });

    await user.click(within(container).getByTitle("Increase decimal places"));
    await waitFor(() => {
      expect(findLastCanvasTextOperation(canvas, "10.120%")).toBeDefined();
      expect(getActiveSheet().cells["0,0"]?.format?.displayFormat).toBe("0.000%");
    });
  });

  it("applies date-time display formats from the toolbar menu", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const canvas = getGridCanvas(container);

    act(() => {
      setCellInput(0, 0, "39717.665972222225");
    });

    clickCell(container, 0, 0);
    await user.click(within(container).getByRole("button", { name: "Number format: Automatic" }));
    await user.click(within(container).getByRole("menuitemradio", { name: /Date time/ }));

    await waitFor(() => {
      expect(findLastCanvasTextOperation(canvas, "9/26/2008 3:59:00 PM")).toBeDefined();
      expect(getActiveSheet().cells["0,0"]?.format?.displayFormat).toBe("m/d/yyyy h:mm:ss AM/PM");
    });
  });

  it("applies a custom display format from the toolbar modal", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const canvas = getGridCanvas(container);

    act(() => {
      setCellInput(0, 0, "1000.12");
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
      expect(getActiveSheet().cells["0,0"]?.format?.displayFormat).toBe("#,##0.0000");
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
      setCellInput(0, 0, "2/1/2024");
      setCellInput(0, 1, "1.234,5");
      setCellInput(0, 2, "=SUM(1,2)");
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
      const store = getSpreadsheetStoreDebugSnapshot();
      expect(store.locale).toBe("fr-FR");
      expect(store.functionLanguage).toBe("");
      expect(store.currencySymbol).toBe("€");
      expect(store.dateOrderPreference).toBe("browser");
      expect(store.decimalSeparator).toBe(",");
      expect(store.thousandsSeparator).toBe(".");
      expect(
        unwrapCellValue(
          getActiveSheet().cells["0,0"]?.value ?? null,
        ),
      ).toBe(buildDateSerial(2024, 2, 1));
      expect(
        unwrapCellValue(
          getActiveSheet().cells["0,1"]?.value ?? null,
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
      setCellInput(0, 0, "2/1/2024");
      setCellInput(0, 1, "TRUE");
      setCellInput(0, 2, "=SUM(1,2)");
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
      const store = getSpreadsheetStoreDebugSnapshot();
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
      expect(getSpreadsheetStoreDebugSnapshot().displayLanguage).toBe("fr");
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
      setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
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
      setSettings({ currencySymbol: "€" });
      setCellInput(0, 0, "1000.12");
    });

    clickCell(container, 0, 0);
    await user.click(within(container).getByTitle("Currency format"));

    await waitFor(() => {
      expect(findLastCanvasTextOperation(canvas, "€1,000.12")).toBeDefined();
      expect(getActiveSheet().cells["0,0"]?.format?.displayFormat).toBe("\"€\"#,##0.00");
      expect(within(container).getByRole("button", { name: "Number format: Currency" })).toBeTruthy();
    });
  });

  it("keeps document overflow layout independent of the active selection", async () => {
    const { container } = render(<Spreadsheet />);
    const canvas = getGridCanvas(container);

    act(() => {
      setCellInput(0, 1, "95.3846153846154");
      setActiveCell({ row: 0, col: 0 });
    });

    await waitFor(() => {
      const op = findLastCanvasTextOperation(canvas, "95.3846153846154");
      expect(op).toBeDefined();
      expect(op?.textAlign).toBe("right");
      expect(op?.x).toBe((2 * DEFAULT_COL_WIDTH) - CELL_PADDING_X);
    });
  });

  it("applies vertical alignment from the toolbar", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const canvas = getGridCanvas(container);

    act(() => {
      setCellInput(0, 0, "Hello");
      setRowHeight(0, 60);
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
      setCellInput(0, 0, "Hello");
    });

    clickCell(container, 0, 0);
    await user.click(within(container).getByTitle("Underline (Ctrl+U)"));
    await waitFor(() => {
      const decorations = getCanvasDecorationOperations(canvas, "Hello");
      expect(decorations).toHaveLength(1);
      expect(getActiveSheet().cells["0,0"]?.format?.underline).toBe(true);
    });

    await user.click(within(container).getByTitle("Strikethrough"));
    await waitFor(() => {
      const decorations = getCanvasDecorationOperations(canvas, "Hello");
      expect(decorations).toHaveLength(2);
      expect(getActiveSheet().cells["0,0"]?.format?.strikethrough).toBe(true);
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
      setCellInput(0, 0, "4");
      setCellInput(1, 0, "8");
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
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
      const sheet = getActiveSheet();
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

  it("creates a semantic conditional format for all values of a Pivot measure", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    let pivotTableId = "";

    act(() => {
      [
        ["Region", "Units", "Sales"],
        ["East", "2", "20"],
        ["West", "3", "30"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => setCellInput(rowIndex, colIndex, value));
      });
      setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
      const created = getSpreadsheetSessionRuntimeBinding()
        .session.pivotTables.dispatchCreateCommand({
          kind: "createPivotTableFromSelection",
          destination: { kind: "newSheet" },
          initialFieldPlacement: "automatic",
        });
      if (!created.ok) throw new Error("Expected PivotTable creation to succeed");
      pivotTableId = created.pivotTable.id;
      setActiveCell({ row: 1, col: 2 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    const scope = within(panel).getByRole("combobox", { name: "Apply rule to" });
    await user.selectOptions(scope, "pivotTableValues");
    expect((within(panel).getByRole("textbox", { name: "Apply to range" }) as HTMLInputElement).disabled)
      .toBe(true);
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const rule = getActiveSheet().conditionalFormats?.[0];
      expect(rule?.scope).toEqual({
        kind: "pivotTableValues",
        pivotTableId,
        measureId: "pivot-source-1:measure:2",
      });
      expect(rule?.ranges.length).toBeGreaterThan(0);
      expect(within(panel).getByText(/all Sum of Sales values/)).toBeTruthy();
    });
  });

  it("uses the active argument separator for conditional format multi-ranges", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setSettings({ locale: "fr-FR", decimalSeparator: "," });
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
      addSelectionRange({ row: 0, col: 2 }, { row: 0, col: 2 });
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
      expect(getActiveSheet().conditionalFormats?.[0]?.ranges).toEqual([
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
      setCellInput(0, 0, "4");
      setCellInput(1, 0, "8");
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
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
      const sheet = getActiveSheet();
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
      setCellInput(0, 0, "4");
      setCellInput(1, 0, "8");
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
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
      const sheet = getActiveSheet();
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
      setCellInput(0, 0, "4");
      setCellInput(1, 0, "8");
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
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
      const sheet = getActiveSheet();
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
      setCellInput(0, 0, "3");
      setCellInput(1, 0, "7");
      setCellInput(0, 1, "4");
      setCellInput(1, 1, "6");
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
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
      const sheet = getActiveSheet();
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
      setCellInput(0, 0, "7");
      setCellInput(0, 1, "5");
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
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
      const sheet = getActiveSheet();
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
      setCellInput(0, 0, "7");
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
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
      const sheet = getActiveSheet();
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
      const sheet = getActiveSheet();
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
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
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
      setCellInput(0, 0, "Project Alpha");
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Text contains");
    const textValue = within(panel).getByRole("textbox", { name: "Text" }) as HTMLInputElement;
    await user.type(textValue, "alpha");
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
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
      const sheet = getActiveSheet();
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
      setCellInput(0, 0, "Project Alpha");
      setCellInput(0, 1, "Alpha");
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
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
      const sheet = getActiveSheet();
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
      setCellInput(0, 0, "Project Alpha");
      setCellInput(0, 1, "Alpha");
      setSelection({ row: 0, col: 1 }, { row: 0, col: 1 });
      expect(defineNamedRange("Needle")).toBe(true);
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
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
      const sheet = getActiveSheet();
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
      setCellInput(0, 0, "5");
      setCellInput(1, 0, "9");
      setCellInput(0, 1, "4");
      setCellInput(1, 1, "6");
      setCellInput(0, 2, "10");
      setCellInput(1, 2, "8");
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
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
      const sheet = getActiveSheet();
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
      setCellInput(0, 0, "Alpha");
      setCellInput(1, 0, "alpha");
      setCellInput(2, 0, "Beta");
      setSelection({ row: 0, col: 0 }, { row: 3, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Duplicate values");
    expect(within(panel).queryByRole("textbox", { name: "Threshold" })).toBeNull();
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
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
      const sheet = getActiveSheet();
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
      setCellInput(0, 0, "=1/0");
      setCellInput(1, 0, "Done");
      setCellInput(2, 0, "=2+2");
      setSelection({ row: 0, col: 0 }, { row: 2, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "Errors");
    expect(within(panel).queryByRole("textbox", { name: "Threshold" })).toBeNull();
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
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
      const sheet = getActiveSheet();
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
      setCellInput(0, 0, "0");
      setCellInput(1, 0, "50");
      setCellInput(2, 0, "100");
      setCellInput(3, 0, "Text");
      setSelection({ row: 0, col: 0 }, { row: 3, col: 0 });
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
      const sheet = getActiveSheet();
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
      setCellInput(0, 0, "0");
      setCellInput(1, 0, "50");
      setCellInput(2, 0, "100");
      setCellInput(0, 1, "25");
      setCellInput(0, 2, "75");
      setSelection({ row: 0, col: 0 }, { row: 2, col: 0 });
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
      const sheet = getActiveSheet();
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
      setCellInput(0, 0, "0");
      setCellInput(1, 0, "25");
      setCellInput(2, 0, "50");
      setCellInput(3, 0, "75");
      setCellInput(4, 0, "100");
      setSelection({ row: 0, col: 0 }, { row: 4, col: 0 });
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
      const sheet = getActiveSheet();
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
      setCellInput(0, 0, "0");
      setCellInput(1, 0, "25");
      setCellInput(2, 0, "50");
      setCellInput(3, 0, "75");
      setCellInput(4, 0, "100");
      setSelection({ row: 0, col: 0 }, { row: 4, col: 0 });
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
      const sheet = getActiveSheet();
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
      setCellInput(0, 0, "0");
      setCellInput(1, 0, "25");
      setCellInput(2, 0, "50");
      setCellInput(3, 0, "75");
      setCellInput(4, 0, "100");
      setCellInput(0, 1, "25");
      setSelection({ row: 0, col: 0 }, { row: 4, col: 0 });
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
      const sheet = getActiveSheet();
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
      setCellInput(0, 0, "0");
      setCellInput(1, 0, "50");
      setCellInput(2, 0, "100");
      setSelection({ row: 0, col: 0 }, { row: 2, col: 0 });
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
      const sheet = getActiveSheet();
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
      setCellInput(0, 0, "-100");
      setCellInput(1, 0, "-50");
      setCellInput(2, 0, "0");
      setCellInput(3, 0, "50");
      setCellInput(4, 0, "100");
      setSelection({ row: 0, col: 0 }, { row: 4, col: 0 });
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
      const sheet = getActiveSheet();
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
      setCellInput(0, 0, "1");
      setCellInput(1, 0, "2");
      setCellInput(2, 0, "2");
      setCellInput(3, 0, "3");
      setCellInput(4, 0, "4");
      setCellInput(5, 0, "Text");
      setSelection({ row: 0, col: 0 }, { row: 5, col: 0 });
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
      const sheet = getActiveSheet();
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
      setCellInput(0, 0, "1");
      setCellInput(1, 0, "2");
      setCellInput(2, 0, "3");
      setCellInput(3, 0, "4");
      setCellInput(4, 0, "Text");
      setSelection({ row: 0, col: 0 }, { row: 4, col: 0 });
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
      const sheet = getActiveSheet();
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
      setCellInput(0, 0, "4");
      setCellInput(1, 0, "8");
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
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
      const sheet = getActiveSheet();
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
      setSettings({ locale: "fr-FR", functionLanguage: "en", decimalSeparator: "," });
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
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
      expect(getActiveSheet().conditionalFormats?.[0]?.condition).toEqual({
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
      setSettings({ locale: "fr-FR", functionLanguage: "en", decimalSeparator: "," });
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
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
      expect(getActiveSheet().conditionalFormats?.[0]?.condition).toEqual({
        type: "formula",
        formula: "=SUM(A1,B1)>1.5",
      });
    });
  });

  it("replaces the active custom formula reference while grid-picking ranges", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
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
      setCellInput(0, 0, "2026-04-28");
      setCellInput(1, 0, "2026-04-29");
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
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
      const sheet = getActiveSheet();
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
      setCellInput(0, 0, String(buildDateSerialFromDate(eightDaysAgo)));
      setCellInput(1, 0, String(buildDateSerialFromDate(sixDaysAgo)));
      setCellInput(2, 0, String(buildDateSerialFromDate(today)));
      setSelection({ row: 0, col: 0 }, { row: 2, col: 0 });
    });

    await user.click(within(container).getByRole("button", { name: "Conditional formatting" }));
    const panel = within(container).getByRole("complementary", { name: "Conditional formatting" });
    await user.click(within(panel).getByRole("button", { name: "New rule" }));
    await chooseConditionalFormatRule(user, panel, "In the last 7 days");
    expect(within(panel).queryByRole("textbox", { name: "Date" })).toBeNull();
    await user.click(within(panel).getByRole("button", { name: "Add rule" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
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
      setCellInput(0, 0, "2026-04-28");
      setCellInput(0, 1, "2026-04-28");
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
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
      const sheet = getActiveSheet();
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
      setSelection({ row: 0, col: 1 }, { row: 0, col: 1 });
    });

    expect(renderCount).toBe(renderCountAfterMount);
  });

  it("filters conditional format rules by current selection or worksheet", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "9");
      setCellInput(0, 1, "9");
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
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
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
      setSelection({ row: 0, col: 1 }, { row: 0, col: 1 });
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
      setCellInput(0, 0, "9");
      setCellInput(0, 1, "4");
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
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
      expect(getSpreadsheetStoreDebugSnapshot().selection.activeCell).toEqual({ row: 0, col: 1 });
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
      setCellInput(0, 0, "9");
      setCellInput(0, 1, "9");
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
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
      const sheet = getActiveSheet();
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
      setCellInput(0, 0, "9");
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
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
      const sheet = getActiveSheet();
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
      const sheet = getActiveSheet();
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
      const sheet = getActiveSheet();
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
      setCellInput(0, 0, "9");
      setCellInput(0, 1, "9");
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
      addGreaterThanConditionalFormatRule(5, {
        bgColor: "#fce8e6",
      });
      setSelection({ row: 0, col: 1 }, { row: 0, col: 1 });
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
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });
    await user.click(within(panel).getByRole("button", { name: "Rule actions" }));
    await user.click(within(panel).getByRole("menuitem", { name: "Clear rules from selected range" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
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
      setCellInput(0, 0, "9");
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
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
    expect(getActiveSheet().conditionalFormats).toHaveLength(2);

    await user.click(within(panel).getByRole("button", { name: "Rule actions" }));
    await user.click(within(panel).getByRole("menuitem", { name: "Clear all rules on this sheet" }));

    await waitFor(() => {
      expect(getActiveSheet().conditionalFormats ?? []).toEqual([]);
      expect(within(panel).getByText("No conditional format rules")).toBeTruthy();
    });
  });

  it("preserves regular conditional format fields that the side panel does not edit", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "9");
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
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
      const sheet = getActiveSheet();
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
      setCellInput(0, 0, "9");
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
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
      const sheet = getActiveSheet();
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
      setCellInput(0, 0, "9");
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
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
      const sheet = getActiveSheet();
      expect(sheet.conditionalFormats?.[0]?.stopIfTrue).toBeUndefined();
    });

    await user.click(within(panel).getByRole("button", { name: "Duplicate rule Greater than 5" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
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
      setCellInput(0, 0, "Hello");
    });

    clickCell(container, 0, 0);

    await user.click(within(container).getByRole("button", { name: "Text color" }));
    await user.click(within(container).getByRole("menuitemradio", { name: "Use text color #34a853" }));

    await waitFor(() => {
      expect(getActiveSheet().cells["0,0"]?.format?.textColor).toBe("#34a853");
      expect(findLastCanvasTextOperation(canvas, "Hello")?.fillStyle).toBe("#34a853");
    });

    await user.click(within(container).getByRole("button", { name: "Background color" }));
    await user.click(within(container).getByRole("menuitemradio", { name: "Use background color #fbbc04" }));

    await waitFor(() => {
      expect(getActiveSheet().cells["0,0"]?.format?.bgColor).toBe("#fbbc04");
      expect(findLastCanvasFillRectIndex(canvas, "#fbbc04")).toBeGreaterThanOrEqual(0);
    });

    await user.click(within(container).getByRole("button", { name: "Text color" }));
    await user.click(within(container).getByRole("button", { name: "Reset" }));

    await waitFor(() => {
      expect(getActiveSheet().cells["0,0"]?.format?.textColor).toBeUndefined();
      expect(findLastCanvasTextOperation(canvas, "Hello")?.fillStyle).toBe("#000");
    });

    await user.click(within(container).getByRole("button", { name: "Background color" }));
    await user.click(within(container).getByRole("button", { name: "Reset" }));

    await waitFor(() => {
      expect(getActiveSheet().cells["0,0"]?.format?.bgColor).toBeUndefined();
    });
  });

  it("remembers more-colors picks at the document level and shows them as custom colors", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "Hello");
    });

    clickCell(container, 0, 0);

    await user.click(within(container).getByRole("button", { name: "Text color" }));
    fireEvent.change(within(container).getByTestId("text-color-more-input"), {
      target: { value: "#123456" },
    });

    await waitFor(() => {
      expect(getActiveSheet().cells["0,0"]?.format?.textColor).toBe("#123456");
      expect(getSpreadsheetStoreDebugSnapshot().customColors).toEqual(["#123456"]);
    });

    await user.click(within(container).getByRole("button", { name: "Background color" }));
    expect(within(container).getByText("Custom colors")).toBeTruthy();
    await user.click(within(container).getByRole("menuitemradio", { name: "Use background color #123456" }));

    await waitFor(() => {
      expect(getActiveSheet().cells["0,0"]?.format?.bgColor).toBe("#123456");
    });
  });

  it("applies chart series colors from the chart editor", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "Month");
      setCellInput(0, 1, "Revenue");
      setCellInput(0, 2, "Cost");
      setCellInput(1, 0, "Jan");
      setCellInput(1, 1, "10");
      setCellInput(1, 2, "4");
      setCellInput(2, 0, "Feb");
      setCellInput(2, 1, "15");
      setCellInput(2, 2, "6");
      setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
    });

    await user.click(within(container).getByRole("button", { name: "Insert chart" }));

    const panel = await within(container).findByTestId("chart-editor-panel");
    expect(within(panel).getByTestId("chart-editor-series-row-0").textContent).toContain("Revenue");
    expect(within(panel).getByTestId("chart-editor-series-row-1").textContent).toContain("Cost");

    await user.click(within(panel).getByRole("button", { name: "Cost color" }));
    await user.click(within(panel).getByRole("menuitemradio", { name: "Use Cost color #ea4335" }));

    await waitFor(() => {
      const chart = getSpreadsheetStoreDebugSnapshot().sheetObjects["sheet-object-1"]?.chart;
      expect(chart?.series).toEqual([
        { sourceIndex: 0 },
        { color: "#ea4335", sourceIndex: 1 },
      ]);
      expect(within(container).getByTestId("chart-bar-sheet-object-1-1-0").style.backgroundColor)
        .toBe("rgb(234, 67, 53)");
    });

    await user.click(within(panel).getByRole("button", { name: "Cost color" }));
    await user.click(within(panel).getByRole("button", { name: "Reset" }));

    await waitFor(() => {
      const chart = getSpreadsheetStoreDebugSnapshot().sheetObjects["sheet-object-1"]?.chart;
      expect(chart?.seriesStyles).toBeUndefined();
      expect(chart?.series).toEqual([
        { sourceIndex: 0 },
        { sourceIndex: 1 },
      ]);
      expect(within(container).getByTestId("chart-bar-sheet-object-1-1-0").style.backgroundColor)
        .toBe("rgb(52, 168, 83)");
    });
  });

  it("edits and renders per-series fill, line, and marker styles", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "Month");
      setCellInput(0, 1, "Sales");
      setCellInput(1, 0, "Jan");
      setCellInput(1, 1, "10");
      setCellInput(2, 0, "Feb");
      setCellInput(2, 1, "15");
      setSelection({ row: 0, col: 0 }, { row: 2, col: 1 });
    });

    await user.click(within(container).getByRole("button", { name: "Insert chart" }));
    const panel = await within(container).findByTestId("chart-editor-panel");
    await user.click(within(panel).getByTestId("chart-editor-series-toggle-0"));

    await user.click(within(panel).getByRole("button", { name: "Sales fill color" }));
    fireEvent.change(within(container).getByTestId("chart-series-fill-color-more-input-0"), {
      target: { value: "#ff8800" },
    });
    const fillTransparency = within(panel)
      .getByTestId("chart-editor-series-fill-transparency-0") as HTMLInputElement;
    expect(fillTransparency.type).toBe("range");
    expect(
      within(panel).getByTestId("chart-editor-series-fill-transparency-0-value"),
    ).toHaveProperty("textContent", "0%");
    fireEvent.change(fillTransparency, {
      target: { value: "35" },
    });
    await user.click(within(panel).getByRole("button", { name: "Sales line color" }));
    fireEvent.change(within(container).getByTestId("chart-series-line-color-more-input-0"), {
      target: { value: "#7c3aed" },
    });
    fireEvent.change(within(panel).getByTestId("chart-editor-series-line-width-0"), {
      target: { value: "4" },
    });
    await user.selectOptions(
      within(panel).getByTestId("chart-editor-series-line-dash-0"),
      "dashDot",
    );
    const lineTransparency = within(panel)
      .getByTestId("chart-editor-series-line-transparency-0") as HTMLInputElement;
    expect(lineTransparency.type).toBe("range");
    fireEvent.change(lineTransparency, {
      target: { value: "25" },
    });
    await user.selectOptions(
      within(panel).getByTestId("chart-editor-series-marker-shape-0"),
      "diamond",
    );
    fireEvent.change(within(panel).getByTestId("chart-editor-series-marker-size-0"), {
      target: { value: "14" },
    });
    await user.click(within(panel).getByRole("button", { name: "Sales marker fill color" }));
    fireEvent.change(within(container).getByTestId("chart-series-marker-fill-color-more-input-0"), {
      target: { value: "#fbbc04" },
    });
    await user.click(within(panel).getByRole("button", { name: "Sales marker outline color" }));
    fireEvent.change(within(container).getByTestId("chart-series-marker-line-color-more-input-0"), {
      target: { value: "#111827" },
    });

    await waitFor(() => {
      expect(
        getSpreadsheetStoreDebugSnapshot()
          .sheetObjects["sheet-object-1"]?.chart?.series?.[0]?.style,
      ).toEqual({
        fill: { color: "#ff8800", transparency: 0.35 },
        line: {
          color: "#7c3aed",
          dash: "dashDot",
          transparency: 0.25,
          width: 4,
        },
        marker: {
          fill: { color: "#fbbc04" },
          line: { color: "#111827" },
          shape: "diamond",
          size: 14,
        },
      });
      const bar = within(container).getByTestId("chart-bar-sheet-object-1-0-0");
      expect(bar.style.backgroundColor).toBe("rgba(255, 136, 0, 0.65)");
      expect(bar.style.opacity).toBe("");
      expect(bar.style.borderColor).toBe("rgba(124, 58, 237, 0.75)");
      expect(
        within(panel).getByTestId("chart-editor-series-fill-transparency-0-value"),
      ).toHaveProperty("textContent", "35%");
      expect(
        within(panel).getByTestId("chart-editor-series-line-transparency-0-value"),
      ).toHaveProperty("textContent", "25%");
    });

    await user.selectOptions(
      within(panel).getByTestId("chart-editor-type-select"),
      "line",
    );

    await waitFor(() => {
      const line = within(container)
        .getByTestId("chart-line-sheet-object-1-0")
        .querySelector("path");
      expect(line?.getAttribute("stroke")).toBe("#7c3aed");
      expect(line?.getAttribute("stroke-width")).toBe("4");
      expect(line?.getAttribute("stroke-dasharray")).toBe("16 8 4 8");
      expect(line?.getAttribute("stroke-opacity")).toBe("0.75");
      const marker = within(container).getByTestId("chart-point-sheet-object-1-0-0");
      expect(marker.getAttribute("data-marker-shape")).toBe("diamond");
      expect(marker.getAttribute("data-marker-size")).toBe("14");
      expect(marker.getAttribute("data-marker-fill")).toBe("#fbbc04");
      expect(marker.getAttribute("data-marker-line")).toBe("#111827");
    });

    await user.click(within(panel).getByTestId("chart-editor-series-style-reset-0"));
    await waitFor(() => {
      expect(
        getSpreadsheetStoreDebugSnapshot()
          .sheetObjects["sheet-object-1"]?.chart?.series?.[0]?.style,
      ).toBeUndefined();
      const line = within(container)
        .getByTestId("chart-line-sheet-object-1-0")
        .querySelector("path");
      expect(line?.getAttribute("stroke")).toBe("#4285f4");
      const marker = within(container).getByTestId("chart-point-sheet-object-1-0-0");
      expect(marker.getAttribute("data-marker-shape")).toBe("circle");
      expect(marker.getAttribute("data-marker-size")).toBe("8");
    });
  });

  it("renders scatter series on independent primary and secondary numeric axes", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "Month");
      setCellInput(0, 1, "Revenue");
      setCellInput(0, 2, "Rate");
      setCellInput(0, 3, "Secondary X");
      setCellInput(1, 0, "Jan");
      setCellInput(1, 1, "20");
      setCellInput(1, 2, "0.2");
      setCellInput(1, 3, "100");
      setCellInput(2, 0, "Feb");
      setCellInput(2, 1, "80");
      setCellInput(2, 2, "0.8");
      setCellInput(2, 3, "300");
      setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
    });

    await user.click(within(container).getByRole("button", { name: "Insert chart" }));
    const panel = await within(container).findByTestId("chart-editor-panel");
    await user.selectOptions(
      within(panel).getByTestId("chart-editor-type-select"),
      "scatter",
    );
    await user.click(within(panel).getByTestId("chart-editor-series-toggle-1"));

    const seriesType = within(panel)
      .getByTestId("chart-editor-series-type-1") as HTMLSelectElement;
    const axisGroup = within(panel)
      .getByTestId("chart-editor-series-axis-1") as HTMLSelectElement;
    expect(seriesType.disabled).toBe(true);
    expect(axisGroup.disabled).toBe(false);

    const xValuesInput = within(panel).getByTestId("chart-editor-series-x-values-1");
    await user.type(xValuesInput, "D2:D3{Enter}");
    await user.selectOptions(axisGroup, "secondary");
    fireEvent.change(
      within(panel).getByTestId("chart-editor-series-line-width-1"),
      { target: { value: "3" } },
    );

    await waitFor(() => {
      expect(
        getSpreadsheetStoreDebugSnapshot()
          .sheetObjects["sheet-object-1"]?.chart?.series?.[1],
      ).toMatchObject({
        axisGroup: "secondary",
        style: { line: { width: 3 } },
        xValuesSource: {
          range: { start: { row: 1, col: 3 }, end: { row: 2, col: 3 } },
        },
      });
      const render = within(container).getByTestId("chart-render-sheet-object-1");
      expect(render.getAttribute("data-chart-kind")).toBe("combo");
      expect(render.getAttribute("data-chart-base-kind")).toBe("scatter");
      expect(render.getAttribute("data-has-primary-x-axis")).toBe("true");
      expect(render.getAttribute("data-has-secondary-x-axis")).toBe("true");
      expect(
        within(container)
          .getByTestId("chart-scatter-sheet-object-1-0")
          .getAttribute("data-axis-group"),
      ).toBe("primary");
      expect(
        within(container)
          .getByTestId("chart-scatter-sheet-object-1-1")
          .getAttribute("data-axis-group"),
      ).toBe("secondary");
      expect(
        within(container)
          .getByTestId("chart-point-sheet-object-1-1-1")
          .getAttribute("data-x-value"),
      ).toBe("300");
      expect(
        within(container)
          .getByTestId("chart-secondary-x-value-label-sheet-object-1-3")
          .getAttribute("data-value"),
      ).toBe("300");
      const scatterLine = within(container)
        .getByTestId("chart-scatter-line-sheet-object-1-1")
        .querySelector("path");
      expect(scatterLine?.getAttribute("stroke-width")).toBe("3");
    });
  });

  it("switches a live chart through area, pie, doughnut, and scatter renderers", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "Month");
      setCellInput(0, 1, "Revenue");
      setCellInput(0, 2, "Cost");
      setCellInput(1, 0, "Jan");
      setCellInput(1, 1, "10");
      setCellInput(1, 2, "4");
      setCellInput(2, 0, "Feb");
      setCellInput(2, 1, "15");
      setCellInput(2, 2, "6");
      setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
    });

    await user.click(within(container).getByRole("button", { name: "Insert chart" }));
    const panel = await within(container).findByTestId("chart-editor-panel");
    const typeSelect = within(panel).getByTestId("chart-editor-type-select") as HTMLSelectElement;
    expect(Array.from(typeSelect.options, (option) => option.text)).toEqual([
      "Column",
      "Bar",
      "Line",
      "Area",
      "Pie",
      "Doughnut",
      "Scatter",
    ]);

    await user.selectOptions(typeSelect, "area");
    await waitFor(() => {
      expect(getSpreadsheetStoreDebugSnapshot().sheetObjects["sheet-object-1"]?.chart?.type)
        .toBe("area");
      expect(within(container).getByTestId("chart-render-sheet-object-1").getAttribute("data-chart-kind"))
        .toBe("area");
      expect(within(container).getByTestId("chart-area-sheet-object-1-0")).toBeTruthy();
    });

    await user.selectOptions(typeSelect, "pie");
    await waitFor(() => {
      expect(within(container).getByTestId("chart-render-sheet-object-1").getAttribute("data-chart-kind"))
        .toBe("pie");
      expect(within(container).getByTestId("chart-slice-sheet-object-1-0").getAttribute("data-value"))
        .toBe("10");
    });

    await user.selectOptions(typeSelect, "doughnut");
    await waitFor(() => {
      expect(within(container).getByTestId("chart-render-sheet-object-1").getAttribute("data-chart-kind"))
        .toBe("doughnut");
      expect(within(container).getByTestId("chart-slice-sheet-object-1-0").getAttribute("d"))
        .toContain("A 0.58 0.58");
    });

    await user.selectOptions(typeSelect, "scatter");
    await waitFor(() => {
      expect(within(container).getByTestId("chart-render-sheet-object-1").getAttribute("data-chart-kind"))
        .toBe("scatter");
      expect(within(container).getByTestId("chart-point-sheet-object-1-0-1").getAttribute("data-x-value"))
        .toBe("2");
    });
  });

  it("applies pie slice colors from the chart editor", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "Month");
      setCellInput(0, 1, "Revenue");
      setCellInput(1, 0, "Jan");
      setCellInput(1, 1, "10");
      setCellInput(2, 0, "Feb");
      setCellInput(2, 1, "15");
      setSelection({ row: 0, col: 0 }, { row: 2, col: 1 });
    });

    await user.click(within(container).getByRole("button", { name: "Insert chart" }));
    const panel = await within(container).findByTestId("chart-editor-panel");

    expect(within(panel).queryByTestId("chart-editor-category-color-row-0")).toBeNull();

    await user.selectOptions(
      within(panel).getByTestId("chart-editor-type-select"),
      "pie",
    );
    await waitFor(() => {
      expect(within(panel).getByTestId("chart-editor-category-color-row-0").textContent)
        .toContain("Jan");
      expect(within(panel).getByTestId("chart-editor-category-color-row-1").textContent)
        .toContain("Feb");
    });

    await user.click(within(panel).getByRole("button", { name: "Feb slice color" }));
    await user.click(within(panel).getByRole("menuitemradio", { name: "Use Feb slice color #ea4335" }));

    await waitFor(() => {
      const chart = getSpreadsheetStoreDebugSnapshot().sheetObjects["sheet-object-1"]?.chart;
      expect(chart?.categoryStyles).toEqual([
        {},
        { color: "#ea4335" },
      ]);
      expect(within(container).getByTestId("chart-slice-sheet-object-1-1").getAttribute("fill"))
        .toBe("#ea4335");
    });

    await user.click(within(panel).getByRole("button", { name: "Feb slice color" }));
    await user.click(within(panel).getByRole("button", { name: "Reset" }));

    await waitFor(() => {
      const chart = getSpreadsheetStoreDebugSnapshot().sheetObjects["sheet-object-1"]?.chart;
      expect(chart?.categoryStyles).toBeUndefined();
      expect(within(container).getByTestId("chart-slice-sheet-object-1-1").getAttribute("fill"))
        .toBe("#34a853");
    });
  });

  it("edits chart series and category labels live from the panel", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "Month");
      setCellInput(0, 1, "Revenue");
      setCellInput(0, 2, "Cost");
      setCellInput(1, 0, "Jan");
      setCellInput(1, 1, "10");
      setCellInput(1, 2, "4");
      setCellInput(2, 0, "Feb");
      setCellInput(2, 1, "15");
      setCellInput(2, 2, "6");
      setCellInput(1, 3, "North");
      setCellInput(2, 3, "South");
      setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
    });

    await user.click(within(container).getByRole("button", { name: "Insert chart" }));
    const panel = await within(container).findByTestId("chart-editor-panel");

    // Renaming a series applies immediately on Enter.
    await user.click(within(panel).getByTestId("chart-editor-series-toggle-1"));
    const nameInput = within(panel).getByTestId("chart-editor-series-name-1");
    await user.clear(nameInput);
    await user.type(nameInput, "Expenses{Enter}");

    await waitFor(() => {
      expect(getSpreadsheetStoreDebugSnapshot().sheetObjects["sheet-object-1"]?.chart?.series)
        .toEqual([
          { color: "#4285f4", sourceIndex: 0 },
          { color: "#34a853", name: "Expenses", sourceIndex: 1 },
        ]);
      expect(within(panel).getByTestId("chart-editor-series-row-1").textContent)
        .toContain("Expenses");
    });

    // Reordering applies immediately.
    await user.click(within(panel).getByTestId("chart-editor-series-up-1"));
    await waitFor(() => {
      expect(getSpreadsheetStoreDebugSnapshot().sheetObjects["sheet-object-1"]?.chart?.series)
        .toEqual([
          { color: "#34a853", name: "Expenses", sourceIndex: 1 },
          { color: "#4285f4", sourceIndex: 0 },
        ]);
      expect(within(panel).getByTestId("chart-editor-series-row-0").textContent)
        .toContain("Expenses");
    });

    // Picking X-axis labels from the grid applies only after Done.
    await user.click(within(panel).getByTestId("chart-editor-category-pick"));
    act(() => {
      setSelection({ row: 1, col: 3 }, { row: 2, col: 3 });
    });
    await waitFor(() => {
      expect((within(panel).getByTestId("chart-editor-category-range-input") as HTMLInputElement).value)
        .toBe("D2:D3");
    });
    expect(within(container).getByTestId("chart-category-sheet-object-1-0").textContent).toBe("Jan");
    fireEvent.mouseUp(document.body);
    expect(within(panel).getByTestId("chart-editor-category-range-input").getAttribute("data-picking"))
      .toBe("true");
    await user.click(within(panel).getByTestId("chart-editor-category-range-input-done"));

    await waitFor(() => {
      const chart = getSpreadsheetStoreDebugSnapshot().sheetObjects["sheet-object-1"]?.chart;
      expect(chart?.categorySource).toMatchObject({
        range: { start: { row: 1, col: 3 }, end: { row: 2, col: 3 } },
      });
      expect(within(container).getByTestId("chart-category-sheet-object-1-0").textContent)
        .toBe("North");
    });

    // Reset X-axis labels back to automatic.
    await user.click(within(panel).getByTestId("chart-editor-category-automatic"));
    await waitFor(() => {
      expect(getSpreadsheetStoreDebugSnapshot().sheetObjects["sheet-object-1"]?.chart?.categorySource)
        .toBeUndefined();
      expect(within(container).getByTestId("chart-category-sheet-object-1-0").textContent)
        .toBe("Jan");
    });

    // Removing a series applies immediately.
    await user.click(within(panel).getByTestId("chart-editor-series-toggle-1"));
    await user.click(within(panel).getByTestId("chart-editor-series-remove-1"));
    await waitFor(() => {
      expect(getSpreadsheetStoreDebugSnapshot().sheetObjects["sheet-object-1"]?.chart?.series)
        .toEqual([{ color: "#34a853", name: "Expenses", sourceIndex: 1 }]);
      expect(within(panel).queryByTestId("chart-editor-series-row-1")).toBeNull();
    });
  });

  it("edits the chart data range by typing or picking from the grid", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const chartSheetId = getSpreadsheetRuntime().session.getState().activeSheetId;
    let sourceSheetId = "";

    act(() => {
      setCellInput(0, 0, "Month");
      setCellInput(0, 1, "Revenue");
      setCellInput(0, 2, "Cost");
      setCellInput(1, 0, "Jan");
      setCellInput(1, 1, "10");
      setCellInput(1, 2, "4");
      setCellInput(2, 0, "Feb");
      setCellInput(2, 1, "15");
      setCellInput(2, 2, "6");
      setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
      sourceSheetId = getSpreadsheetRuntime().engine.addSheet();
      [
        ["Month", "Revenue", "Cost"],
        ["Jan", "10", "4"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => {
          getSpreadsheetRuntime().engine.setCellInput(sourceSheetId, rowIndex, colIndex, value);
        });
      });
    });

    await user.click(within(container).getByRole("button", { name: "Insert chart" }));
    const panel = await within(container).findByTestId("chart-editor-panel");
    const sourceInput = within(panel).getByTestId("chart-editor-source-range-input") as HTMLInputElement;
    expect(sourceInput.value).toBe("A1:C3");

    // Typing a new range applies on Enter.
    await user.clear(sourceInput);
    await user.type(sourceInput, "A1:B3{Enter}");
    await waitFor(() => {
      const source = getSpreadsheetStoreDebugSnapshot()
        .sheetObjects["sheet-object-1"]?.chart?.source;
      expect(source?.kind === "range" ? source.range : null)
        .toEqual({ start: { row: 0, col: 0 }, end: { row: 2, col: 1 } });
    });

    // Invalid text shows an inline error and Escape reverts to the applied range.
    await user.clear(sourceInput);
    await user.type(sourceInput, "A1;B3{Enter}");
    expect(sourceInput.getAttribute("aria-invalid")).toBe("true");
    expect(within(panel).getByTestId("chart-editor-source-range-input-error")).toBeTruthy();
    fireEvent.keyDown(sourceInput, { key: "Escape" });
    await waitFor(() => {
      expect((within(panel).getByTestId("chart-editor-source-range-input") as HTMLInputElement).value)
        .toBe("A1:B3");
    });

    // Picking from the grid stays a draft until Done.
    await user.click(within(panel).getByTestId("chart-editor-source-pick"));
    act(() => {
      setActiveSheet(sourceSheetId);
      setSelection({ row: 0, col: 0 }, { row: 1, col: 2 });
    });
    await waitFor(() => {
      expect((within(panel).getByTestId("chart-editor-source-range-input") as HTMLInputElement).value)
        .toBe("A1:C2");
    });
    fireEvent.mouseUp(document.body);
    expect(within(panel).getByTestId("chart-editor-source-range-input").getAttribute("data-picking"))
      .toBe("true");
    expect(getSpreadsheetRuntime().session.getState().activeSheetId).toBe(sourceSheetId);
    expect(getSpreadsheetStoreDebugSnapshot().sheetObjects["sheet-object-1"]?.chart?.source)
      .toMatchObject({
        sheetId: chartSheetId,
        range: { start: { row: 0, col: 0 }, end: { row: 2, col: 1 } },
      });
    await user.click(within(panel).getByTestId("chart-editor-source-range-input-done"));
    await waitFor(() => {
      const source = getSpreadsheetStoreDebugSnapshot()
        .sheetObjects["sheet-object-1"]?.chart?.source;
      expect(source?.kind === "range" ? source.range : null)
        .toEqual({ start: { row: 0, col: 0 }, end: { row: 1, col: 2 } });
      expect(source?.kind === "range" ? source.sheetId : null).toBe(sourceSheetId);
      expect(getSpreadsheetRuntime().session.getState().activeSheetId).toBe(chartSheetId);
      expect(getSpreadsheetStoreDebugSnapshot().selection.activeCell)
        .toEqual({ row: 0, col: 0 });
      expect(within(container).getByTestId("chart-category-sheet-object-1-0").textContent)
        .toBe("Jan");
      expect(within(container).queryByTestId("chart-category-sheet-object-1-1")).toBeNull();
    });
  });

  it("highlights chart ranges in their series colors while the panel is open", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "Month");
      setCellInput(0, 1, "Revenue");
      setCellInput(0, 2, "Cost");
      setCellInput(1, 0, "Jan");
      setCellInput(1, 1, "10");
      setCellInput(1, 2, "4");
      setCellInput(2, 0, "Feb");
      setCellInput(2, 1, "15");
      setCellInput(2, 2, "6");
      setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
    });

    await user.click(within(container).getByRole("button", { name: "Insert chart" }));
    const panel = await within(container).findByTestId("chart-editor-panel");

    // Idle: category labels grey, each series' header and values in its color.
    await waitFor(() => {
      expect(getActiveReferenceHighlights().map((highlight) => ({
        color: highlight.color,
        label: highlight.label,
        lineStyle: highlight.lineStyle,
      }))).toEqual([
        { color: "#6b7280", label: "A2:A3", lineStyle: "solid" },
        { color: "#4285f4", label: "B1", lineStyle: "solid" },
        { color: "#4285f4", label: "B2:B3", lineStyle: "solid" },
        { color: "#34a853", label: "C1", lineStyle: "solid" },
        { color: "#34a853", label: "C2:C3", lineStyle: "solid" },
      ]);
    });

    // Picking a series' values shows only that range, dashed, in its color.
    await user.click(within(panel).getByTestId("chart-editor-series-toggle-1"));
    await user.click(within(panel).getByTestId("chart-editor-series-values-pick-1"));
    await waitFor(() => {
      const highlights = getActiveReferenceHighlights();
      expect(highlights).toHaveLength(1);
      expect(highlights[0]).toMatchObject({
        color: "#34a853",
        label: "C2:C3",
        lineStyle: "dashed",
      });
    });

    // Escape returns to the full colored overview.
    fireEvent.keyDown(document, { key: "Escape" });
    await waitFor(() => {
      expect(getActiveReferenceHighlights()).toHaveLength(5);
    });
  });

  it("arms data-range picking when inserting a chart with no data around the selection", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "Month");
      setCellInput(0, 1, "Revenue");
      setCellInput(1, 0, "Jan");
      setCellInput(1, 1, "10");
      setCellInput(2, 0, "Feb");
      setCellInput(2, 1, "15");
      setSelection({ row: 9, col: 6 }, { row: 9, col: 6 });
    });

    await user.click(within(container).getByRole("button", { name: "Insert chart" }));
    const panel = await within(container).findByTestId("chart-editor-panel");

    // The chart starts without a source and the panel opens ready to pick one.
    expect(getSpreadsheetStoreDebugSnapshot().sheetObjects["sheet-object-1"]?.chart?.source)
      .toBeUndefined();
    const sourceInput = within(panel).getByTestId("chart-editor-source-range-input");
    expect(sourceInput.getAttribute("data-picking")).toBe("true");

    act(() => {
      setSelection({ row: 0, col: 0 }, { row: 2, col: 1 });
    });
    fireEvent.mouseUp(document.body);
    expect(sourceInput.getAttribute("data-picking")).toBe("true");
    await user.click(within(panel).getByTestId("chart-editor-source-range-input-done"));

    await waitFor(() => {
      expect(getSpreadsheetStoreDebugSnapshot().sheetObjects["sheet-object-1"]?.chart?.source)
        .toMatchObject({
          orientation: "columns",
          range: { start: { row: 0, col: 0 }, end: { row: 2, col: 1 } },
        });
      expect(within(container).getByTestId("chart-bar-sheet-object-1-0-1").getAttribute("data-value"))
        .toBe("15");
    });
  });

  it("toggles chart display options live from the panel", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "Month");
      setCellInput(0, 1, "Revenue");
      setCellInput(1, 0, "Jan");
      setCellInput(1, 1, "10");
      setCellInput(2, 0, "Feb");
      setCellInput(2, 1, "15");
      setSelection({ row: 1, col: 1 }, { row: 2, col: 1 });
      formatSelectedCells({ displayFormat: "#,##0.00" });
      setSelection({ row: 0, col: 0 }, { row: 2, col: 1 });
    });

    await user.click(within(container).getByRole("button", { name: "Insert chart" }));
    const panel = await within(container).findByTestId("chart-editor-panel");

    // Defaults: gridlines, category labels, and value-axis labels are visible;
    // data labels are not. Labels inherit the source cells' number format.
    expect(within(container).getByTestId("chart-axis-tick-sheet-object-1-1")).toBeTruthy();
    expect(within(container).getByTestId("chart-category-sheet-object-1-0")).toBeTruthy();
    expect(within(container).getByTestId("chart-value-label-sheet-object-1-0").textContent)
      .toBe("0.00");
    expect(within(container).queryByTestId("chart-data-label-sheet-object-1-0-0")).toBeNull();

    await user.click(within(panel).getByTestId("chart-editor-data-labels-toggle"));
    await waitFor(() => {
      expect(getSpreadsheetStoreDebugSnapshot().sheetObjects["sheet-object-1"]?.chart?.dataLabels)
        .toBe(true);
      expect(within(container).getByTestId("chart-data-label-sheet-object-1-0-0").textContent)
        .toBe("10.00");
    });

    await user.click(within(panel).getByTestId("chart-editor-gridlines-toggle"));
    await waitFor(() => {
      expect(getSpreadsheetStoreDebugSnapshot().sheetObjects["sheet-object-1"]?.chart?.showGridlines)
        .toBe(false);
      // The zero baseline stays; the dashed gridlines go away.
      expect(within(container).getByTestId("chart-axis-tick-sheet-object-1-0")).toBeTruthy();
      expect(within(container).queryByTestId("chart-axis-tick-sheet-object-1-1")).toBeNull();
    });

    await user.click(within(panel).getByTestId("chart-editor-category-axis-toggle"));
    await waitFor(() => {
      expect(within(container).queryByTestId("chart-category-sheet-object-1-0")).toBeNull();
    });

    await user.click(within(panel).getByTestId("chart-editor-value-axis-toggle"));
    await waitFor(() => {
      expect(within(container).queryByTestId("chart-value-label-sheet-object-1-0")).toBeNull();
    });

    // Undo restores the last toggle.
    act(() => {
      undo();
    });
    await waitFor(() => {
      expect(within(container).getByTestId("chart-value-label-sheet-object-1-0")).toBeTruthy();
    });
  });

  it("positions chart legends and overlays them without reserving plot space", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "Month");
      setCellInput(0, 1, "A single unusually long revenue series");
      setCellInput(0, 2, "Cost");
      setCellInput(1, 0, "Jan");
      setCellInput(1, 1, "10");
      setCellInput(1, 2, "4");
      setCellInput(2, 0, "Feb");
      setCellInput(2, 1, "15");
      setCellInput(2, 2, "6");
      setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
    });

    await user.click(within(container).getByRole("button", { name: "Insert chart" }));
    const panel = await within(container).findByTestId("chart-editor-panel");
    const layout = within(container).getByTestId("chart-legend-layout-sheet-object-1");
    const plot = within(container).getByTestId("chart-plot-layout-sheet-object-1");
    const legend = within(container).getByTestId("chart-legend-sheet-object-1");

    expect(layout.getAttribute("data-legend-position")).toBe("right");
    expect(layout.getAttribute("data-legend-overlay")).toBe("false");
    expect(Array.from(layout.children)).toEqual([plot, legend]);

    await user.click(within(panel).getByText("Legend & labels"));
    await user.selectOptions(
      within(panel).getByTestId("chart-editor-legend-position"),
      "top",
    );

    await waitFor(() => {
      expect(getSpreadsheetStoreDebugSnapshot().sheetObjects["sheet-object-1"]?.chart?.legend)
        .toMatchObject({ position: "top" });
      expect(layout.getAttribute("data-legend-position")).toBe("top");
      expect(Array.from(layout.children)).toEqual([
        within(container).getByTestId("chart-legend-sheet-object-1"),
        within(container).getByTestId("chart-plot-layout-sheet-object-1"),
      ]);
    });

    await user.click(within(panel).getByTestId("chart-editor-legend-overlay"));
    await waitFor(() => {
      expect(getSpreadsheetStoreDebugSnapshot().sheetObjects["sheet-object-1"]?.chart?.legend)
        .toMatchObject({ overlay: true, position: "top" });
      expect(layout.getAttribute("data-legend-overlay")).toBe("true");
      expect(
        within(container)
          .getByTestId("chart-legend-sheet-object-1")
          .getAttribute("data-overlay"),
      ).toBe("true");
      expect(Array.from(layout.children)).toEqual([
        within(container).getByTestId("chart-plot-layout-sheet-object-1"),
        within(container).getByTestId("chart-legend-sheet-object-1"),
      ]);
    });

    await user.selectOptions(
      within(panel).getByTestId("chart-editor-legend-position"),
      "left",
    );
    await waitFor(() => {
      expect(
        within(container)
          .getByTestId("chart-legend-sheet-object-1")
          .getAttribute("data-position"),
      ).toBe("left");
    });

    const typeSelect = within(panel).getByTestId("chart-editor-type-select");
    for (const type of ["bar", "line", "area", "pie", "doughnut", "scatter"]) {
      await user.selectOptions(typeSelect, type);
      await waitFor(() => {
        expect(
          within(container)
            .getByTestId("chart-render-sheet-object-1")
            .getAttribute("data-chart-kind"),
        ).toBe(type);
        expect(
          within(container)
            .getByTestId("chart-legend-sheet-object-1")
            .getAttribute("data-position"),
        ).toBe("left");
      });
    }
  });

  it("composes, formats, and positions chart data labels from the editor", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "Month");
      setCellInput(0, 1, "Sales");
      setCellInput(0, 2, "Cost");
      setCellInput(1, 0, "Jan");
      setCellInput(1, 1, "10");
      setCellInput(1, 2, "4");
      setCellInput(2, 0, "Feb");
      setCellInput(2, 1, "15");
      setCellInput(2, 2, "6");
      setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
    });

    await user.click(within(container).getByRole("button", { name: "Insert chart" }));
    const panel = await within(container).findByTestId("chart-editor-panel");
    await user.click(within(panel).getByTestId("chart-editor-data-labels-toggle"));
    await user.click(within(panel).getByText("Legend & labels"));
    await user.click(within(panel).getByTestId("chart-editor-label-category"));
    await user.click(within(panel).getByTestId("chart-editor-label-series"));
    await user.click(within(panel).getByTestId("chart-editor-label-legend-key"));
    await user.selectOptions(
      within(panel).getByTestId("chart-editor-label-position"),
      "insideEnd",
    );
    const separator = within(panel).getByTestId("chart-editor-label-separator");
    await user.clear(separator);
    await user.type(separator, "\\n");
    fireEvent.blur(separator);
    const numberFormat = within(panel).getByTestId("chart-editor-label-number-format");
    await user.type(numberFormat, "$0.0");
    fireEvent.blur(numberFormat);

    await waitFor(() => {
      expect(getSpreadsheetStoreDebugSnapshot().sheetObjects["sheet-object-1"]?.chart)
        .toMatchObject({
          dataLabelOptions: {
            numberFormat: "$0.0",
            position: "insideEnd",
            separator: "\n",
            showCategoryName: true,
            showLegendKey: true,
            showSeriesName: true,
          },
          dataLabels: true,
        });
      const label = within(container).getByTestId("chart-data-label-sheet-object-1-0-0");
      expect(label.getAttribute("data-label-text")).toBe("Sales\nJan\n$10.0");
      expect(label.getAttribute("data-position")).toBe("insideEnd");
      expect(label.style.transform).toBe("translate(-50%, 0)");
      expect(within(label).getByTestId("chart-data-label-sheet-object-1-0-0-legend-key"))
        .toBeTruthy();
    });

    await user.selectOptions(
      within(panel).getByTestId("chart-editor-type-select"),
      "pie",
    );
    await user.click(within(panel).getByTestId("chart-editor-label-value"));
    await user.click(within(panel).getByTestId("chart-editor-label-series"));
    await user.click(within(panel).getByTestId("chart-editor-label-percentage"));
    await user.selectOptions(
      within(panel).getByTestId("chart-editor-label-position"),
      "callout",
    );
    const pieSeparator = within(panel).getByTestId("chart-editor-label-separator");
    await user.clear(pieSeparator);
    await user.type(pieSeparator, " · ");
    fireEvent.blur(pieSeparator);
    const percentageFormat = within(panel).getByTestId("chart-editor-label-number-format");
    await user.clear(percentageFormat);
    await user.type(percentageFormat, "0.0%");
    fireEvent.blur(percentageFormat);

    await waitFor(() => {
      const label = within(container).getByTestId("chart-data-label-sheet-object-1-0-0");
      expect(label.getAttribute("data-label-text")).toBe("Jan · 40.0%");
      expect(label.getAttribute("data-position")).toBe("callout");
      expect(within(container).getByTestId("chart-data-label-leader-sheet-object-1-0-0"))
        .toBeTruthy();
      expect(
        getSpreadsheetStoreDebugSnapshot()
          .sheetObjects["sheet-object-1"]?.chart?.dataLabelOptions,
      ).toMatchObject({
        numberFormat: "0.0%",
        position: "callout",
        separator: " · ",
        showCategoryName: true,
        showLegendKey: true,
        showPercentage: true,
        showSeriesName: false,
        showValue: false,
      });
    });
  });

  it("edits durable chart sources and advanced chart options", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "Month");
      setCellInput(0, 1, "Cost");
      setCellInput(0, 2, "Revenue");
      setCellInput(1, 0, "Jan");
      setCellInput(1, 1, "4");
      setCellInput(1, 2, "10");
      setCellInput(2, 0, "Feb");
      setCellInput(2, 1, "6");
      setCellInput(2, 2, "15");
      setCellInput(1, 3, "100");
      setCellInput(2, 3, "250");
      setCellInput(1, 4, "5");
      setCellInput(2, 4, "8");
      setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
      expect(defineNamedRange("ChartData")).toBe(true);
      expect(createTableFromReference("A1:C3", true).ok).toBe(true);
      setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
    });

    await user.click(within(container).getByRole("button", { name: "Insert chart" }));
    const panel = await within(container).findByTestId("chart-editor-panel");
    const sourceKind = within(panel).getByTestId("chart-editor-source-kind-select");
    const table = Object.values(getSpreadsheetStoreDebugSnapshot().tables)[0]!;

    await user.selectOptions(sourceKind, "table");
    await waitFor(() => {
      expect(getSpreadsheetStoreDebugSnapshot().sheetObjects["sheet-object-1"]?.chart?.source)
        .toMatchObject({ kind: "table", tableId: table.id });
      expect(within(panel).getByTestId("chart-editor-source-table-select")).toBeTruthy();
    });

    await user.click(
      within(panel).getByTestId(`chart-editor-source-table-column-${table.columns[1]!.id}`),
    );
    await waitFor(() => {
      expect(getSpreadsheetStoreDebugSnapshot().sheetObjects["sheet-object-1"]?.chart?.source)
        .toMatchObject({
          columnIds: [table.columns[0]!.id, table.columns[2]!.id],
          kind: "table",
        });
    });

    await user.selectOptions(sourceKind, "namedRange");
    await waitFor(() => {
      expect(getSpreadsheetStoreDebugSnapshot().sheetObjects["sheet-object-1"]?.chart?.source)
        .toMatchObject({
          kind: "namedRange",
          name: "ChartData",
        });
    });

    await user.click(within(panel).getByTestId("chart-editor-series-toggle-0"));
    await user.selectOptions(within(panel).getByTestId("chart-editor-series-type-0"), "line");
    await user.selectOptions(within(panel).getByTestId("chart-editor-series-axis-0"), "secondary");
    const xValuesInput = within(panel).getByTestId("chart-editor-series-x-values-0");
    await user.type(xValuesInput, "D2:D3{Enter}");
    const bubbleSizesInput = within(panel).getByTestId("chart-editor-series-bubble-sizes-0");
    await user.type(bubbleSizesInput, "E2:E3{Enter}");

    await waitFor(() => {
      expect(getSpreadsheetStoreDebugSnapshot().sheetObjects["sheet-object-1"]?.chart?.series?.[0])
        .toMatchObject({
          axisGroup: "secondary",
          bubbleSizeSource: {
            range: { start: { row: 1, col: 4 }, end: { row: 2, col: 4 } },
          },
          chartType: "line",
          xValuesSource: {
            range: { start: { row: 1, col: 3 }, end: { row: 2, col: 3 } },
          },
        });
      expect(within(container).getByTestId("chart-render-sheet-object-1").getAttribute("data-chart-kind"))
        .toBe("combo");
      expect(within(container).getByTestId("chart-line-sheet-object-1-0").getAttribute("data-axis-group"))
        .toBe("secondary");
      expect(within(container).getByTestId("chart-bar-sheet-object-1-1-0").getAttribute("data-axis-group"))
        .toBe("primary");
      expect(within(container).getByTestId("chart-secondary-value-axis-sheet-object-1"))
        .toBeTruthy();
    });

    await user.click(within(panel).getByText("Axis options"));
    const minimumInput = within(panel).getByTestId("chart-editor-axis-minimum");
    await user.type(minimumInput, "0");
    fireEvent.blur(minimumInput);
    const maximumInput = within(panel).getByTestId("chart-editor-axis-maximum");
    await user.type(maximumInput, "20");
    fireEvent.blur(maximumInput);
    const secondaryMaximumInput = within(panel)
      .getByTestId("chart-editor-secondary-axis-maximum");
    await user.type(secondaryMaximumInput, "10");
    fireEvent.blur(secondaryMaximumInput);
    const secondaryMajorUnitInput = within(panel)
      .getByTestId("chart-editor-secondary-axis-major-unit");
    await user.type(secondaryMajorUnitInput, "5");
    fireEvent.blur(secondaryMajorUnitInput);
    const secondaryNumberFormat = within(panel)
      .getByTestId("chart-editor-secondary-axis-number-format");
    await user.type(secondaryNumberFormat, "0.0");
    fireEvent.blur(secondaryNumberFormat);
    await user.selectOptions(
      within(panel).getByTestId("chart-editor-secondary-axis-crossing-mode"),
      "maximum",
    );
    await user.click(
      within(panel).getByTestId("chart-editor-secondary-category-axis-toggle"),
    );
    const secondaryCategoryRotation = within(panel)
      .getByTestId("chart-editor-secondary-category-label-rotation");
    await user.type(secondaryCategoryRotation, "-45");
    fireEvent.blur(secondaryCategoryRotation);
    await user.click(
      within(panel).getByTestId("chart-editor-secondary-category-axis-reverse"),
    );

    await user.click(within(panel).getByText("Data & style"));
    await user.selectOptions(within(panel).getByTestId("chart-editor-blank-cell-mode"), "connect");
    await user.click(within(panel).getByTestId("chart-editor-include-hidden-rows"));
    await user.selectOptions(within(panel).getByTestId("chart-editor-palette"), "office");

    await waitFor(() => {
      expect(getSpreadsheetStoreDebugSnapshot().sheetObjects["sheet-object-1"]?.chart)
        .toMatchObject({
          axes: {
            primaryValue: { maximum: 20, minimum: 0 },
            secondaryCategory: {
              labelRotation: -45,
              position: "top",
              reverse: true,
            },
            secondaryValue: {
              crossesAt: "maximum",
              majorUnit: 5,
              maximum: 10,
              numberFormat: "0.0",
            },
          },
          dataOptions: {
            blankCellMode: "connect",
            includeHiddenRows: false,
          },
          style: {
            palette: ["#4472c4", "#ed7d31", "#a5a5a5", "#ffc000", "#5b9bd5", "#70ad47"],
          },
        });
      expect(
        within(container)
          .getByTestId("chart-secondary-value-label-sheet-object-1-2")
          .getAttribute("data-value"),
      ).toBe("10");
      expect(
        within(container)
          .getByTestId("chart-secondary-value-label-sheet-object-1-2")
          .textContent,
      ).toBe("10.0");
      expect(
        within(container)
          .getByTestId("chart-secondary-axis-crossing-sheet-object-1")
          .getAttribute("data-crossing-value"),
      ).toBe("10");
      expect(
        within(container)
          .getByTestId("chart-secondary-category-axis-sheet-object-1")
          .getAttribute("data-axis-position"),
      ).toBe("top");
      expect(
        within(container)
          .getByTestId("chart-secondary-category-sheet-object-1-0")
          .getAttribute("data-x-ratio"),
      ).toBe("0.75");
      expect(
        within(container).getByTestId("chart-point-sheet-object-1-0-0").style.left,
      ).toBe("75%");
    });

    await user.selectOptions(
      within(panel).getByTestId("chart-editor-series-type-0"),
      "scatter",
    );
    const secondaryXMinimum = await within(panel)
      .findByTestId("chart-editor-secondary-x-axis-minimum");
    await user.type(secondaryXMinimum, "100");
    fireEvent.blur(secondaryXMinimum);
    const secondaryXMaximum = within(panel)
      .getByTestId("chart-editor-secondary-x-axis-maximum");
    await user.type(secondaryXMaximum, "300");
    fireEvent.blur(secondaryXMaximum);
    const secondaryXMajorUnit = within(panel)
      .getByTestId("chart-editor-secondary-x-axis-major-unit");
    await user.type(secondaryXMajorUnit, "100");
    fireEvent.blur(secondaryXMajorUnit);

    await waitFor(() => {
      const scatterComboChart =
        getSpreadsheetStoreDebugSnapshot().sheetObjects["sheet-object-1"]?.chart;
      expect(scatterComboChart?.axes).toMatchObject({
        secondaryCategory: {
          majorUnit: 100,
          maximum: 300,
          minimum: 100,
        },
      });
      expect(scatterComboChart?.series?.[0]).toMatchObject({
        axisGroup: "secondary",
        chartType: "scatter",
      });
      expect(
        within(container)
          .getByTestId("chart-render-sheet-object-1")
          .getAttribute("data-has-secondary-x-axis"),
      ).toBe("true");
      expect(
        within(container)
          .getByTestId("chart-scatter-sheet-object-1-0")
          .getAttribute("data-axis-group"),
      ).toBe("secondary");
      expect(
        within(container)
          .getByTestId("chart-point-sheet-object-1-0-1")
          .getAttribute("data-x-value"),
      ).toBe("250");
      expect(
        within(container)
          .getByTestId("chart-secondary-x-value-label-sheet-object-1-2")
          .getAttribute("data-value"),
      ).toBe("300");
      expect(
        within(container).queryByTestId("chart-secondary-category-axis-sheet-object-1"),
      ).toBeNull();
    });

    await user.selectOptions(
      within(panel).getByTestId("chart-editor-series-type-0"),
      "line",
    );
    await user.selectOptions(
      within(panel).getByTestId("chart-editor-type-select"),
      "bar",
    );

    await waitFor(() => {
      const horizontalComboChart =
        getSpreadsheetStoreDebugSnapshot().sheetObjects["sheet-object-1"]?.chart;
      expect(horizontalComboChart?.type).toBe("bar");
      expect(horizontalComboChart?.series?.[0]).toMatchObject({
        axisGroup: "secondary",
        chartType: "line",
      });
      const horizontalCombo = within(container).getByTestId("chart-render-sheet-object-1");
      expect(horizontalCombo.getAttribute("data-chart-kind")).toBe("combo");
      expect(horizontalCombo.getAttribute("data-chart-base-kind")).toBe("bar");
      expect(horizontalCombo.getAttribute("data-combo-orientation")).toBe("horizontal");
      expect(
        within(container)
          .getByTestId("chart-line-sheet-object-1-0")
          .getAttribute("data-axis-group"),
      ).toBe("secondary");
      expect(
        within(container)
          .getByTestId("chart-bar-sheet-object-1-1-0")
          .getAttribute("data-axis-group"),
      ).toBe("primary");
      expect(
        within(container)
          .getByTestId("chart-category-axis-sheet-object-1")
          .getAttribute("data-axis-position"),
      ).toBe("left");
      expect(
        within(container)
          .getByTestId("chart-secondary-category-axis-sheet-object-1")
          .getAttribute("data-axis-position"),
      ).toBe("right");
      expect(
        within(container)
          .getByTestId("chart-secondary-value-axis-sheet-object-1")
          .getAttribute("data-axis-position"),
      ).toBe("top");
      expect(
        within(container).getByTestId("chart-point-sheet-object-1-0-0").style.left,
      ).toBe("40%");
      expect(
        within(container).getByTestId("chart-point-sheet-object-1-0-0").style.top,
      ).toBe("75%");
      expect(
        within(panel)
          .getByTestId("chart-editor-series-type-0")
          .querySelector('option[value="scatter"]'),
      ).toBeNull();
    });
  });

  it("renders formatted logarithmic axes and explicit crossing values", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "X");
      setCellInput(0, 1, "Y");
      setCellInput(1, 0, "1");
      setCellInput(1, 1, "2");
      setCellInput(2, 0, "10");
      setCellInput(2, 1, "5");
      setCellInput(3, 0, "1000");
      setCellInput(3, 1, "8");
      setSelection({ row: 0, col: 0 }, { row: 3, col: 1 });
    });

    await user.click(within(container).getByRole("button", { name: "Insert chart" }));
    const panel = await within(container).findByTestId("chart-editor-panel");
    await user.click(within(panel).getByText("Axis options"));

    const minimum = within(panel).getByTestId("chart-editor-axis-minimum");
    await user.type(minimum, "1");
    fireEvent.blur(minimum);
    const maximum = within(panel).getByTestId("chart-editor-axis-maximum");
    await user.type(maximum, "1000");
    fireEvent.blur(maximum);
    const numberFormat = within(panel).getByTestId("chart-editor-axis-number-format");
    await user.type(numberFormat, "$0.0");
    fireEvent.blur(numberFormat);
    await user.click(within(panel).getByTestId("chart-editor-axis-logarithmic"));
    const logBase = await within(panel).findByTestId("chart-editor-axis-log-base");
    await user.type(logBase, "10");
    fireEvent.blur(logBase);
    await user.selectOptions(
      within(panel).getByTestId("chart-editor-axis-crossing-mode"),
      "custom",
    );
    const crossingValue = await within(panel)
      .findByTestId("chart-editor-axis-crossing-value");
    await user.clear(crossingValue);
    await user.type(crossingValue, "10");
    fireEvent.blur(crossingValue);

    await waitFor(() => {
      expect(getSpreadsheetStoreDebugSnapshot().sheetObjects["sheet-object-1"]?.chart?.axes)
        .toMatchObject({
          primaryValue: {
            crossesAt: 10,
            logarithmic: true,
            logBase: 10,
            maximum: 1000,
            minimum: 1,
            numberFormat: "$0.0",
          },
        });
      expect(
        within(container).getByTestId("chart-value-label-sheet-object-1-0").textContent,
      ).toBe("$1.0");
      const crossing = within(container).getByTestId("chart-axis-crossing-sheet-object-1");
      expect(crossing.getAttribute("data-axis-scale")).toBe("logarithmic");
      expect(crossing.getAttribute("data-crossing-value")).toBe("10");
      expect(
        within(container)
          .getByTestId("chart-bar-sheet-object-1-0-0")
          .getAttribute("data-direction"),
      ).toBe("negative");
    });

    await user.selectOptions(
      within(panel).getByTestId("chart-editor-type-select"),
      "scatter",
    );
    const xMinimum = await within(panel).findByTestId("chart-editor-primary-x-axis-minimum");
    await user.type(xMinimum, "1");
    fireEvent.blur(xMinimum);
    const xMaximum = within(panel).getByTestId("chart-editor-primary-x-axis-maximum");
    await user.type(xMaximum, "1000");
    fireEvent.blur(xMaximum);
    const xNumberFormat = within(panel)
      .getByTestId("chart-editor-primary-x-axis-number-format");
    await user.type(xNumberFormat, "0.0");
    fireEvent.blur(xNumberFormat);
    await user.click(
      within(panel).getByTestId("chart-editor-primary-x-axis-logarithmic"),
    );
    await user.selectOptions(
      within(panel).getByTestId("chart-editor-primary-x-axis-crossing-mode"),
      "custom",
    );
    const xCrossingValue = await within(panel)
      .findByTestId("chart-editor-primary-x-axis-crossing-value");
    await user.clear(xCrossingValue);
    await user.type(xCrossingValue, "10");
    fireEvent.blur(xCrossingValue);

    await waitFor(() => {
      expect(getSpreadsheetStoreDebugSnapshot().sheetObjects["sheet-object-1"]?.chart?.axes)
        .toMatchObject({
          primaryCategory: {
            crossesAt: 10,
            logarithmic: true,
            maximum: 1000,
            minimum: 1,
            numberFormat: "0.0",
          },
        });
      expect(
        within(container).getByTestId("chart-category-label-sheet-object-1-0").textContent,
      ).toBe("1.0");
      const xCrossing = within(container)
        .getByTestId("chart-x-axis-crossing-sheet-object-1");
      expect(xCrossing.getAttribute("data-axis-scale")).toBe("logarithmic");
      expect(xCrossing.getAttribute("data-crossing-value")).toBe("10");
      expect(
        within(container)
          .getByTestId("chart-point-sheet-object-1-0-1")
          .getAttribute("data-x-value"),
      ).toBe("10");
      expect(
        Number.parseFloat(
          within(container)
            .getByTestId("chart-point-sheet-object-1-0-1")
            .style.left,
        ) / 100,
      ).toBeCloseTo(1 / 3);
    });
  });

  it("accepts series value ranges longer than the category count and hints about the mismatch", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "Month");
      setCellInput(0, 1, "Revenue");
      setCellInput(1, 0, "Jan");
      setCellInput(1, 1, "10");
      setCellInput(2, 0, "Feb");
      setCellInput(2, 1, "15");
      setCellInput(1, 4, "12");
      setCellInput(2, 4, "18");
      setCellInput(3, 4, "25");
      setSelection({ row: 0, col: 0 }, { row: 2, col: 1 });
    });

    await user.click(within(container).getByRole("button", { name: "Insert chart" }));
    const panel = await within(container).findByTestId("chart-editor-panel");

    await user.click(within(panel).getByTestId("chart-editor-series-add"));
    const valuesInput = within(panel).getByTestId("chart-editor-series-values-new");
    await user.click(valuesInput);
    await user.type(valuesInput, "E2:E4{Enter}");

    await waitFor(() => {
      const chart = getSpreadsheetStoreDebugSnapshot().sheetObjects["sheet-object-1"]?.chart;
      expect(chart?.series?.[1]).toMatchObject({
        valuesSource: {
          range: { start: { row: 1, col: 4 }, end: { row: 3, col: 4 } },
          sheetId: "sheet_1",
        },
      });
      // Only the first two values plot against the two categories.
      expect(within(container).getByTestId("chart-bar-sheet-object-1-1-1").getAttribute("data-value"))
        .toBe("18");
      expect(within(container).queryByTestId("chart-bar-sheet-object-1-1-2")).toBeNull();
      // The expanded series row explains the count mismatch without blocking.
      expect(within(panel).getByText("This range has 3 cells — the chart plots 2 points."))
        .toBeTruthy();
    });
  });

  it("adds an independent chart series with a live name-cell reference", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "Month");
      setCellInput(0, 1, "Revenue");
      setCellInput(0, 2, "Cost");
      setCellInput(1, 0, "Jan");
      setCellInput(1, 1, "10");
      setCellInput(1, 2, "4");
      setCellInput(2, 0, "Feb");
      setCellInput(2, 1, "15");
      setCellInput(2, 2, "6");
      setCellInput(0, 4, "Forecast");
      setCellInput(1, 4, "12");
      setCellInput(2, 4, "18");
      setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
    });

    await user.click(within(container).getByRole("button", { name: "Insert chart" }));
    const panel = await within(container).findByTestId("chart-editor-panel");

    // Adding a series immediately arms values picking for the pending series.
    await user.click(within(panel).getByTestId("chart-editor-series-add"));
    expect(within(panel).getByTestId("chart-editor-series-row-new")).toBeTruthy();
    act(() => {
      setSelection({ row: 1, col: 4 }, { row: 2, col: 4 });
    });
    await waitFor(() => {
      expect((within(panel).getByTestId("chart-editor-series-values-new") as HTMLInputElement).value)
        .toBe("E2:E3");
    });
    fireEvent.mouseUp(document.body);
    await user.click(within(panel).getByTestId("chart-editor-series-values-new-done"));

    await waitFor(() => {
      const chart = getSpreadsheetStoreDebugSnapshot().sheetObjects["sheet-object-1"]?.chart;
      expect(chart?.series).toEqual([
        { color: "#4285f4", sourceIndex: 0 },
        { color: "#34a853", sourceIndex: 1 },
        {
          color: "#fbbc04",
          name: "Series 3",
          valuesSource: {
            range: { start: { row: 1, col: 4 }, end: { row: 2, col: 4 } },
            sheetId: "sheet_1",
          },
        },
      ]);
      expect(within(panel).queryByTestId("chart-editor-series-row-new")).toBeNull();
      expect(within(container).getByTestId("chart-bar-sheet-object-1-2-1").getAttribute("data-value"))
        .toBe("18");
    });

    // Linking the series name to a cell replaces the typed name.
    await user.click(within(panel).getByTestId("chart-editor-series-name-pick-2"));
    act(() => {
      setSelection({ row: 0, col: 4 }, { row: 0, col: 4 });
    });
    fireEvent.mouseUp(document.body);
    await user.click(within(panel).getByTestId("chart-editor-series-name-2-done"));

    await waitFor(() => {
      const chart = getSpreadsheetStoreDebugSnapshot().sheetObjects["sheet-object-1"]?.chart;
      expect(chart?.series?.[2]).toEqual({
        color: "#fbbc04",
        nameSource: { cell: { row: 0, col: 4 }, sheetId: "sheet_1" },
        valuesSource: {
          range: { start: { row: 1, col: 4 }, end: { row: 2, col: 4 } },
          sheetId: "sheet_1",
        },
      });
      expect(within(panel).getByTestId("chart-editor-series-row-2").textContent)
        .toContain("Forecast");
    });

    act(() => {
      setCellInput(0, 4, "Plan");
      setCellInput(2, 4, "20");
    });
    await waitFor(() => {
      expect(within(panel).getByTestId("chart-editor-series-row-2").textContent)
        .toContain("Plan");
      expect(within(container).getByTestId("chart-bar-sheet-object-1-2-1").getAttribute("data-value"))
        .toBe("20");
    });
  });

  it("localizes color picker content with the display language", async () => {
    resetSpreadsheetStore({ persistence: null, rows: 20, cols: 10, displayLanguage: "fr" });
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "Bonjour");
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
      expect(getSpreadsheetStoreDebugSnapshot().customColors).toEqual(["#123456"]);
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
      setCellInput(0, 0, "1000.12");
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
      const sheet = getActiveSheet();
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
      setCellInput(0, 0, "1000.12");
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
      const sheet = getActiveSheet();
      expect(sheet.cells["0,0"]?.input).toBe("");
      expect(sheet.cells["0,0"]?.format).toBeUndefined();
      expect(sheet.conditionalFormats ?? []).toEqual([]);
      expect(getCellBorderStyle(sheet.borderEdges, 0, 0, "top")).toBeUndefined();
    });
  });

  it("renders selection shading separately from baseline grid strokes", async () => {
    const { container } = render(<Spreadsheet />);
    const canvas = getGridCanvas(container);

    act(() => {
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
    });

    await waitFor(() => {
      const gridStrokeIndex = findLastCanvasFillRectIndex(canvas, "#e5e7eb");

      expect(getSelectionCanvasFillRects(container).some((operation) =>
        operation.fillStyle === "#e8f0fe"
      )).toBe(true);
      expect(gridStrokeIndex).toBeGreaterThanOrEqual(0);
    });
  });

  it("renders formatted cell fills above baseline grid strokes", async () => {
    const { container } = render(<Spreadsheet />);
    const canvas = getGridCanvas(container);

    act(() => {
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
      formatSelectedCells({ bgColor: "#ff00ff" });
      setSelection({ row: 0, col: 1 }, { row: 0, col: 1 });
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
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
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
      setCellInput(0, 0, "hello world");
      setColumnWidth(0, 72);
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
      expect(getActiveSheet().cells["0,0"]?.format?.wrapStyle).toBe("wrap");
    });

    await user.click(wrapButton);
    await user.click(within(container).getByRole("menuitemradio", { name: "Clip" }));
    expect(getActiveSheet().cells["0,0"]?.format?.wrapStyle).toBe("clip");
  });

  it("auto-expands the row immediately when switching a long cell to wrap", async () => {
    render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "hello world");
      setColumnWidth(0, 72);
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });

    expect(getActiveSheet().rowHeights[0]).toBeUndefined();

    act(() => {
      formatSelectedCells({ wrapStyle: "wrap" });
    });

    await waitFor(() => {
      expect(getActiveSheet().rowHeights[0]).toBe(52);
    });
  });

  it("recomputes wrapped row height when the column width changes", async () => {
    render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "hello world");
      setColumnWidth(0, 48);
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
      formatSelectedCells({ wrapStyle: "wrap" });
    });

    await waitFor(() => {
      expect(getActiveSheet().rowHeights[0]).toBe(72);
    });

    act(() => {
      setColumnWidth(0, 72);
    });

    await waitFor(() => {
      expect(getActiveSheet().rowHeights[0]).toBe(52);
    });
  });

  it("recomputes wrapped row height when the font size changes", async () => {
    render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "hello world");
      setColumnWidth(0, 72);
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
      formatSelectedCells({ wrapStyle: "wrap" });
    });

    await waitFor(() => {
      expect(getActiveSheet().rowHeights[0]).toBe(52);
    });

    act(() => {
      formatSelectedCells({ fontSize: 18 });
    });

    await waitFor(() => {
      expect(getActiveSheet().rowHeights[0]).toBe(68);
    });
  });

  it("recomputes row height for larger single-line font sizes", async () => {
    render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "Hello");
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });

    expect(getActiveSheet().rowHeights[0]).toBeUndefined();

    act(() => {
      formatSelectedCells({ fontSize: 24 });
    });

    await waitFor(() => {
      expect(getActiveSheet().rowHeights[0]).toBe(41);
    });
  });

  it("matches in-cell editor text metrics to the rendered cell text", () => {
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "Hello");
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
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
      setCellInput(0, 0, "hello world again");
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
      setCellInput(0, 0, "salut");
      setRowHeight(0, 60);
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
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
      setCellInput(0, 0, "salut");
      setRowHeight(0, 60);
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
      setColumnWidth(0, 72);
      formatSelectedCells({ wrapStyle: "wrap" });
    });

    (grid as HTMLDivElement).focus();
    await user.keyboard("hello world");
    await user.keyboard("{Enter}");

    await waitFor(() => {
      expect(getActiveSheet().rowHeights[0]).toBe(52);
    });
  });

  it("centers single-line canvas text vertically within the cell line box", async () => {
    const { container } = render(<Spreadsheet />);
    const canvas = getGridCanvas(container);

    act(() => {
      setCellInput(0, 0, "Hello");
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
      setCellInput(0, 0, "Hello");
      setCellInput(0, 1, "yyy");
    });

    await waitFor(() => {
      const hello = findLastCanvasTextOperation(canvas, "Hello");
      const yyy = findLastCanvasTextOperation(canvas, "yyy");
      expect(hello).toBeDefined();
      expect(yyy).toBeDefined();
      expect(hello?.y).toBe(yyy?.y);
    });
  });

  it("imports CSV files through the toolbar and reports invalid delimited text", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const input = within(container).getByTestId("delimited-text-file-input") as HTMLInputElement;
    const extraRows = Array.from({ length: 18 }, (_, rowOffset) =>
      Array.from({ length: 11 }, (_, colOffset) => `R${rowOffset + 4}C${colOffset + 1}`).join(",")
    ).join("\n");
    const csvFile = new File([
      `Name,Note\n\"Ada\",\"hello, \"\"world\"\"\"\nLinus,\"line 1\nline 2\"\n${extraRows}`,
    ], "sales.csv", { type: "text/csv" });

    await user.click(within(container).getByRole("button", { name: "CSV/TSV import/export" }));
    expect(within(container).getByRole("menu", { name: "CSV/TSV options" })).toBeDefined();
    await user.click(within(container).getByRole("menuitem", { name: "Import CSV/TSV" }));
    expect(within(container).queryByTestId("delimited-text-menu")).toBeNull();

    fireEvent.change(input, { target: { files: [csvFile] } });

    await waitFor(() => {
      const state = getSpreadsheetStoreDebugSnapshot();
      expect(state.sheets[state.activeSheetId]?.name).toBe("sales");
      expect(getCellData(state.activeSheetId, 0, 0)?.input).toBe("Name");
      expect(getCellData(state.activeSheetId, 1, 1)?.input).toBe("hello, \"world\"");
      expect(getCellData(state.activeSheetId, 2, 1)?.input).toBe("line 1\nline 2");
      expect(state.config).toEqual({ rows: 21, cols: 11 });
      expect(getCellData(state.activeSheetId, 20, 10)?.input).toBe("R21C11");
    });

    const invalidFile = new File(["\"unterminated"], "broken.csv", { type: "text/csv" });
    fireEvent.change(input, { target: { files: [invalidFile] } });

    await waitFor(() => {
      expect(within(container).getByTestId("delimited-text-import-error").textContent)
        .toBe("Invalid delimited text.");
    });
  });

  it("exports the active sheet as CSV or TSV downloads using displayed values", async () => {
    const objectUrls = new Map<string, Blob>();
    const originalCreateObjectUrl = URL.createObjectURL;
    const originalRevokeObjectUrl = URL.revokeObjectURL;
    const createObjectURL = vi.fn((blob: Blob) => {
      const url = `blob:test-${objectUrls.size}`;
      objectUrls.set(url, blob);
      return url;
    });
    const revokeObjectURL = vi.fn();
    Object.defineProperty(URL, "createObjectURL", {
      configurable: true,
      value: createObjectURL,
    });
    Object.defineProperty(URL, "revokeObjectURL", {
      configurable: true,
      value: revokeObjectURL,
    });
    const clickedDownloads: Array<{ download: string; href: string }> = [];
    vi.spyOn(HTMLAnchorElement.prototype, "click").mockImplementation(function click(
      this: HTMLAnchorElement,
    ) {
      clickedDownloads.push({
        download: this.download,
        href: this.href,
      });
    });

    try {
      const user = userEvent.setup();
      const { container } = render(<Spreadsheet />);

      act(() => {
        setCellInput(0, 0, "10");
        setCellInput(0, 1, "=A1*2");
        setCellInput(1, 0, "hello, \"world\"");
      });

      await user.click(within(container).getByRole("button", { name: "CSV/TSV import/export" }));
      await user.click(within(container).getByRole("menuitem", { name: "Export CSV" }));
      await user.click(within(container).getByRole("button", { name: "CSV/TSV import/export" }));
      await user.click(within(container).getByRole("menuitem", { name: "Export TSV" }));

      expect(clickedDownloads).toEqual([
        { download: "Sheet1.csv", href: "blob:test-0" },
        { download: "Sheet1.tsv", href: "blob:test-1" },
      ]);
      const csvBlob = objectUrls.get("blob:test-0");
      const tsvBlob = objectUrls.get("blob:test-1");
      expect(csvBlob).toBeInstanceOf(Blob);
      expect(tsvBlob).toBeInstanceOf(Blob);
      await expect(csvBlob!.text()).resolves.toBe(
        "10,20\n\"hello, \"\"world\"\"\",",
      );
      await expect(tsvBlob!.text()).resolves.toBe(
        "10\t20\n\"hello, \"\"world\"\"\"\t",
      );
      expect(revokeObjectURL).toHaveBeenCalledWith("blob:test-0");
      expect(revokeObjectURL).toHaveBeenCalledWith("blob:test-1");
    } finally {
      Object.defineProperty(URL, "createObjectURL", {
        configurable: true,
        value: originalCreateObjectUrl,
      });
      Object.defineProperty(URL, "revokeObjectURL", {
        configurable: true,
        value: originalRevokeObjectUrl,
      });
    }
  });

  it("downloads, creates, and reopens native workbooks without persisting display language", async () => {
    const objectUrls = new Map<string, Blob>();
    const originalCreateObjectUrl = URL.createObjectURL;
    const originalRevokeObjectUrl = URL.revokeObjectURL;
    Object.defineProperty(URL, "createObjectURL", {
      configurable: true,
      value: vi.fn((blob: Blob) => {
        const url = `blob:native-${objectUrls.size}`;
        objectUrls.set(url, blob);
        return url;
      }),
    });
    Object.defineProperty(URL, "revokeObjectURL", {
      configurable: true,
      value: vi.fn(),
    });
    const clickedDownloads: Array<{ download: string; href: string }> = [];
    vi.spyOn(HTMLAnchorElement.prototype, "click").mockImplementation(function click(
      this: HTMLAnchorElement,
    ) {
      clickedDownloads.push({ download: this.download, href: this.href });
    });

    try {
      const user = userEvent.setup();
      const { container } = render(<Spreadsheet />);
      const input = within(container).getByTestId("native-workbook-file-input") as HTMLInputElement;

      act(() => {
        setCellInput(0, 0, "Native value");
        setCellInput(0, 1, "=1+2");
      });
      await user.click(within(container).getByRole("menuitem", { name: "File" }));
      await user.click(within(container).getByRole("menuitem", { name: /^Save a Copy/ }));

      expect(clickedDownloads).toEqual([
        { download: "Untitled spreadsheet.msheet", href: "blob:native-0" },
      ]);
      const exportedText = await objectUrls.get("blob:native-0")!.text();
      const exported = parseNativeWorkbook(exportedText);
      const exportedSheetId = exported.state.sheetOrder[0]!;
      expect(exported.state.sheets[exportedSheetId]!.cells["0,0"]?.input).toBe("Native value");

      await user.click(within(container).getByRole("menuitem", { name: "File" }));
      await user.click(within(container).getByRole("menuitem", { name: /^New workbook/ }));
      expect(getCellData(getSpreadsheetStoreDebugSnapshot().activeSheetId, 0, 0)).toBeUndefined();
      expect(within(container).getByTestId("workbook-name").textContent).toBe("Untitled spreadsheet");

      act(() => setDisplayLanguage("fr"));
      fireEvent.change(input, {
        target: {
          files: [new File([exportedText], "Quarterly plan.msheet", {
            type: "application/vnd.msheet+json",
          })],
        },
      });

      await waitFor(() => {
        const snapshot = getSpreadsheetStoreDebugSnapshot();
        expect(getCellData(snapshot.activeSheetId, 0, 0)?.input).toBe("Native value");
        expect(snapshot.displayLanguage).toBe("fr");
        expect(within(container).getByTestId("workbook-name").textContent).toBe("Quarterly plan");
      });
      expect(localStorage.getItem("msheet-workbook-file-name")).toBe("Quarterly plan.msheet");
      const recovery = JSON.parse(localStorage.getItem("msheet-data") ?? "null") as PersistedState;
      expect(recovery.sheets[recovery.sheetOrder[0]!]!.cells["0,0"]?.input).toBe("Native value");
      expect(JSON.stringify(recovery)).not.toContain("displayLanguage");
    } finally {
      Object.defineProperty(URL, "createObjectURL", {
        configurable: true,
        value: originalCreateObjectUrl,
      });
      Object.defineProperty(URL, "revokeObjectURL", {
        configurable: true,
        value: originalRevokeObjectUrl,
      });
    }
  });

  it("keeps the current workbook and identity when a native file is malformed", async () => {
    const { container } = render(<Spreadsheet />);
    const input = within(container).getByTestId("native-workbook-file-input") as HTMLInputElement;
    act(() => setCellInput(0, 0, "Keep me"));
    const runtimeId = getSpreadsheetRuntime().id;

    fireEvent.change(input, {
      target: {
        files: [new File(["{"], "broken.msheet", { type: "application/vnd.msheet+json" })],
      },
    });

    await waitFor(() => {
      expect(within(container).getByText(
        "Could not open workbook: The file is not valid JSON.",
      )).toBeTruthy();
    });
    expect(getSpreadsheetRuntime().id).toBe(runtimeId);
    expect(getCellData(getSpreadsheetStoreDebugSnapshot().activeSheetId, 0, 0)?.input).toBe("Keep me");
    expect(localStorage.getItem("msheet-workbook-file-name")).toBeNull();
  });

  it("downloads and safely reopens the XLSX workbook-semantics baseline", async () => {
    const objectUrls = new Map<string, Blob>();
    const originalCreateObjectUrl = URL.createObjectURL;
    const originalRevokeObjectUrl = URL.revokeObjectURL;
    Object.defineProperty(URL, "createObjectURL", {
      configurable: true,
      value: vi.fn((blob: Blob) => {
        const url = `blob:xlsx-${objectUrls.size}`;
        objectUrls.set(url, blob);
        return url;
      }),
    });
    Object.defineProperty(URL, "revokeObjectURL", {
      configurable: true,
      value: vi.fn(),
    });
    const clickedDownloads: Array<{ download: string; href: string }> = [];
    vi.spyOn(HTMLAnchorElement.prototype, "click").mockImplementation(function click(
      this: HTMLAnchorElement,
    ) {
      clickedDownloads.push({ download: this.download, href: this.href });
    });

    try {
      const user = userEvent.setup();
      const { container } = render(<Spreadsheet />);
      const input = within(container).getByTestId("native-workbook-file-input") as HTMLInputElement;
      act(() => {
        setCellInput(0, 0, "XLSX value");
        setCellInput(0, 1, "=1+2");
        setCellInput(1, 0, "Keep");
        setCellInput(2, 0, "Drop");
        const { engine, session } = getSpreadsheetRuntime();
        const sheetId = session.getState().activeSheetId;
        engine.setSheetTabColor(sheetId, "#7c3aed");
        engine.defineNamedRange("ExportedName", {
          sheetId,
          start: { row: 0, col: 0 },
          end: { row: 0, col: 1 },
        });
        engine.formatCells(
          sheetId,
          [{ row: 0, col: 0 }],
          { wrapStyle: "clip" },
        );
        engine.applyRangeFilter(sheetId, {
          topLeft: { row: 0, col: 0 },
          bottomRight: { row: 2, col: 1 },
        }, { 0: { type: "equals", value: "Keep" } });
        engine.groupRows(sheetId, 3, 2);
        engine.groupColumns(sheetId, 2, 2);
        engine.setOutlineGroupCollapsed(
          sheetId,
          "row",
          engine.getOutlineGroups(sheetId, "row")[0]!.id,
          true,
        );
      });

      const downloadMenu = openAppSubmenu(container, "File", "Download");
      await user.click(within(downloadMenu).getByRole("menuitem", { name: "Download as XLSX" }));
      await waitFor(() => expect(clickedDownloads).toEqual([
        { download: "Untitled spreadsheet.xlsx", href: "blob:xlsx-0" },
      ]));
      await waitFor(() => {
        expect(within(container).getByText(
          "Downloaded Untitled spreadsheet.xlsx (1 compatibility warning(s))",
        )).toBeTruthy();
      });
      const warningDetails = within(container).getByTestId("xlsx-warning-details");
      await user.click(within(warningDetails).getByText("Compatibility details (1)"));
      expect(within(warningDetails).getByText(
        "Sheet1: Clip text behavior is exported as ordinary unwrapped text.",
      )).toBeTruthy();

      const exportedBlob = objectUrls.get("blob:xlsx-0")!;
      expect(exportedBlob.type).toBe(
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
      const parsed = await parseXlsxWorkbook(await exportedBlob.arrayBuffer());
      const exportedSheetId = parsed.state.sheetOrder[0]!;
      expect(parsed.state.sheets[exportedSheetId]!.cells["0,0"]?.input).toBe("XLSX value");
      expect(parsed.state.namedRanges?.EXPORTEDNAME).toMatchObject({
        name: "ExportedName",
        sheetId: exportedSheetId,
      });
      expect(parsed.state.sheets[exportedSheetId]!.filters).toMatchObject({
        criteria: { 0: { type: "equals", value: "Keep" } },
      });
      expect(parsed.state.sheets[exportedSheetId]!.rowGroups).toMatchObject([
        { start: 3, end: 4, collapsed: true },
      ]);
      expect(parsed.state.sheets[exportedSheetId]!.columnGroups).toMatchObject([
        { start: 2, end: 3, collapsed: false },
      ]);
      expect(parsed.state.sheets[exportedSheetId]!.tabColor).toBe("#7c3aed");

      await user.click(within(container).getByRole("menuitem", { name: "File" }));
      await user.click(within(container).getByRole("menuitem", { name: /^New workbook/ }));
      fireEvent.change(input, {
        target: {
          files: [new File([exportedBlob], "Quarterly plan.xlsx", {
            type: exportedBlob.type,
          })],
        },
      });

      await waitFor(() => {
        const snapshot = getSpreadsheetStoreDebugSnapshot();
        expect(getCellData(snapshot.activeSheetId, 0, 0)?.input).toBe("XLSX value");
        expect(getCellData(snapshot.activeSheetId, 0, 1)?.input).toBe("=1+2");
        expect(snapshot.sheets[snapshot.activeSheetId]!.filters).toMatchObject({
          criteria: { 0: { type: "equals", value: "Keep" } },
        });
        expect(snapshot.sheets[snapshot.activeSheetId]!.rowGroups).toMatchObject([
          { start: 3, end: 4, collapsed: true },
        ]);
        expect(snapshot.sheets[snapshot.activeSheetId]!.tabColor).toBe("#7c3aed");
        expect(within(container).getByTestId("workbook-name").textContent).toBe("Quarterly plan");
      });
      expect(localStorage.getItem("msheet-workbook-file-name")).toBe("Quarterly plan.xlsx");
    } finally {
      Object.defineProperty(URL, "createObjectURL", {
        configurable: true,
        value: originalCreateObjectUrl,
      });
      Object.defineProperty(URL, "revokeObjectURL", {
        configurable: true,
        value: originalRevokeObjectUrl,
      });
    }
  });

  it("keeps the current workbook when an XLSX file is malformed", async () => {
    const { container } = render(<Spreadsheet />);
    const input = within(container).getByTestId("native-workbook-file-input") as HTMLInputElement;
    act(() => setCellInput(0, 0, "Keep XLSX state"));
    const runtimeId = getSpreadsheetRuntime().id;

    fireEvent.change(input, {
      target: {
        files: [new File(["not a workbook"], "broken.xlsx", {
          type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        })],
      },
    });

    await waitFor(() => {
      expect(within(container).getByText(
        "Could not open XLSX workbook: The file is not a valid XLSX workbook.",
      )).toBeTruthy();
    });
    expect(getSpreadsheetRuntime().id).toBe(runtimeId);
    expect(getCellData(getSpreadsheetStoreDebugSnapshot().activeSheetId, 0, 0)?.input)
      .toBe("Keep XLSX state");
  });

  it("contains print-preview focus and restores the grid for File > Print and Ctrl+P", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    await user.click(within(container).getByRole("menuitem", { name: "File" }));
    await user.click(within(container).getByRole("menuitem", { name: /^Print/ }));
    const dialog = within(container).getByRole("dialog", { name: "Print preview" });
    const closeButton = within(dialog).getByRole("button", { name: "Close print preview" });
    await waitFor(() => expect(document.activeElement).toBe(closeButton));

    const focusable = Array.from(dialog.querySelectorAll<HTMLElement>([
      "button:not([disabled])",
      "input:not([disabled])",
      "select:not([disabled])",
      "textarea:not([disabled])",
    ].join(",")));
    const lastControl = focusable[focusable.length - 1]!;
    lastControl.focus();
    await user.tab();
    expect(document.activeElement).toBe(closeButton);
    await user.tab({ shift: true });
    expect(document.activeElement).toBe(lastControl);

    await user.keyboard("{Escape}");
    await waitFor(() => {
      expect(within(container).queryByRole("dialog", { name: "Print preview" })).toBeNull();
      expect(document.activeElement).toBe(within(container).getByTestId("grid-root"));
    });

    fireEvent.keyDown(document, { key: "p", ctrlKey: true });
    const reopened = within(container).getByRole("dialog", { name: "Print preview" });
    await waitFor(() => {
      expect(document.activeElement).toBe(
        within(reopened).getByRole("button", { name: "Close print preview" }),
      );
    });
  });

  it("keeps print preview usable without treating frozen panes as repeating titles", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "Frozen header");
      setCellInput(1, 1, "Printable body");
      setSelection({ row: 1, col: 1 }, { row: 1, col: 1 });
      dispatchToolbarFreezePaneCommand({ kind: "freezePanesAtActiveCell" });
    });

    const { engine, session } = getSpreadsheetRuntime();
    expect(engine.getState().sheets[session.getState().activeSheetId]).toMatchObject({
      frozenRows: 1,
      frozenColumns: 1,
    });

    fireEvent.keyDown(document, { key: "p", ctrlKey: true });
    const dialog = within(container).getByRole("dialog", { name: "Print preview" });
    expect(within(dialog).getAllByText("Frozen header")).toHaveLength(1);
    expect(within(dialog).getAllByText("Printable body")).toHaveLength(1);
    expect(within(dialog).getByTestId("repeat-title-rows-reference").textContent).toBe("None");
    expect(within(dialog).getByTestId("repeat-title-columns-reference").textContent).toBe("None");

    await user.keyboard("{Escape}");
    await waitFor(() => {
      expect(within(container).queryByRole("dialog", { name: "Print preview" })).toBeNull();
    });
  });

  it("shares print-area commands between the File menu and session", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    act(() => {
      getSpreadsheetRuntime().session.selection.setRange(
        { row: 1, col: 1 },
        { row: 3, col: 2 },
      );
    });

    let printAreaMenu = openPageSetupSubmenu(container, "Print area");
    const setPrintArea = within(printAreaMenu).getByRole("menuitem", { name: "Set print area" });
    expect(setPrintArea.getAttribute("data-command-id")).toBe("set-print-area-from-selection");
    await user.click(setPrintArea);
    const { engine, session } = getSpreadsheetRuntime();
    expect(engine.getWorksheetPrintSettings(session.getState().activeSheetId)?.printArea).toEqual([
      { start: { row: 1, col: 1 }, end: { row: 3, col: 2 } },
    ]);

    printAreaMenu = openPageSetupSubmenu(container, "Print area");
    await user.click(within(printAreaMenu).getByRole("menuitem", { name: "Clear print area" }));
    expect(engine.getWorksheetPrintSettings(session.getState().activeSheetId)?.printArea).toBeUndefined();
  });

  it("shares manual page-break commands between the File menu and session", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    act(() => {
      getSpreadsheetRuntime().session.selection.setRange(
        { row: 2, col: 2 },
        { row: 2, col: 2 },
      );
    });

    let pageBreakMenu = openPageSetupSubmenu(container, "Page breaks");
    const insertRowBreak = within(pageBreakMenu).getByRole("menuitem", {
      name: "Insert row break",
    });
    expect(insertRowBreak.getAttribute("data-command-id")).toBe("add-row-page-break");
    await user.click(insertRowBreak);

    pageBreakMenu = openPageSetupSubmenu(container, "Page breaks");
    const insertColumnBreak = within(pageBreakMenu).getByRole("menuitem", {
      name: "Insert column break",
    });
    expect(insertColumnBreak.getAttribute("data-command-id")).toBe("add-column-page-break");
    await user.click(insertColumnBreak);
    const { engine, session } = getSpreadsheetRuntime();
    expect(engine.getWorksheetPrintSettings(session.getState().activeSheetId)).toMatchObject({
      manualRowBreaks: [2],
      manualColumnBreaks: [2],
    });

    pageBreakMenu = openPageSetupSubmenu(container, "Page breaks");
    const clearPageBreaks = within(pageBreakMenu).getByRole("menuitem", {
      name: "Clear page breaks",
    });
    expect(clearPageBreaks.getAttribute("data-command-id")).toBe("clear-page-breaks");
    await user.click(clearPageBreaks);
    expect(engine.getWorksheetPrintSettings(session.getState().activeSheetId)?.manualRowBreaks)
      .toBeUndefined();
    expect(engine.getWorksheetPrintSettings(session.getState().activeSheetId)?.manualColumnBreaks)
      .toBeUndefined();
  });

  it("shares repeating-title commands between the File menu and session", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    act(() => {
      getSpreadsheetRuntime().session.selection.setRange(
        { row: 0, col: 0 },
        { row: 1, col: 2 },
      );
    });

    let titlesMenu = openPageSetupSubmenu(container, "Repeating titles");
    const setRows = within(titlesMenu).getByRole("menuitem", {
      name: "Use selected rows",
    });
    expect(setRows.getAttribute("data-command-id")).toBe("set-repeat-title-rows");
    await user.click(setRows);

    titlesMenu = openPageSetupSubmenu(container, "Repeating titles");
    const setColumns = within(titlesMenu).getByRole("menuitem", {
      name: "Use selected columns",
    });
    expect(setColumns.getAttribute("data-command-id")).toBe("set-repeat-title-columns");
    await user.click(setColumns);
    const { engine, session } = getSpreadsheetRuntime();
    expect(engine.getWorksheetPrintSettings(session.getState().activeSheetId)).toMatchObject({
      repeatRows: { start: 0, end: 1 },
      repeatColumns: { start: 0, end: 2 },
    });

    titlesMenu = openPageSetupSubmenu(container, "Repeating titles");
    const clearTitles = within(titlesMenu).getByRole("menuitem", {
      name: "Clear repeating titles",
    });
    expect(clearTitles.getAttribute("data-command-id")).toBe("clear-repeat-titles");
    await user.click(clearTitles);
    expect(engine.getWorksheetPrintSettings(session.getState().activeSheetId)?.repeatRows)
      .toBeUndefined();
    expect(engine.getWorksheetPrintSettings(session.getState().activeSheetId)?.repeatColumns)
      .toBeUndefined();
  });

  it("shares the clear header/footer command between the File menu and session", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    act(() => {
      getSpreadsheetRuntime().session.printing.dispatch({
        kind: "setHeaderFooterField",
        location: "footer",
        alignment: "center",
        field: { kind: "page-number" },
      });
    });

    const headerFooterMenu = openPageSetupSubmenu(container, "Headers and footers");
    const clear = within(headerFooterMenu).getByRole("menuitem", {
      name: "Clear headers and footers",
    });
    expect(clear.getAttribute("data-command-id")).toBe("clear-headers-footers");
    await user.click(clear);
    const { engine, session } = getSpreadsheetRuntime();
    expect(engine.getWorksheetPrintSettings(session.getState().activeSheetId)?.headerFooter)
      .toBeUndefined();
  });

  it("authors, edits, localizes, and safely activates hyperlinks from shared UI entry points", async () => {
    const user = userEvent.setup();
    const openWindow = vi.spyOn(window, "open").mockReturnValue(null);
    const { container } = render(<Spreadsheet />);

    await user.click(within(container).getByRole("menuitem", { name: "Insert" }));
    const insertMenu = within(container).getByRole("menu", { name: "Insert" });
    const insertLink = within(insertMenu).getByRole("menuitem", { name: /^Link/ });
    expect(insertLink.getAttribute("data-command-id")).toBe("insert-hyperlink");
    await user.click(insertLink);
    const dialog = await within(document.body).findByTestId("hyperlink-dialog");
    expect(within(dialog).getByRole("heading", { name: "Insert link" })).toBeTruthy();
    await user.type(within(dialog).getByTestId("hyperlink-display-text"), "Docs");
    await user.type(within(dialog).getByTestId("hyperlink-target"), "example.com/guide");
    await user.type(within(dialog).getByTestId("hyperlink-tooltip"), "Open guide");
    await user.click(within(dialog).getByTestId("hyperlink-save"));

    const { engine, session } = getSpreadsheetRuntime();
    const sheetId = session.getState().activeSheetId;
    expect(engine.getCellData(sheetId, 0, 0)).toMatchObject({
      input: "Docs",
      hyperlink: {
        kind: "external",
        target: "https://example.com/guide",
        display: "Docs",
        tooltip: "Open guide",
      },
    });

    fireEvent.keyDown(document, { key: "k", ctrlKey: true });
    const shortcutDialog = await within(document.body).findByTestId("hyperlink-dialog");
    expect(within(shortcutDialog).getByRole("heading", { name: "Edit link" })).toBeTruthy();
    fireEvent.keyDown(document, { key: "Escape" });

    fireEvent.keyDown(document, { key: "/", altKey: true });
    const finder = within(document.body).getByRole("dialog", { name: "Command finder" });
    await user.type(within(finder).getByTestId("command-finder-input"), "open link");
    const openLinkCommand = within(finder).getByRole("option", { name: /Open link/ });
    expect(openLinkCommand.getAttribute("data-command-id")).toBe("activate-hyperlink");
    fireEvent.keyDown(within(finder).getByTestId("command-finder-input"), { key: "Escape" });

    rightClickCell(container, 0, 0);
    const contextMenu = within(document.body).getByTestId("grid-context-menu");
    await user.click(within(contextMenu).getByTestId("grid-context-menu-activate-hyperlink"));
    expect(openWindow).toHaveBeenCalledWith(
      "https://example.com/guide",
      "_blank",
      "noopener,noreferrer",
    );

    act(() => setDisplayLanguage("fr"));
    fireEvent.keyDown(document, { key: "k", ctrlKey: true });
    const frenchDialog = await within(document.body).findByTestId("hyperlink-dialog");
    expect(within(frenchDialog).getByRole("heading", { name: "Modifier le lien" })).toBeTruthy();
    await user.selectOptions(within(frenchDialog).getByTestId("hyperlink-target-kind"), "email");
    await user.clear(within(frenchDialog).getByTestId("hyperlink-display-text"));
    await user.type(within(frenchDialog).getByTestId("hyperlink-display-text"), "Assistance");
    await user.type(within(frenchDialog).getByTestId("hyperlink-target"), "help@example.com");
    await user.click(within(frenchDialog).getByTestId("hyperlink-save"));
    expect(engine.getCellData(sheetId, 0, 0)).toMatchObject({
      input: "Assistance",
      hyperlink: { kind: "external", target: "mailto:help@example.com" },
    });
  });
});

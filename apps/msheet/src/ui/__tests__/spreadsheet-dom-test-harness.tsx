import { afterEach, beforeAll, beforeEach, expect, vi } from "vitest";
import { cleanup, fireEvent, within } from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import { initializeSpreadsheetStore, resetSpreadsheetStore } from "../../store/spreadsheet-store";
import { getSpreadsheetSessionRuntimeBinding } from "../../store/spreadsheet-session-runtime-binding";
import { commitNameBoxValue, dispatchCreateTableCommand, dispatchSheetTabCommand, dispatchToolbarBorderCommand, dispatchToolbarFormattingCommand, getActiveSheet } from "../../test-utils/spreadsheet-test-commands";
import { DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT } from "@msheet/core/spreadsheet-defaults";
import type { DataValidationRule } from "@msheet/core";
import { type BorderPreset, type CellFormat } from "@msheet/session";
import { CELL_EDITOR_BORDER_WIDTH, CELL_LINE_HEIGHT, CELL_PADDING_X, CELL_TEXT_SIZE } from "../cell-text-layout";

export const NORMAL_RANGE_SELECTION_FILL = "#e8f0fe";
export const GRID_TEST_EDGE_FUZZ = 4;
export const HEADER_TEST_STROKE_FUZZ = 1;
export const COL_HEADER_HEIGHT = 24;
export const ROW_HEADER_WIDTH = 50;

export function openAppSubmenu(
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

export function openPageSetupSubmenu(container: HTMLElement, submenu: string): HTMLElement {
  const pageSetupMenu = openAppSubmenu(container, "File", "Page setup");
  fireEvent.mouseEnter(within(pageSetupMenu).getByRole("menuitem", { name: submenu }));
  return within(document.body).getByRole("menu", { name: submenu });
}

export function createAutomaticPivot() {
  return getSpreadsheetSessionRuntimeBinding()
    .session.pivotTables.createFromSelection(undefined, {
      initialFieldPlacement: "automatic",
    });
}

export function populateActivePivotWithAutomaticFields(): void {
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

export function defineNamedRange(name: string): boolean {
  return commitNameBoxValue(name).ok;
}

export function getListCondition(rule: DataValidationRule | null) {
  if (!rule || rule.condition.kind !== "list") throw new Error("Expected a list validation rule");
  return rule.condition;
}

export function formatSelectedCells(format: Partial<CellFormat>): void {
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

export function applyBorderPreset(preset: BorderPreset): void {
  dispatchToolbarBorderCommand({ kind: "applyBorderPreset", preset });
}

export function addSheet(): void {
  dispatchSheetTabCommand({ kind: "addSheet" });
}

export function renameSheet(sheetId: string, name: string): void {
  dispatchSheetTabCommand({ kind: "renameSheet", sheetId, name });
}

export function setActiveSheet(sheetId: string): void {
  dispatchSheetTabCommand({ kind: "setActiveSheet", sheetId });
}

export function createTableFromReference(reference: string, hasHeaders: boolean) {
  return dispatchCreateTableCommand({
    kind: "createTableFromReference",
    reference,
    hasHeaders,
  });
}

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

export function getGrid(container: HTMLElement) {
  const grid = container.querySelector('div[tabindex="0"]');
  expect(grid).toBeInstanceOf(HTMLDivElement);
  return grid as HTMLDivElement;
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

export function getFormulaBarInput(container: HTMLElement) {
  return within(container).getByLabelText("Formula bar") as HTMLTextAreaElement;
}

export function getNameBoxInput(container: HTMLElement) {
  return within(container).getByLabelText("Name box") as HTMLInputElement;
}

export async function expectTabFocusContained(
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

export async function chooseConditionalFormatRule(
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

export async function setConditionalFormatColor(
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

export async function resetConditionalFormatColor(
  user: ReturnType<typeof userEvent.setup>,
  panel: HTMLElement,
  buttonName: string,
) {
  await user.click(within(panel).getByRole("button", { name: buttonName }));
  await user.click(within(panel).getByRole("button", { name: "Reset" }));
}

export async function chooseConditionalFormatDisplayFormat(
  user: ReturnType<typeof userEvent.setup>,
  panel: HTMLElement,
  label: string,
) {
  await user.click(within(panel).getByRole("button", { name: /^Number format:/ }));
  await user.click(within(panel).getByRole("menuitemradio", { name: new RegExp(label) }));
}

export async function chooseConditionalFormatFontFamily(
  user: ReturnType<typeof userEvent.setup>,
  panel: HTMLElement,
  label: string,
) {
  await user.click(within(panel).getByRole("button", { name: /^Font family:/ }));
  await user.click(within(panel).getByRole("menuitemradio", { name: `Font family option: ${label}` }));
}

export async function chooseConditionalFormatTextWrapping(
  user: ReturnType<typeof userEvent.setup>,
  panel: HTMLElement,
  label: string,
) {
  await user.click(within(panel).getByRole("button", { name: "Text wrapping" }));
  await user.click(within(panel).getByRole("menuitemradio", { name: label }));
}

export function getFormulaBar(container: HTMLElement) {
  return within(container).getByTestId("formula-bar") as HTMLDivElement;
}

export function getFormulaAutocompleteMenu() {
  return within(document.body).getByTestId("formula-autocomplete-menu") as HTMLDivElement;
}

export function getFormulaSignatureHelp() {
  return within(document.body).getByRole("note", { name: "Function signature" }) as HTMLDivElement;
}

export function getFormulaSignatureOptions() {
  return within(getFormulaSignatureHelp()).getByTestId("formula-signature-options") as HTMLDivElement;
}

export function getColumnHeaderClientX(col: number, edge: "center" | "resize" = "center") {
  const sheet = getActiveSheet();
  let left = ROW_HEADER_WIDTH;
  for (let index = 0; index < col; index += 1) {
    if (sheet.hiddenColumns?.[index]) continue;
    left += sheet.columnWidths[index] ?? DEFAULT_COL_WIDTH;
  }

  const width = sheet.hiddenColumns?.[col] ? 0 : (sheet.columnWidths[col] ?? DEFAULT_COL_WIDTH);
  return edge === "resize" ? left + width : left + (width / 2);
}

export function getRowHeaderClientY(row: number, edge: "center" | "resize" = "center") {
  const sheet = getActiveSheet();
  let top = COL_HEADER_HEIGHT;
  for (let index = 0; index < row; index += 1) {
    if (sheet.hiddenRows?.[index]) continue;
    top += sheet.rowHeights[index] ?? DEFAULT_ROW_HEIGHT;
  }

  const height = sheet.hiddenRows?.[row] ? 0 : (sheet.rowHeights[row] ?? DEFAULT_ROW_HEIGHT);
  return edge === "resize" ? top + height : top + (height / 2);
}

export function mouseDownColumnHeader(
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

export function mouseDownRowHeader(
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

export function mouseDownColumnResizeHandle(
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

export function mouseDownRowResizeHandle(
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

export function doubleClickColumnResizeHandle(container: HTMLElement, col: number) {
  fireEvent.doubleClick(getGrid(container), {
    clientX: getColumnHeaderClientX(col, "resize"),
    clientY: COL_HEADER_HEIGHT / 2,
    button: 0,
  });
}

export function doubleClickRowResizeHandle(container: HTMLElement, row: number) {
  fireEvent.doubleClick(getGrid(container), {
    clientX: ROW_HEADER_WIDTH / 2,
    clientY: getRowHeaderClientY(row, "resize"),
    button: 0,
  });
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

export function getCellClientPoint(row: number, col: number) {
  return {
    clientX: ROW_HEADER_WIDTH + (col * DEFAULT_COL_WIDTH) + 10,
    clientY: COL_HEADER_HEIGHT + (row * DEFAULT_ROW_HEIGHT) + 6,
  };
}

export function clickCell(container: HTMLElement, row: number, col: number) {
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

export function clickCellWithChrome(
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

export function pointerDownGridCanvas(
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

export function clickGridCanvasPoint(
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

export function dragCells(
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

export function dragPivotField(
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

export async function openPivotFieldActions(
  user: ReturnType<typeof userEvent.setup>,
  scope: HTMLElement,
  itemId: string,
) {
  await user.click(within(scope).getByTestId(`pivot-actions-${itemId}`));
  return within(document.body).getByTestId(
    `pivot-field-actions-menu-${itemId}`,
  );
}

export function rightClickCell(container: HTMLElement, row: number, col: number) {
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

export function rightClickRowHeader(container: HTMLElement, row: number) {
  fireEvent.contextMenu(getGrid(container), {
    clientX: 12,
    clientY: getRowHeaderClientY(row),
    button: 2,
    buttons: 2,
  });
}

export function rightClickColumnHeader(container: HTMLElement, col: number) {
  fireEvent.contextMenu(getGrid(container), {
    clientX: getColumnHeaderClientX(col),
    clientY: 12,
    button: 2,
    buttons: 2,
  });
}

export async function chooseBorderStroke(
  container: HTMLElement,
  user: ReturnType<typeof userEvent.setup>,
  label: string,
) {
  await user.click(within(container).getByRole("button", { name: "Border Thickness" }));
  await user.click(within(container).getByRole("menuitemradio", { name: label }));
}

export function installMockBrowserClipboard() {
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

export function installSpreadsheetDomTestSetup(): void {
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
}

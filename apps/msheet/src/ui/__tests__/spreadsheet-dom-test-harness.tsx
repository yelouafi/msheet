import {mockGridLayout, getGridCanvas, COL_HEADER_HEIGHT, ROW_HEADER_WIDTH} from "./grid-canvas-dom-test-harness";
export * from "./grid-canvas-dom-test-harness";
import { afterEach, beforeAll, beforeEach, expect, vi } from "vitest";
import { cleanup, fireEvent, within } from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import { initializeSpreadsheetStore, resetSpreadsheetStore } from "../../store/spreadsheet-store";
import { getSpreadsheetSessionRuntimeBinding } from "../../store/spreadsheet-session-runtime-binding";
import { commitNameBoxValue, dispatchCreateTableCommand, dispatchSheetTabCommand, dispatchToolbarBorderCommand, dispatchToolbarFormattingCommand, getActiveSheet } from "../../test-utils/spreadsheet-test-commands";
import { DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT } from "@msheet/core/spreadsheet-defaults";
import type { DataValidationRule } from "@msheet/core";
import { type BorderPreset, type CellFormat } from "@msheet/session";

export const NORMAL_RANGE_SELECTION_FILL = "#e8f0fe";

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

export function getGrid(container: HTMLElement) {
  const grid = container.querySelector('div[tabindex="0"]');
  expect(grid).toBeInstanceOf(HTMLDivElement);
  return grid as HTMLDivElement;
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

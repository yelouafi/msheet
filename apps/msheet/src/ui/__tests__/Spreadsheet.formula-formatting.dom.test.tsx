// @vitest-environment jsdom

import { describe, expect, it, vi } from "vitest";
import { act, fireEvent, render, waitFor, within } from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import { Spreadsheet } from "../Spreadsheet";
import { startEditing as startEditingFromUi } from "../spreadsheet-editor-actions";
import { resetSpreadsheetStore } from "../../store/spreadsheet-store";
import { getSpreadsheetRuntime } from "../../store/spreadsheet-runtime";
import { getSpreadsheetStoreDebugSnapshot } from "../../../tests/spreadsheet-store-debug";
import { addSelectionRange, commitEdit, doubleClickCell, dispatchToolbarMergeCommand, getActiveSheet, getCellData, hideColumns, hideRows, setActiveCell, setCellInput, setColumnWidth, setEditorSelection, setFormulaAutocompleteIndex, setRowHeight, setSettings, setSelection, startEditing, getFormulaAssistState } from "../../test-utils/spreadsheet-test-commands";
import { DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT, MIN_ROW_HEIGHT } from "@msheet/core/spreadsheet-defaults";
import { getCellBorderStyle } from "@msheet/core/borders";
import { buildDateSerial } from "@msheet/core/temporal";
import { unwrapCellValue } from "../../test-utils/cell-values";
import { setDisplayLanguage } from "../../store/display-language-model";
import { CELL_FONT_FAMILY, CELL_PADDING_X } from "../cell-text-layout";
import {
  addSheet,
  applyBorderPreset,
  canvasOperations,
  chooseBorderStroke,
  clickCell,
  COL_HEADER_HEIGHT,
  createMockFontFaceSetController,
  createTableFromReference,
  defineNamedRange,
  doubleClickColumnResizeHandle,
  doubleClickRowResizeHandle,
  dragCells,
  expectFormulaReferenceCanvas,
  findBorderCanvasFillRect,
  findFormulaReferenceCanvasFillRect,
  findLastCanvasTextOperation,
  findSelectionCanvasFillRect,
  formatSelectedCells,
  getBorderCanvasFillRects,
  getCanvasDecorationOperations,
  getColumnHeaderCanvas,
  getCornerHeaderCanvas,
  getCurrentCanvasFillRectOperations,
  getCurrentCanvasTextOperations,
  getFormulaAutocompleteMenu,
  getFormulaBar,
  getFormulaBarInput,
  getFormulaSignatureHelp,
  getFormulaSignatureOptions,
  getGrid,
  getGridCanvas,
  getRowHeaderCanvas,
  getSelectionCanvasFillRects,
  installMockBrowserClipboard,
  installSpreadsheetDomTestSetup,
  mockGridLayout,
  mouseDownColumnHeader,
  mouseDownColumnResizeHandle,
  mouseDownRowHeader,
  mouseDownRowResizeHandle,
  pointerDownGridCanvas,
  ROW_HEADER_WIDTH,
  setActiveSheet,
} from "./spreadsheet-dom-test-harness";

describe("Spreadsheet DOM interactions: formula formatting", () => {
  installSpreadsheetDomTestSetup();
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
});

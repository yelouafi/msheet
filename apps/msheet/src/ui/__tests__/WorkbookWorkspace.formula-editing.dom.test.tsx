// @vitest-environment jsdom
import {afterEach, beforeEach, describe, expect, it, vi} from "vitest";
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import {createWorkbookSession, getWorkbookFormulaAssistReadModel, type WorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import type {WorkbookCommand} from "@msheet/workbook-runtime";
import type {CellCoord} from "@msheet/core";
import {DEFAULT_ROW_HEIGHT} from "@msheet/core/spreadsheet-defaults";
import {unwrapCellValue} from "../../test-utils/cell-values";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {mockGridLayout, getGridCanvas, getCurrentCanvasTextOperations, expectFormulaReferenceCanvas, findFormulaReferenceCanvasFillRect, getSelectionCanvasFillRects, findSelectionCanvasFillRect} from "./grid-canvas-dom-test-harness";
vi.mock("@msheet/workbook", () => {throw Error("Current formula tests must not load the legacy engine.");});
vi.mock("../../store/spreadsheet-store", () => {throw Error("Current formula tests must not load the legacy store.");});
describe("current workspace formula editing and navigation", () => {
  let session: WorkbookSession, controller: WorkbookInteractionController, displayLanguage: "en" | "fr";
  let view: ReturnType<typeof render> | undefined;
  const onError = vi.fn();
  const initialize = (rows = 20, cols = 10) => {
    session = createWorkbookSession({rows, cols, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, onError);
    controller = new WorkbookInteractionController(session, onError);
  };
  beforeEach(() => {mockGridLayout(); displayLanguage = "en"; view = undefined; initialize();});
  afterEach(() => {cleanup(); controller.dispose(); session.dispose(); expect(onError).not.toHaveBeenCalled(); onError.mockClear(); vi.restoreAllMocks(); localStorage.clear();});
  const element = () => <WorkbookWorkspace session={session} controller={controller} displayLanguage={displayLanguage} onError={onError}
    viewport={{width: 1200, height: 800, scrollLeft: 0, scrollTop: 0}} />;
  const mount = () => (view = render(element()));
  const setDisplayLanguage = (language: "en" | "fr") => {displayLanguage = language; view?.rerender(element());};
  const execute = async (command: WorkbookCommand) => expect((await session.execute(command)).status).toBe("committed");
  const setCellInput = (row: number, col: number, input: string) => execute({kind: "cells.write", sheetId: session.snapshot().activeSheetId, writes: [{row, col, input}]});
  const setSelection = (start: CellCoord, end: CellCoord) => session.select(session.snapshot().activeSheetId, {activeCell: start, ranges: [{start, end}]});
  const setActiveCell = (cell: CellCoord) => session.select(session.snapshot().activeSheetId, {activeCell: cell, ranges: [{start: cell, end: cell}]});
  const setSettings = (settings: Extract<WorkbookCommand, {kind: "workbook.setSettings"}>["settings"]) => execute({kind: "workbook.setSettings", settings});
  const getActiveSheet = () => session.snapshot().workbook.sheet(session.snapshot().activeSheetId);
  const getCellData = (sheetId: string, row: number, col: number) => session.snapshot().workbook.cell(sheetId, {row, col});
  const defineNamedRange = async (name: string) => {const range = session.snapshot().selection.ranges[0]!;
    await execute({kind: "name.setRange", sheetId: session.snapshot().activeSheetId, name, start: range.start, end: range.end}); return true;};
  const startEditing = (input?: string) => session.beginEdit(input);
  const setEditorSelection = (start: number, end: number) => session.setEditSelection(start, end);
  const setFormulaAutocompleteIndex = (index: number) => session.setFormulaAssistIndex("autocomplete", index);
  const getFormulaAssistState = () => {const model = getWorkbookFormulaAssistReadModel(session.snapshot()); if (model.status !== "available") throw Error("Expected formula assistance"); return model;};
  const setRowHeight = (row: number, size: number) => execute({kind: "sheet.setDimensions", sheetId: session.snapshot().activeSheetId, axis: "row", writes: [{index: row, size}]});
  const getGrid = (container: HTMLElement) => within(container).getByTestId("workbook-grid");
  const getFormulaBarInput = (container: HTMLElement) => within(container).getByRole("textbox", {name: "Formula bar"}) as HTMLTextAreaElement;
  const getFormulaBar = (container: HTMLElement) => getFormulaBarInput(container).parentElement!;
  const getFormulaAutocompleteMenu = () => within(document.body).getByTestId("formula-autocomplete-menu");
  const getFormulaSignatureHelp = () => within(document.body).getByRole("note", {name: "Function signature"});
  const getFormulaSignatureOptions = () => within(getFormulaSignatureHelp()).getByTestId("formula-signature-options");
  const clickCell = async (container: HTMLElement, row: number, col: number) => {
    const grid = getGrid(container), event = {pointerId: 1, pointerType: "mouse", isPrimary: true, button: 0, clientX: 60 + col * 100, clientY: 34 + row * 24};
    await act(async () => {fireEvent.pointerDown(grid, event); fireEvent.pointerUp(grid, event);});
  };
  const reset = async (options: {rows: number; cols: number; locale?: string; decimalSeparator?: string; displayLanguage?: "en" | "fr"}) => {
    controller.dispose(); session.dispose(); initialize(options.rows, options.cols); displayLanguage = options.displayLanguage ?? "en";
    if (options.locale) await setSettings({locale: options.locale, decimalSeparator: options.decimalSeparator});
  };
  it("keeps localized semicolon formulas intact when clicking refs from the formula bar", async () => {
    const user = userEvent.setup();
    await setSettings({locale: "fr-FR", functionLanguage: "fr", decimalSeparator: ","});

    const { container } = mount();
    const formulaBarInput = getFormulaBarInput(container);

    await act(async () => {
      setActiveCell({ row: 0, col: 2 });
      await setCellInput(0, 0, "10");
      await setCellInput(0, 1, "20");
    });

    const before = session.snapshot();
    await user.click(formulaBarInput);
    await user.keyboard("=SOMME(");

    await clickCell(container, 0, 0);
    await waitFor(() => {
      expect(document.activeElement).toBe(formulaBarInput);
      expect(formulaBarInput.value).toBe("=SOMME(A1");
    });

    await user.keyboard(";");
    await clickCell(container, 0, 1);
    await waitFor(() => {
      expect(document.activeElement).toBe(formulaBarInput);
      expect(formulaBarInput.value).toBe("=SOMME(A1;B1");
    });

    await user.keyboard(")");
    await user.keyboard("{Enter}");

    await waitFor(() => {
      const store = session.snapshot();
      expect(getCellData(store.activeSheetId, 0, 2)?.input).toBe("=SUM(A1,B1)");
      expect(formulaBarInput.value).toBe("=SOMME(A1;B1)");
      expect(unwrapCellValue(getCellData(store.activeSheetId, 0, 2)?.value ?? null)).toBe(30);
    });
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    await act(async () => {for (let index = 0; index < 1; index++) await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  });

  it("commits exponentiation and postfix percent formulas from the formula bar", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const formulaBarInput = getFormulaBarInput(container);

    const before = session.snapshot();
    await user.click(formulaBarInput);
    await user.keyboard("12{Enter}");

    await waitFor(() => {
      const store = session.snapshot();
      expect(store.selection.activeCell).toEqual({ row: 0, col: 0 });
      expect(getCellData(store.activeSheetId, 0, 0)?.input).toBe("12");
      expect(unwrapCellValue(getCellData(store.activeSheetId, 0, 0)?.value ?? null)).toBe(12);
      expect(formulaBarInput.value).toBe("12");
    });

    await clickCell(container, 0, 1);
    await waitFor(() => {
      expect(session.snapshot().selection.activeCell).toEqual({ row: 0, col: 1 });
    });

    await user.click(formulaBarInput);
    await user.keyboard("=A1^2{Enter}");

    await waitFor(() => {
      const store = session.snapshot();
      expect(store.selection.activeCell).toEqual({ row: 0, col: 1 });
      expect(getCellData(store.activeSheetId, 0, 1)?.input).toBe("=A1^2");
      expect(unwrapCellValue(getCellData(store.activeSheetId, 0, 1)?.value ?? null)).toBe(144);
      expect(formulaBarInput.value).toBe("=A1^2");
    });

    await clickCell(container, 0, 2);
    await waitFor(() => {
      expect(session.snapshot().selection.activeCell).toEqual({ row: 0, col: 2 });
    });

    await user.click(formulaBarInput);
    await user.keyboard("=(A1+5)%{Enter}");

    await waitFor(() => {
      const store = session.snapshot();
      expect(store.selection.activeCell).toEqual({ row: 0, col: 2 });
      expect(getCellData(store.activeSheetId, 0, 2)?.input).toBe("=(A1+5)%");
      expect(unwrapCellValue(getCellData(store.activeSheetId, 0, 2)?.value ?? null)).toBe(0.17);
      expect(formulaBarInput.value).toBe("=(A1+5)%");
    });
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 3);
    await act(async () => {for (let index = 0; index < 3; index++) await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  });

  it("keeps arrow-based formula ref insertion moving after hitting a named cell", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const grid = getGrid(container);

    await act(async () => {
      setActiveCell({ row: 3, col: 1 });
      setSelection({ row: 1, col: 1 }, { row: 1, col: 1 });
      expect(await defineNamedRange("Revenue")).toBe(true);
      setActiveCell({ row: 3, col: 1 });
    });

    const before = session.snapshot();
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
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
    await user.keyboard("{Escape}");
    expect(session.snapshot().editing).toBeNull();
  });

  it("keeps the in-cell editor focused after clicking a formula reference", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const grid = getGrid(container);

    await act(async () => {
      setActiveCell({ row: 0, col: 2 });
      await setCellInput(0, 0, "10");
      await setCellInput(0, 1, "20");
    });

    const before = session.snapshot();
    (grid as HTMLDivElement).focus();
    await user.keyboard("=");

    let editor = within(grid).getByLabelText("Cell editor") as HTMLTextAreaElement;
    expect(editor.value).toBe("=");
    await waitFor(() => {
      expect(document.activeElement).toBe(editor);
    });

    await clickCell(container, 0, 0);

    editor = within(grid).getByLabelText("Cell editor") as HTMLTextAreaElement;
    await waitFor(() => {
      expect(document.activeElement).toBe(editor);
      expect(editor.value).toBe("=A1");
    });

    await user.keyboard("+");

    expect(within(grid).getByLabelText("Cell editor")).toBe(editor);
    expect(editor.value).toBe("=A1+");
    expect(session.snapshot().editing?.input).toBe("=A1+");
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
    expect(session.snapshot().selection).toEqual(before.selection);
    await clickCell(container, 0, 1);
    await user.keyboard("{Enter}");
    await waitFor(() => expect(getCellData(before.activeSheetId, 0, 2)).toMatchObject({input: "=A1+B1", value: {kind: "number", value: 30}}));
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  });

  it("keeps the formula bar focused after clicking a formula reference", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const formulaBarInput = getFormulaBarInput(container);

    await act(async () => {
      setActiveCell({ row: 0, col: 2 });
      await setCellInput(0, 0, "10");
      await setCellInput(0, 1, "20");
    });

    const before = session.snapshot();
    await user.click(formulaBarInput);
    await user.keyboard("=");

    await waitFor(() => {
      expect(document.activeElement).toBe(formulaBarInput);
      expect(formulaBarInput.value).toBe("=");
    });

    await clickCell(container, 0, 0);

    await waitFor(() => {
      expect(document.activeElement).toBe(formulaBarInput);
      expect(formulaBarInput.value).toBe("=A1");
    });

    await user.keyboard("+");

    expect(document.activeElement).toBe(formulaBarInput);
    expect(formulaBarInput.value).toBe("=A1+");
    expect(session.snapshot().editing?.input).toBe("=A1+");
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
    expect(session.snapshot().selection).toEqual(before.selection);
    await clickCell(container, 0, 1);
    await user.keyboard("{Enter}");
    await waitFor(() => expect(getCellData(before.activeSheetId, 0, 2)).toMatchObject({input: "=A1+B1", value: {kind: "number", value: 30}}));
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  });

it("supports Go To Special current region and last cell", async () => {
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Region");
      await setCellInput(0, 1, "Value");
      await setCellInput(1, 0, "North");
      await setCellInput(1, 1, "10");
      await setCellInput(6, 3, "Tail");
      setActiveCell({ row: 1, col: 1 });
    });

    fireEvent.keyDown(within(document.body).getByTestId("workbook-grid"), { key: "F5" });
    let dialog = within(document.body).getByRole("dialog", { name: "Go To" });
    fireEvent.click(within(dialog).getByRole("button", { name: "Special..." }));
    let specialDialog = within(document.body).getByRole("dialog", { name: "Go To Special" });
    fireEvent.click(within(specialDialog).getByLabelText("Current region"));
    fireEvent.click(within(specialDialog).getByRole("button", { name: "OK" }));

    await waitFor(() => {
      expect(session.snapshot().selection).toMatchObject({
        activeCell: { row: 0, col: 0 },
        ranges: [{ start: { row: 0, col: 0 }, end: { row: 1, col: 1 } }],
      });
    });
    expect(within(document.body).queryByRole("dialog", { name: "Go To" })).toBeNull();

    fireEvent.keyDown(within(document.body).getByTestId("workbook-grid"), { key: "F5" });
    dialog = within(document.body).getByRole("dialog", { name: "Go To" });
    fireEvent.click(within(dialog).getByRole("button", { name: "Special..." }));
    specialDialog = within(document.body).getByRole("dialog", { name: "Go To Special" });
    fireEvent.click(within(specialDialog).getByLabelText("Last cell"));
    fireEvent.click(within(specialDialog).getByRole("button", { name: "OK" }));

    await waitFor(() => {
      expect(session.snapshot().selection).toMatchObject({
        activeCell: { row: 6, col: 3 },
        ranges: [{ start: { row: 6, col: 3 }, end: { row: 6, col: 3 } }],
      });
    });
    expect(session.snapshot().recentGoToTargets).toEqual(["D7", "A1:B2"]);
    expect((within(container).getByTestId("active-cell-label") as HTMLInputElement).value).toBe("D7");
  });

  it("uses the active cell as the current region when no data region exists", async () => {
    await reset({  rows: 120, cols: 20 });
    const { container } = mount();

    await act(async () => {
      setActiveCell({ row: 99, col: 15 });
    });

    fireEvent.keyDown(within(document.body).getByTestId("workbook-grid"), { key: "F5" });
    const dialog = within(document.body).getByRole("dialog", { name: "Go To" });
    fireEvent.click(within(dialog).getByRole("button", { name: "Special..." }));
    const specialDialog = within(document.body).getByRole("dialog", { name: "Go To Special" });
    fireEvent.click(within(specialDialog).getByLabelText("Current region"));
    fireEvent.click(within(specialDialog).getByRole("button", { name: "OK" }));

    await waitFor(() => {
      expect(session.snapshot().selection).toMatchObject({
        activeCell: { row: 99, col: 15 },
        ranges: [{ start: { row: 99, col: 15 }, end: { row: 99, col: 15 } }],
      });
    });
    expect((within(container).getByTestId("active-cell-label") as HTMLInputElement).value).toBe("P100");
    expect(within(document.body).queryByRole("dialog", { name: "Go To" })).toBeNull();
  });

  it("supports Go To Special formula predicate selections", async () => {
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "10");
      await setCellInput(0, 1, "=A1+5");
      setActiveCell({ row: 0, col: 0 });
    });

    fireEvent.keyDown(within(document.body).getByTestId("workbook-grid"), { key: "F5" });
    const dialog = within(document.body).getByRole("dialog", { name: "Go To" });
    fireEvent.click(within(dialog).getByRole("button", { name: "Special..." }));
    const specialDialog = within(document.body).getByRole("dialog", { name: "Go To Special" });
    fireEvent.click(within(specialDialog).getByLabelText("Formulas"));
    fireEvent.click(within(specialDialog).getByRole("button", { name: "OK" }));

    await waitFor(() => {
      expect(session.snapshot().selection).toMatchObject({
        activeCell: { row: 0, col: 1 },
        ranges: [{ start: { row: 0, col: 1 }, end: { row: 0, col: 1 } }],
      });
    });
    expect((within(container).getByTestId("active-cell-label") as HTMLInputElement).value).toBe("B1");
    expect(within(document.body).queryByRole("dialog", { name: "Go To" })).toBeNull();
  });

  it("selects coalesced data-validation ranges and localizes the special target", async () => {
    const sheetId = session.snapshot().activeSheetId;
    mount();
    await act(async () => {
      await execute({kind: "dataValidation.create", sheetId, definition: {allowBlank: true, invalidBehavior: "reject", ranges: [
        {start: {row: 1, col: 1}, end: {row: 2, col: 1}}, {start: {row: 1, col: 2}, end: {row: 2, col: 2}}],
        condition: {kind: "list", source: {kind: "literal", values: ["North", "South"]}}}});
      await execute({kind: "dataValidation.create", sheetId, definition: {allowBlank: true, invalidBehavior: "reject", ranges: [{start: {row: 1, col: 4}, end: {row: 2, col: 4}}], condition: {kind: "boolean"}}});
      setActiveCell({ row: 0, col: 0 });
    });

    fireEvent.keyDown(within(document.body).getByTestId("workbook-grid"), { key: "F5" });
    let dialog = within(document.body).getByRole("dialog", { name: "Go To" });
    fireEvent.click(within(dialog).getByRole("button", { name: "Special..." }));
    let specialDialog = within(document.body).getByRole("dialog", { name: "Go To Special" });
    const dataValidationOption = within(specialDialog).getByLabelText("Data validation") as HTMLInputElement;
    expect(dataValidationOption.disabled).toBe(false);
    fireEvent.click(dataValidationOption);
    fireEvent.click(within(specialDialog).getByRole("button", { name: "OK" }));

    await waitFor(() => {
      expect(session.snapshot().selection).toEqual({
        activeCell: { row: 1, col: 1 },
        ranges: [
          { start: { row: 1, col: 1 }, end: { row: 2, col: 2 } },
          { start: { row: 1, col: 4 }, end: { row: 2, col: 4 } },
        ],
      });
    });

    act(() => setDisplayLanguage("fr"));
    fireEvent.keyDown(within(document.body).getByTestId("workbook-grid"), { key: "F5" });
    dialog = within(document.body).getByRole("dialog", { name: "Atteindre" });
    fireEvent.click(within(dialog).getByRole("button", { name: "Spécial..." }));
    specialDialog = within(document.body).getByRole("dialog", { name: "Atteindre spécial" });
    expect((within(specialDialog).getByLabelText("Validation des données") as HTMLInputElement).disabled)
      .toBe(false);
    act(() => setDisplayLanguage("en"));
  });

  it("supports multiline in-cell edits with Alt+Enter", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const grid = getGrid(container);

    (grid as HTMLDivElement).focus();
    await user.keyboard("hello");

    let editor = within(grid).getByLabelText("Cell editor") as HTMLTextAreaElement;
    expect(editor.value).toBe("hello");

    fireEvent.keyDown(editor, { key: "Enter", altKey: true });

    await waitFor(() => {
      editor = within(grid).getByLabelText("Cell editor") as HTMLTextAreaElement;
      expect(editor.value).toBe("hello\n");
      expect((session.snapshot().editing?.cell ?? null)).toEqual({ row: 0, col: 0 });
    });

    await user.keyboard("world");
    expect(editor.value).toBe("hello\nworld");

    await user.keyboard("{Enter}");

    const store = session.snapshot();
    expect((store.editing?.cell ?? null)).toBeNull();
    expect(getCellData(store.activeSheetId, 0, 0)?.input).toBe("hello\nworld");
    await waitFor(() => {
      const textOps = getCurrentCanvasTextOperations(getGridCanvas(container));
      expect(textOps.some((operation) => operation.text === "hello")).toBe(true);
      expect(textOps.some((operation) => operation.text === "world")).toBe(true);
    });
  });

  it("returns focus to the grid after committing or cancelling in-cell edits", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const grid = getGrid(container);

    grid.focus();
    await user.keyboard("value{Enter}");

    await waitFor(() => {
      expect(within(grid).queryByLabelText("Cell editor")).toBeNull();
      expect(document.activeElement).toBe(grid);
      expect(session.snapshot().selection.activeCell).toEqual({ row: 1, col: 0 });
    });

    await user.keyboard("{ArrowRight}");
    await waitFor(() => {
      expect(session.snapshot().selection.activeCell).toEqual({ row: 1, col: 1 });
    });

    await user.keyboard("draft{Escape}");
    await waitFor(() => {
      expect(within(grid).queryByLabelText("Cell editor")).toBeNull();
      expect(document.activeElement).toBe(grid);
      expect(session.snapshot().selection.activeCell).toEqual({ row: 1, col: 1 });
    });

    await user.keyboard("{ArrowDown}");
    await waitFor(() => {
      expect(session.snapshot().selection.activeCell).toEqual({ row: 2, col: 1 });
    });
  });

  it("supports multiline formula-bar edits with Ctrl+Enter", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const formulaBarInput = getFormulaBarInput(container);
    const formulaBar = getFormulaBar(container);

    await user.click(formulaBarInput);
    await user.keyboard("hello");
    expect(formulaBarInput.value).toBe("hello");
    expect(formulaBar.style.height).toBe("32px");

    fireEvent.keyDown(formulaBarInput, { key: "Enter", ctrlKey: true });

    await waitFor(() => {
      expect(formulaBarInput.value).toBe("hello\n");
      expect((session.snapshot().editing?.cell ?? null)).toEqual({ row: 0, col: 0 });
      expect(formulaBar.style.height).toBe("32px");
    });

    await user.keyboard("world");
    expect(formulaBarInput.value).toBe("hello\nworld");
    expect(formulaBar.style.height).toBe("32px");

    await user.keyboard("{Enter}");

    const store = session.snapshot();
    expect((store.editing?.cell ?? null)).toBeNull();
    expect(store.selection.activeCell).toEqual({ row: 0, col: 0 });
    expect(getCellData(store.activeSheetId, 0, 0)?.input).toBe("hello\nworld");
  });

  it("autocompletes function names in the formula bar", async () => {
    const user = userEvent.setup();
    const { container } = mount();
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
    await reset({

      rows: 20,
      cols: 10,
      locale: "fr-FR",
      decimalSeparator: ",",
      displayLanguage: "fr",
    });

    const { container } = mount();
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
    await reset({

      rows: 20,
      cols: 10,
      locale: "fr-FR",
      decimalSeparator: ",",
      displayLanguage: "fr",
    });

    const { container } = mount();
    const formulaBarInput = getFormulaBarInput(container);

    await act(async () => {
      expect(await defineNamedRange("Budget")).toBe(true);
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
    await reset({

      rows: 20,
      cols: 10,
      locale: "fr-FR",
      decimalSeparator: ",",
      displayLanguage: "en",
    });

    const { container } = mount();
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
    const { container } = mount();
    const grid = getGrid(container);
    const formulaBar = getFormulaBar(container);

    await act(async () => {
      expect(await defineNamedRange("Budget")).toBe(true);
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
      expect(session.snapshot().editing?.input).toBe("=Budget");
    });
    expect((within(grid).getByLabelText("Cell editor") as HTMLTextAreaElement).value).toBe("=Budget");
    expect(formulaBar.querySelector('[data-testid="formula-autocomplete-menu"]')).toBeNull();
    expect(autocompleteMenu.className).toContain("fixed");
  });

  it("autocompletes same-row structured refs while editing in-cell formulas", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const grid = getGrid(container);

    await act(async () => {
      await setCellInput(0, 0, "Product");
      await setCellInput(0, 1, "Qty");
      await setCellInput(0, 2, "Amount");
      await setCellInput(1, 0, "Tea");
      await setCellInput(1, 1, "3");
      expect((await session.createTableFromReference("A1:C2", true)).ok).toBe(true);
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
      expect(session.snapshot().editing?.input).toBe("=[@Qty]");
    });
    expect((within(grid).getByLabelText("Cell editor") as HTMLTextAreaElement).value).toBe("=[@Qty]");
  });

  it("autocompletes explicit table current-row refs in two steps", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const grid = getGrid(container);
    let tableName = "Table1";

    await act(async () => {
      await setCellInput(0, 0, "Product");
      await setCellInput(0, 1, "Qty");
      await setCellInput(0, 2, "Amount");
      await setCellInput(1, 0, "Tea");
      await setCellInput(1, 1, "3");
      expect((await session.createTableFromReference("A1:C2", true)).ok).toBe(true);
      tableName = Object.values(session.snapshot().workbook.tables)[0]?.name ?? tableName;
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
      expect(session.snapshot().editing?.input).toBe(`=${tableName}[@`);
    });
    const qtyOption = within(getFormulaAutocompleteMenu())
      .getByText("Qty")
      .closest('[role="option"]');
    expect(qtyOption?.textContent).toContain("Column");
    expect(qtyOption?.textContent).not.toContain(tableName);

    await user.click(qtyOption as HTMLElement);

    await waitFor(() => {
      expect(session.snapshot().editing?.input).toBe(`=${tableName}[@Qty]`);
    });
    expect((within(grid).getByLabelText("Cell editor") as HTMLTextAreaElement).value)
      .toBe(`=${tableName}[@Qty]`);
  });

  it("shows function signature help in the formula bar and highlights the active argument", async () => {
    const user = userEvent.setup();
    const { container } = mount();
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
    const { container } = mount();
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
    const { container } = mount();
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
    const { container } = mount();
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
    const { container } = mount();
    const formulaBarInput = getFormulaBarInput(container);

    await act(async () => {
      await setSettings({ decimalSeparator: "," });
      await setCellInput(0, 0, "=SUM(A1;B1)");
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
    const { container } = mount();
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
    const { container } = mount();

    await act(async () => {
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
      expect(await defineNamedRange("HT")).toBe(true);
      await setCellInput(0, 1, '=IF(HT>100, "gt 100", "lt 100")');
      setActiveCell({row: 0, col: 1}); session.beginEdit();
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
    const { container } = mount();

    await act(async () => {
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
      expect(await defineNamedRange("HT")).toBe(true);
      await setCellInput(0, 1, '=IF(HT>100, "gt 100", "lt 100")');
      setActiveCell({ row: 0, col: 1 });
    });

    const formulaBar = within(container).getByRole("textbox", {name: "Formula bar"}) as HTMLTextAreaElement;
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
    const { container } = mount();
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
    expect(session.snapshot().editing?.input).toBe("=su");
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
      const { container } = mount();
      const grid = getGrid(container);

      await act(async () => {
        expect(await defineNamedRange("Sales")).toBe(true);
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
    const { container } = mount();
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
    const { container } = mount();
    const grid = getGrid(container);

    await act(async () => {
      setActiveCell({ row: 0, col: 0 });
      startEditing("hello\nworld");
      setEditorSelection(11, 11);
    });

    let editor = await within(grid).findByLabelText("Cell editor") as HTMLTextAreaElement;
    expect(editor.value).toBe("hello\nworld");
    await act(async () => {
      await session.commitEdit();
    });

    await waitFor(() => {
      expect(getActiveSheet().rowHeights[0]).toBe(44);
    });

    await act(async () => {
      setActiveCell({ row: 0, col: 0 });
      startEditing("x");
    });
    editor = await within(grid).findByLabelText("Cell editor") as HTMLTextAreaElement;
    expect(editor.value).toBe("x");
    await act(async () => {
      await session.commitEdit();
    });

    await waitFor(() => {
      expect(getActiveSheet().rowHeights[0] ?? DEFAULT_ROW_HEIGHT).toBe(DEFAULT_ROW_HEIGHT);
    });
  });

  it("shrinks a previously auto-expanded multiline row back to a manual base height", async () => {
    const { container } = mount();
    const grid = getGrid(container);

    await act(async () => {
      await setRowHeight(0, 40);
      setActiveCell({ row: 0, col: 0 });
      startEditing("hello\nworld");
      setEditorSelection(11, 11);
    });

    let editor = await within(grid).findByLabelText("Cell editor") as HTMLTextAreaElement;
    expect(editor.value).toBe("hello\nworld");
    await act(async () => {
      await session.commitEdit();
    });

    await waitFor(() => {
      // Two measured lines need 44px; the manual 40px remains a minimum.
      expect(getActiveSheet().rowHeights[0]).toBe(44);
    });

    await act(async () => {
      setActiveCell({ row: 0, col: 0 });
      startEditing("x");
    });
    editor = await within(grid).findByLabelText("Cell editor") as HTMLTextAreaElement;
    expect(editor.value).toBe("x");
    await act(async () => {
      await session.commitEdit();
    });

    await waitFor(() => {
      expect(getActiveSheet().rowHeights[0]).toBe(40);
    });
  });

  it("keeps cross-sheet formula editing on the formula bar when the in-cell editor is hidden", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const formulaBarInput = getFormulaBarInput(container);
    let sheet1Id = "";
    let sheet2Id = "";

    await act(async () => {
      const store = session.snapshot();
      sheet1Id = store.activeSheetId;
      await setCellInput(0, 0, "50");
      await session.createSheet("Sheet2");
      sheet2Id = session.snapshot().activeSheetId;
      setActiveCell({ row: 0, col: 0 });
    });

    await user.click(formulaBarInput);
    await user.keyboard("=");

    await act(async () => {
      session.activateSheet(sheet1Id);
    });

    await waitFor(() => {
      expect(document.activeElement).toBe(formulaBarInput);
      expect(session.snapshot().editing?.sheetId).toBe(sheet2Id);
      expect(within(getGrid(container)).queryByLabelText("Cell editor")).toBeNull();
    });

    await clickCell(container, 0, 0);

    await waitFor(() => {
      expect(document.activeElement).toBe(formulaBarInput);
      expect(formulaBarInput.value).toBe("=Sheet1!A1");
    });

    await user.keyboard("+1{Enter}");

    expect((session.snapshot().editing?.cell ?? null)).toBeNull();
    expect(getCellData(sheet2Id, 0, 0)?.input).toBe("=Sheet1!A1+1");
    expect(getCellData(sheet2Id, 0, 0)?.value).toEqual({kind: "number", value: 51});
  });

  it("renders formula reference highlights on the same centered edge geometry", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const grid = getGrid(container);

    await act(async () => {
      setActiveCell({ row: 0, col: 2 });
    });

    grid.focus();
    await user.keyboard("=");
    await clickCell(container, 0, 0);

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
    const { container } = mount();
    const grid = getGrid(container);

    await act(async () => {
      expect(await defineNamedRange("Revenue")).toBe(true);
      setActiveCell({ row: 0, col: 2 });
    });

    grid.focus();
    await user.keyboard("=");
    await clickCell(container, 0, 0);

    await waitFor(() => {
      expectFormulaReferenceCanvas(container);
      expect(session.snapshot().editing?.input).toBe("=Revenue");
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

    await act(async () => {
      await setCellInput(0, 0, "Product");
      await setCellInput(0, 1, "Qty");
      await setCellInput(0, 2, "Amount");
      await setCellInput(1, 0, "Tea");
      await setCellInput(1, 1, "3");
      expect((await session.createTableFromReference("A1:C2", true)).ok).toBe(true);
      setActiveCell({ row: 1, col: 2 });
    });

    const { container } = mount();
    const grid = getGrid(container);

    grid.focus();
    await user.keyboard("=");
    await clickCell(container, 1, 1);

    await waitFor(() => {
      expectFormulaReferenceCanvas(container);
      expect(session.snapshot().editing?.input).toBe("=[@Qty]");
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


  it("keeps spill children active while showing the spill footprint outline", async () => {
    const { container } = mount();
    const grid = getGrid(container);

    await act(async () => {
      await setCellInput(5, 3, "1");
      await setCellInput(6, 3, "2");
      await setCellInput(7, 3, "3");
      await setCellInput(8, 3, "4");
      await setCellInput(9, 3, "5");
      await setCellInput(10, 3, "6");
      await setCellInput(11, 3, "7");
      await setCellInput(13, 3, "=FILTER(D6:D12,D6:D12>0)");
    });

    await clickCell(container, 15, 3);

    await waitFor(() => {
      expect((within(container).getByTestId("active-cell-label") as HTMLInputElement).value).toBe("D16");
    });
    expect(getFormulaBarInput(container).value).toBe("3");
    expect(session.snapshot().selection.activeCell).toEqual({ row: 15, col: 3 });
    expect(
      getCellData("sheet-1", 13, 3)?.spill,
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
    expect(session.snapshot().selection.activeCell).toEqual({ row: 16, col: 3 });
    expect(within(container).queryByTestId("selection-hit-region")).toBeNull();
    expect(findSelectionCanvasFillRect(container, {
      fillStyle: "#10b981",
      height: 1,
      width: 101,
      x: 350,
      y: 336,
    })).toBeTruthy();
  });


});

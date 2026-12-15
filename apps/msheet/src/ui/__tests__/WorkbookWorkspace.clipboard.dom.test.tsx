// @vitest-environment jsdom
import {appMenuItem, contextSubmenu, runAppMenuCommand} from "./workbook-toolbar-test-helpers";
import {afterEach, beforeEach, describe, expect, it, vi} from "vitest";
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import {createWorkbookSession, type WorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import type {WorkbookCommand} from "@msheet/workbook-runtime";
import type {CellCoord, CellFormat} from "@msheet/core";
import {unwrapCellValue} from "../../test-utils/cell-values";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {mockGridLayout, expectClipboardCanvas} from "./grid-canvas-dom-test-harness";
vi.mock("../../store/spreadsheet-store", () => {throw Error("Current clipboard tests must not load the legacy store.");});
describe("current workspace clipboard, painting and filter commands", () => {
  let session: WorkbookSession, controller: WorkbookInteractionController;
  const sheetId = "sheet-1", onError = vi.fn(), clipboardValues = new Map<string, string>();
  const originalExec = Object.getOwnPropertyDescriptor(document, "execCommand");
  const execCommand = vi.fn((mode: string) => {
    const target = document.activeElement!;
    const clipboardData = {types: [...clipboardValues.keys()], getData: (type: string) => clipboardValues.get(type) ?? "", setData: (type: string, value: string) => clipboardValues.set(type, value)};
    if (mode === "copy") {clipboardValues.clear(); fireEvent.copy(target, {clipboardData}); return true;}
    if (mode === "paste") {fireEvent.paste(target, {clipboardData}); return true;}
    return false;
  });
  beforeEach(() => {mockGridLayout(); clipboardValues.clear(); execCommand.mockClear();
    session = createWorkbookSession({rows: 20, cols: 10}, onError); controller = new WorkbookInteractionController(session, onError);
    Object.defineProperty(document, "execCommand", {configurable: true, value: execCommand});
  });
  afterEach(() => {cleanup(); controller.dispose(); session.dispose(); expect(onError).not.toHaveBeenCalled(); onError.mockClear(); vi.restoreAllMocks();
    if (originalExec) Object.defineProperty(document, "execCommand", originalExec); else Reflect.deleteProperty(document, "execCommand");
  });
  const mount = (displayLanguage: "en" | "fr" = "en") => render(<WorkbookWorkspace session={session} controller={controller} displayLanguage={displayLanguage} onError={onError} viewport={{width: 1200, height: 800, scrollLeft: 0, scrollTop: 0}} />);
  const execute = async (command: WorkbookCommand) => expect((await session.execute(command)).status).toBe("committed");
  const setCellInput = (row: number, col: number, input: string) => execute({kind: "cells.write", sheetId, writes: [{row, col, input}]});
  const cell = (row: number, col: number) => session.snapshot().workbook.cell(sheetId, {row, col});
  const getActiveSheet = () => session.snapshot().workbook.sheet(sheetId);
  const setSelection = (start: CellCoord, end: CellCoord) => session.select(sheetId, {activeCell: start, ranges: [{start, end}]});
  const setActiveCell = (cell: CellCoord) => setSelection(cell, cell);
  const formatSelectedCells = (format: Partial<CellFormat>) => session.formatSelection(format);
  const getGrid = (container: HTMLElement) => within(container).getByTestId("workbook-grid");
  const point = (row: number, col: number) => ({pointerId: 1, pointerType: "mouse", isPrimary: true, button: 0, clientX: 60 + col * 100, clientY: 34 + row * 24});
  const clickCell = (container: HTMLElement, row: number, col: number) => {
    const grid = getGrid(container); fireEvent.pointerDown(grid, {...point(row, col), buttons: 1}); fireEvent.pointerUp(grid, {...point(row, col), buttons: 0});
  };
  const dragCells = (container: HTMLElement, row: number, col: number, endRow: number, endCol: number) => {
    const grid = getGrid(container); fireEvent.pointerDown(grid, {...point(row, col), buttons: 1});
    fireEvent.pointerMove(grid, {...point(endRow, endCol), buttons: 1}); fireEvent.pointerUp(grid, {...point(endRow, endCol), buttons: 0});
  };
  const clipboardCommand = async (container: HTMLElement, user: ReturnType<typeof userEvent.setup>, command: "Copy" | "Cut" | "Paste") => {
    await user.click(within(container).getByRole("menuitem", {name: "Edit"}));
    await user.click(within(container).getByRole("menuitem", {name: new RegExp(`^${command}Ctrl`)}));
  };
  const rightClickCell = (container: HTMLElement, row: number, col: number) => fireEvent.contextMenu(getGrid(container), point(row, col));
  const rightClickRowHeader = (container: HTMLElement, row: number) => fireEvent.contextMenu(getGrid(container), {clientX: 10, clientY: 34 + row * 24});
  const rightClickColumnHeader = (container: HTMLElement, col: number) => fireEvent.contextMenu(getGrid(container), {clientX: 60 + col * 100, clientY: 10});
  it("labels absent font color Automatique and absent fill Sans couleur with concrete filter commands", async () => {
    await setCellInput(0, 0, "Header"); await setCellInput(1, 0, "Inherited"); await setCellInput(2, 0, "RGB");
    await execute({kind: "cells.format", sheetId, writes: [{row: 2, col: 0, format: {textColor: "#000000"}}]});
    await execute({kind: "filter.set", target: {kind: "range", sheetId}, range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, hasHeaders: true, criteria: {}});
    const view = mount("fr"); fireEvent.click(view.getByTestId("workbook-table-filter-0"));
    const dialog = view.getByRole("dialog"); fireEvent.click(within(dialog).getByTestId("workbook-table-filter-mode-color"));
    const fonts = within(within(dialog).getByRole("group", {name: "Couleur du texte"}));
    const fills = within(within(dialog).getByRole("group", {name: "Couleur de cellule"}));
    expect(fonts.getAllByRole("radio")).toHaveLength(2); expect(fills.getAllByRole("radio")).toHaveLength(1);
    expect(fills.getByRole("radio", {name: "Sans couleur"})).toBeTruthy();
    fireEvent.click(fonts.getByRole("radio", {name: "Automatique"}));
    await waitFor(() => expect(getActiveSheet().filteredRows).toEqual({2: true}));
    expect(getActiveSheet().filters.default.criteria).toEqual({0: {type: "color", target: "textColor"}});
    expect(session.snapshot().workbook.document().sheets[sheetId].cells).toHaveLength(3);
  });

  it("returns focus to the grid after applying a toolbar dropdown command", async () => {
    const user = userEvent.setup();
    const {container} = mount();
    const grid = within(document.body).getByTestId("workbook-grid");

    const before = session.snapshot();
    await user.selectOptions(within(container).getByRole("combobox", {name: "Font family"}), "Georgia, serif");

    await waitFor(() => {
      expect(grid).toBe(document.activeElement);
    });

    expect(cell(0, 0)?.format?.fontFamily).toBe("Georgia, serif");
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    await user.click(within(document.body).getByRole("button", { name: "Undo" }));
    await waitFor(() => {
      expect(grid).toBe(document.activeElement);
    });

    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await clipboardCommand(container, user, "Copy");
    await waitFor(() => {
      expect(grid).toBe(document.activeElement);
    });
  });

  it("hides rows from the row context menu and can show adjacent hidden rows", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    rightClickRowHeader(container, 2);
    let menu = await within(document.body).findByRole("menu", { name: "Row actions" });
    const before = session.snapshot();
    await user.click(within(menu).getByRole("menuitem", { name: "Hide rows" }));

    await waitFor(() => {
      const state = session.snapshot();
      expect(getActiveSheet().hiddenRows?.[2]).toBe(true);
      expect(state.selection.ranges[0]).toEqual({whole: "rows",
        start: { row: 3, col: 0 },
        end: { row: 3, col: 9 },
      });
    });

    rightClickRowHeader(container, 2);
    menu = await within(document.body).findByRole("menu", { name: "Row actions" });
    expect(within(menu).getByRole("menuitem", { name: "Show hidden rows" })).toBeTruthy();
    await user.click(within(menu).getByRole("menuitem", { name: "Show hidden rows" }));

    await waitFor(() => {
      const state = session.snapshot();
      expect(getActiveSheet().hiddenRows?.[2]).toBeUndefined();
      expect(state.selection.ranges[0]).toEqual({whole: "rows",
        start: { row: 3, col: 0 },
        end: { row: 3, col: 9 },
      });
    });
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 2);
    await act(async () => {await session.undo(); await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  });

  it("hides columns from the column context menu and can show adjacent hidden columns", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    rightClickColumnHeader(container, 2);
    let menu = await within(document.body).findByRole("menu", { name: "Column actions" });
    const before = session.snapshot();
    await user.click(within(menu).getByRole("menuitem", { name: "Hide columns" }));

    await waitFor(() => {
      const state = session.snapshot();
      expect(getActiveSheet().hiddenColumns).toEqual({2: true});
      expect(state.selection.ranges).toHaveLength(1);
      expect(state.selection.ranges[0]).toEqual({whole: "columns",
        start: { row: 0, col: 3 },
        end: { row: 19, col: 3 },
      });
      // Publication precedes the menu command's focus and dismissal callbacks.
      // Finish that UI transition before opening the next context menu.
      expect(within(document.body).queryByRole("menu", { name: "Column actions" })).toBeNull();
      expect(document.activeElement).toBe(getGrid(container));
    });

    rightClickColumnHeader(container, 2);
    menu = await within(document.body).findByRole("menu", { name: "Column actions" });
    expect(within(menu).getByRole("menuitem", { name: "Show hidden columns" })).toBeTruthy();
    await user.click(within(menu).getByRole("menuitem", { name: "Show hidden columns" }));

    await waitFor(() => {
      const state = session.snapshot();
      expect(getActiveSheet().hiddenColumns ?? {}).toEqual({});
      expect(state.selection.ranges).toHaveLength(1);
      expect(state.selection.ranges[0]).toEqual({whole: "columns",
        start: { row: 0, col: 3 },
        end: { row: 19, col: 3 },
      });
    });
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 2);
    await act(async () => {await session.undo(); await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  });

  it("adapts filter condition operators to the column value type", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await execute({kind: "workbook.setSettings", settings: {locale: "fr-FR", decimalSeparator: ",", thousandsSeparator: "."}});
      await setCellInput(0, 0, "Product");
      await setCellInput(0, 1, "Amount");
      await setCellInput(1, 0, "P1");
      await setCellInput(1, 1, "1,5");
      await setCellInput(2, 0, "P2");
      await setCellInput(2, 1, "3");
      await setCellInput(3, 0, "P3");
      await setCellInput(3, 1, "12,5");
      setSelection({ row: 0, col: 0 }, { row: 3, col: 1 });
    });

    rightClickCell(container, 1, 0);
    const menu = await within(document.body).findByRole("menu", { name: "Cell actions" });
    await user.click(within(contextSubmenu(menu, "Filter")).getByRole("menuitem", { name: "Create filter" }));

    await waitFor(() => {
      expect(within(container).getByTestId("workbook-table-filter-0")).toBeTruthy();
      expect(within(container).getByTestId("workbook-table-filter-1")).toBeTruthy();
    });

    await user.click(within(container).getByTestId("workbook-table-filter-0"));
    const productDialog = within(document.body).getByRole("dialog", { name: "Filter Product" });
    await user.click(within(productDialog).getByTestId("workbook-table-filter-mode-conditions"));
    const productOperator = within(productDialog).getByTestId(
      "workbook-table-filter-condition-0-operator",
    ) as HTMLSelectElement;
    const productOperatorLabels = [...productOperator.options].map((option) => option.textContent);
    expect(productOperatorLabels).toContain("Begins with");
    expect(productOperatorLabels).not.toContain("Greater than");

    await user.keyboard("{Escape}");
    await waitFor(() => {
      expect(within(document.body).queryByRole("dialog", { name: "Filter Product" })).toBeNull();
    });

    await user.click(within(container).getByTestId("workbook-table-filter-1"));
    const amountDialog = within(document.body).getByRole("dialog", { name: "Filter Amount" });
    const before = session.snapshot();
    await user.click(within(amountDialog).getByTestId("workbook-table-filter-mode-conditions"));
    const amountOperator = within(amountDialog).getByTestId(
      "workbook-table-filter-condition-0-operator",
    ) as HTMLSelectElement;
    const amountOperatorLabels = [...amountOperator.options].map((option) => option.textContent);
    expect(amountOperatorLabels).toContain("Greater than");
    expect(amountOperatorLabels).toContain("Blanks");
    expect(amountOperatorLabels).not.toContain("Begins with");

    await user.selectOptions(amountOperator, "greaterThan");
    const amountValueInput = within(amountDialog).getByTestId("workbook-table-filter-condition-0-value") as HTMLInputElement;
    expect(amountValueInput.type).toBe("text");
    expect(amountValueInput.value).toBe("");
    fireEvent.change(amountValueInput, { target: { value: "2,5" } });
    expect(amountValueInput.value).toBe("2,5");
    expect(session.snapshot().workbook.settings.decimalSeparator).toBe(",");
    expect(session.snapshot().workbook.settings.thousandsSeparator).toBe(".");

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.filters.default?.criteria[1]).toEqual({ type: "greaterThan", value: 2.5 });
      expect(sheet.filteredRows).toEqual({ 1: true });
    });
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  });

  it("filters an explicit filter range by fill color from the header button menu", async () => {
    const user = userEvent.setup();

    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Status");
      await setCellInput(1, 0, "P1");
      await setCellInput(2, 0, "P2");
      await setCellInput(3, 0, "P3");

      setSelection({ row: 1, col: 0 }, { row: 1, col: 0 });
      await formatSelectedCells({ bgColor: "#34A853" });
      setSelection({ row: 3, col: 0 }, { row: 3, col: 0 });
      await formatSelectedCells({ bgColor: "#34A853" });
      setSelection({ row: 0, col: 0 }, { row: 3, col: 0 });
    });

    rightClickCell(container, 1, 0);
    const menu = await within(document.body).findByRole("menu", { name: "Cell actions" });
    await user.click(within(contextSubmenu(menu, "Filter")).getByRole("menuitem", { name: "Create filter" }));

    await waitFor(() => {
      expect(within(container).getByTestId("workbook-table-filter-0")).toBeTruthy();
    });

    await user.click(within(container).getByTestId("workbook-table-filter-0"));
    const filterDialog = within(document.body).getByRole("dialog", { name: "Filter Status" });
    const before = session.snapshot();
    await user.click(within(filterDialog).getByTestId("workbook-table-filter-mode-color"));
    expect(within(filterDialog).getByTestId("workbook-table-filter-color-bgColor-1")).toBeTruthy();
    await user.click(within(filterDialog).getByTestId("workbook-table-filter-mode-values"));
    expect(within(filterDialog).queryByTestId("workbook-table-filter-color-bgColor-1")).toBeNull();
    await user.click(within(filterDialog).getByTestId("workbook-table-filter-mode-color"));
    const textColors = within(filterDialog).getByRole("group", {name: "Text color"});
    expect(within(textColors).getAllByRole("radio")).toHaveLength(1);
    expect(within(textColors).getByRole("radio", {name: "Automatic"})).toBeTruthy();
    await user.click(within(filterDialog).getByRole("radio", {name: "#34a853"}));

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.filters.default?.criteria[0]).toEqual({
        type: "color",
        target: "bgColor",
        color: "#34a853",
      });
      expect(sheet.filteredRows).toEqual({ 2: true });
    });
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  });

  it("opens and applies filter colors with the keyboard", async () => {
    const user = userEvent.setup();

    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Status");
      await setCellInput(1, 0, "P1");
      await setCellInput(2, 0, "P2");
      await setCellInput(3, 0, "P3");

      setSelection({ row: 1, col: 0 }, { row: 1, col: 0 });
      await formatSelectedCells({ bgColor: "#34A853" });
      setSelection({ row: 0, col: 0 }, { row: 3, col: 0 });
    });

    rightClickCell(container, 1, 0);
    const menu = await within(document.body).findByRole("menu", { name: "Cell actions" });
    await user.click(within(contextSubmenu(menu, "Filter")).getByRole("menuitem", { name: "Create filter" }));

    await waitFor(() => {
      expect(within(container).getByTestId("workbook-table-filter-0")).toBeTruthy();
    });

    await user.click(within(container).getByTestId("workbook-table-filter-0"));
    const filterDialog = within(document.body).getByRole("dialog", { name: "Filter Status" });
    const before = session.snapshot();
    await user.keyboard("{ArrowDown}{Home}{ArrowDown}{ArrowDown}{ArrowDown}{ArrowDown}{ArrowDown}");
    const filterColorTrigger = within(filterDialog).getByTestId("workbook-table-filter-mode-color");
    expect(document.activeElement).toBe(filterColorTrigger);
    await user.keyboard("{Enter}");
    expect(filterColorTrigger.getAttribute("aria-pressed")).toBe("true");
    await user.keyboard("{ArrowDown}{ArrowDown}{ArrowDown}");
    const colorOption = within(filterDialog).getByRole("radio", {name: "#34a853"});
    expect(document.activeElement).toBe(colorOption);
    await user.keyboard("{Enter}");
    await waitFor(() => {
      expect(getActiveSheet().filters.default?.criteria[0]).toEqual({type: "color", target: "bgColor", color: "#34a853"});
      expect(getActiveSheet().filteredRows).toEqual({2: true, 3: true});
    });
    await user.keyboard("{Escape}");
    expect(within(document.body).queryByRole("dialog", {name: "Filter Status"})).toBeNull();
    expect(document.activeElement).toBe(within(container).getByTestId("workbook-table-filter-0"));
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  });

  it("sorts an explicit filter range by fill color from the header button menu", async () => {
    const user = userEvent.setup();

    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Status");
      await setCellInput(1, 0, "Pending");
      await setCellInput(2, 0, "Open");
      await setCellInput(3, 0, "Closed");

      setSelection({ row: 2, col: 0 }, { row: 2, col: 0 });
      await formatSelectedCells({ bgColor: "#34A853" });
      setSelection({ row: 0, col: 0 }, { row: 3, col: 0 });
    });

    rightClickCell(container, 1, 0);
    const menu = await within(document.body).findByRole("menu", { name: "Cell actions" });
    await user.click(within(contextSubmenu(menu, "Filter")).getByRole("menuitem", { name: "Create filter" }));

    await waitFor(() => {
      expect(within(container).getByTestId("workbook-table-filter-0")).toBeTruthy();
    });

    await user.click(within(container).getByTestId("workbook-table-filter-0"));
    const filterDialog = within(document.body).getByRole("dialog", { name: "Filter Status" });
    const before = session.snapshot();
    await user.click(within(filterDialog).getByTestId("workbook-table-filter-mode-color"));
    await user.click(within(filterDialog).getByTestId("workbook-table-sort-color-bgColor-1"));

    await waitFor(() => {
      expect(cell(1, 0)?.input).toBe("Open");
      expect(cell(1, 0)?.format?.bgColor).toBe("#34a853");
    });

    await user.click(within(container).getByTestId("workbook-table-filter-0"));
    const reopenedDialog = within(document.body).getByRole("dialog", { name: "Filter Status" });
    expect(within(container).getByTestId("workbook-table-filter-0").getAttribute("data-sorted")).toBe("true");
    await user.click(within(reopenedDialog).getByTestId("workbook-table-filter-mode-color"));
    expect(within(reopenedDialog).getByTestId("workbook-table-sort-color-bgColor-1")).toBeTruthy();
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  });

  it("sorts an explicit filter range from the header button menu", async () => {
    const user = userEvent.setup();

    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Status");
      await setCellInput(0, 1, "Amount");
      await setCellInput(1, 0, "Pending");
      await setCellInput(1, 1, "30");
      await setCellInput(2, 0, "Open");
      await setCellInput(2, 1, "10");
      await setCellInput(3, 0, "Closed");
      await setCellInput(3, 1, "20");
      setSelection({ row: 0, col: 0 }, { row: 3, col: 1 });
    });

    rightClickCell(container, 2, 0);
    const menu = await within(document.body).findByRole("menu", { name: "Cell actions" });
    await user.click(within(contextSubmenu(menu, "Filter")).getByRole("menuitem", { name: "Create filter" }));

    await waitFor(() => {
      expect(within(container).getByTestId("workbook-table-filter-0")).toBeTruthy();
    });

    await user.click(within(container).getByTestId("workbook-table-filter-0"));
    const filterDialog = within(document.body).getByRole("dialog", { name: "Filter Status" });
    const before = session.snapshot();
    await user.click(within(filterDialog).getByRole("button", { name: "Ascending" }));

    await waitFor(() => {
      expect(cell(1, 0)?.input).toBe("Closed");
      expect(cell(2, 0)?.input).toBe("Open");
      expect(cell(3, 0)?.input).toBe("Pending");
      expect([1, 2, 3].map(row => cell(row, 1)?.input)).toEqual(["20", "10", "30"]);
    });
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  });

  it("auto-applies compound text filters from the header button menu", async () => {
    const user = userEvent.setup();

    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Status");
      await setCellInput(1, 0, "P1");
      await setCellInput(2, 0, "Q1");
      await setCellInput(3, 0, "P2");
      await setCellInput(4, 0, "R3");
      setSelection({ row: 0, col: 0 }, { row: 4, col: 0 });
    });

    rightClickCell(container, 1, 0);
    const menu = await within(document.body).findByRole("menu", { name: "Cell actions" });
    await user.click(within(contextSubmenu(menu, "Filter")).getByRole("menuitem", { name: "Create filter" }));

    await waitFor(() => {
      expect(within(container).getByTestId("workbook-table-filter-0")).toBeTruthy();
    });

    await user.click(within(container).getByTestId("workbook-table-filter-0"));
    const filterDialog = within(document.body).getByRole("dialog", { name: "Filter Status" });
    const before = session.snapshot();
    expect(within(filterDialog).queryByTestId("workbook-table-filter-condition-0-operator")).toBeNull();
    await user.click(within(filterDialog).getByTestId("workbook-table-filter-mode-conditions"));

    await user.selectOptions(
      within(filterDialog).getByTestId("workbook-table-filter-condition-0-operator"),
      "beginsWith",
    );
    await user.type(within(filterDialog).getByTestId("workbook-table-filter-condition-0-value"), "P");

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.filters.default?.criteria[0]).toEqual({ type: "beginsWith", value: "P" });
      expect(sheet.filteredRows).toEqual({ 2: true, 4: true });
    });

    await user.selectOptions(within(filterDialog).getByTestId("workbook-table-filter-relation"), "or");
    await user.selectOptions(
      within(filterDialog).getByTestId("workbook-table-filter-condition-1-operator"),
      "endsWith",
    );
    await user.type(within(filterDialog).getByTestId("workbook-table-filter-condition-1-value"), "3");

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.filters.default?.criteria[0]).toEqual({
        type: "compound",
        operator: "or",
        criteria: [
          { type: "beginsWith", value: "P" },
          { type: "endsWith", value: "3" },
        ],
      });
      expect(sheet.filteredRows).toEqual({ 2: true });
    });
    const after = session.snapshot();
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 2);
    await act(async () => {await session.undo(); await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  });

  it("keeps the filter menu open for checklist scrolling and closes for grid scrolling", async () => {
    const user = userEvent.setup();

    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Status");
      await setCellInput(1, 0, "Open");
      await setCellInput(2, 0, "Closed");
      await setCellInput(3, 0, "Pending");
      setSelection({ row: 0, col: 0 }, { row: 3, col: 0 });
    });

    rightClickCell(container, 1, 0);
    const contextMenu = await within(document.body).findByRole("menu", { name: "Cell actions" });
    await user.click(within(contextSubmenu(contextMenu, "Filter")).getByRole("menuitem", { name: "Create filter" }));
    const trigger = await within(container).findByTestId("workbook-table-filter-0");
    await user.click(trigger);

    const filterDialog = within(document.body).getByRole("dialog", { name: "Filter Status" });
    const selectAll = within(filterDialog).getByTestId("workbook-table-filter-all");
    const checklistScroller = selectAll.closest("label")?.parentElement;
    expect(checklistScroller).toBeInstanceOf(HTMLElement);

    const before = session.snapshot();
    fireEvent.wheel(checklistScroller!, {deltaY: 24});
    fireEvent.scroll(checklistScroller!);
    expect(within(document.body).getByRole("dialog", { name: "Filter Status" })).toBe(filterDialog);

    fireEvent.scroll(getGrid(container));
    await waitFor(() => {
      expect(within(document.body).queryByRole("dialog", { name: "Filter Status" })).toBeNull();
    });
    await user.click(trigger);
    fireEvent.wheel(getGrid(container), {deltaY: 12});
    await waitFor(() => expect(within(document.body).queryByRole("dialog", {name: "Filter Status"})).toBeNull());
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
    expect(session.snapshot().selection).toEqual(before.selection);
  });

  it("supports keyboard navigation inside the filter header menu", async () => {
    const user = userEvent.setup();

    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Status");
      await setCellInput(1, 0, "Open");
      await setCellInput(2, 0, "Closed");
      await setCellInput(3, 0, "Pending");
      setSelection({ row: 0, col: 0 }, { row: 3, col: 0 });
    });

    rightClickCell(container, 1, 0);
    const menu = await within(document.body).findByRole("menu", { name: "Cell actions" });
    await user.click(within(contextSubmenu(menu, "Filter")).getByRole("menuitem", { name: "Create filter" }));

    await waitFor(() => {
      expect(within(container).getByTestId("workbook-table-filter-0")).toBeTruthy();
    });

    const trigger = within(container).getByTestId("workbook-table-filter-0");
    await user.click(trigger);
    const filterDialog = within(document.body).getByRole("dialog", { name: "Filter Status" });
    const search = within(filterDialog).getByRole("searchbox", { name: "Search values for Status" });
    await waitFor(() => {
      expect(document.activeElement).toBe(search);
    });

    await user.keyboard("{ArrowDown}");
    const selectAll = within(filterDialog).getByTestId("workbook-table-filter-all");
    expect(document.activeElement).toBe(selectAll);

    await user.keyboard("{ArrowDown}");
    const closed = within(filterDialog).getByRole("checkbox", { name: "Closed" }) as HTMLInputElement;
    expect(document.activeElement).toBe(closed);

    const before = session.snapshot();
    await user.keyboard("{Enter}");
    await waitFor(() => {
      expect(closed.checked).toBe(false);
      expect(getActiveSheet().filteredRows).toEqual({2: true});
      expect(getActiveSheet().filters.default?.criteria[0]).toEqual({
        type: "oneOf",
        values: ["Open", "Pending"],
        includeBlank: false,
      });
    });

    await waitFor(() => expect(within(filterDialog).getByRole("button", {name: "Apply"}).hasAttribute("disabled")).toBe(false));
    await user.keyboard("{ArrowUp}");
    expect(document.activeElement).toBe(selectAll);

    await user.keyboard("{Home}");
    const ascending = within(filterDialog).getByRole("button", { name: "Ascending" });
    expect(document.activeElement).toBe(ascending);

    await user.keyboard("{End}");
    const apply = within(filterDialog).getByRole("button", { name: "Apply" });
    expect(document.activeElement).toBe(apply);

    await user.tab();
    expect(document.activeElement).toBe(ascending);
    await user.tab({shift: true});
    expect(document.activeElement).toBe(apply);

    await user.keyboard("{Escape}");
    await waitFor(() => {
      expect(within(document.body).queryByRole("dialog", { name: "Filter Status" })).toBeNull();
      expect(document.activeElement).toBe(trigger);
    });
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  });

  it("filters by the selected cell value from the cell context menu and clears the filter", async () => {
    const user = userEvent.setup();

    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Status");
      await setCellInput(1, 0, "Open");
      await setCellInput(2, 0, "Closed");
      await setCellInput(3, 0, "Open");
      setActiveCell({ row: 2, col: 0 });
    });

    const before = session.snapshot();
    rightClickCell(container, 2, 0);
    let menu = await within(document.body).findByRole("menu", { name: "Cell actions" });
    await user.click(within(contextSubmenu(menu, "Filter")).getByRole("menuitem", { name: "Filter by cell value" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.filters.default?.criteria[0]).toEqual({ type: "equals", value: "Closed" });
      expect(sheet.filteredRows).toEqual({ 1: true, 3: true });
    });

    rightClickCell(container, 0, 0);
    menu = await within(document.body).findByRole("menu", { name: "Cell actions" });
    await user.click(within(contextSubmenu(menu, "Filter")).getByRole("menuitem", { name: "Clear filter" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.filters).toEqual({});
      expect(sheet.filteredRows).toEqual({});
    });
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 2);
    await act(async () => {for (let index = 0; index < 2; index++) await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  });

  it("filters the local current region instead of the whole used range from a single cell", async () => {
    const user = userEvent.setup();
    controller.dispose(); session.dispose();
    session = createWorkbookSession({rows: 40, cols: 10}, onError); controller = new WorkbookInteractionController(session, onError);

    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Scenario");
      await setCellInput(1, 0, "Keep me");
      await setCellInput(2, 0, "Also keep me");

      await setCellInput(21, 5, "P1");
      await setCellInput(21, 6, "12");
      await setCellInput(22, 5, "P3");
      await setCellInput(22, 6, "44");
      await setCellInput(23, 5, "P1");
      await setCellInput(23, 6, "55");
      await setCellInput(24, 5, "P2");
      await setCellInput(24, 6, "66");
      await setCellInput(25, 5, "P3");
      await setCellInput(25, 6, "77");
      await setCellInput(26, 5, "P1");
      await setCellInput(26, 6, "9");
      setActiveCell({ row: 23, col: 5 });
    });

    const before = session.snapshot();
    rightClickCell(container, 23, 5);
    const menu = await within(document.body).findByRole("menu", { name: "Cell actions" });
    await user.click(within(contextSubmenu(menu, "Filter")).getByRole("menuitem", { name: "Filter by cell value" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.filters.default?.range).toEqual({
        start: { row: 21, col: 5 },
        end: { row: 26, col: 6 },
      });
      expect(sheet.filters.default?.criteria[5]).toEqual({ type: "equals", value: "P1" });
      expect(sheet.filteredRows).toEqual({ 22: true, 24: true, 25: true });
    });
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    await act(async () => {for (let index = 0; index < 1; index++) await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  });

  it("creates a filter from the selected range and filters from the header button menu", async () => {
    const user = userEvent.setup();

    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Status");
      await setCellInput(0, 1, "Amount");
      await setCellInput(1, 0, "Open");
      await setCellInput(1, 1, "10");
      await setCellInput(2, 0, "Closed");
      await setCellInput(2, 1, "20");
      await setCellInput(3, 0, "Pending");
      await setCellInput(3, 1, "30");
      await setCellInput(4, 0, "Open");
      await setCellInput(4, 1, "40");
      setSelection({ row: 0, col: 0 }, { row: 4, col: 1 });
    });

    const before = session.snapshot();
    rightClickCell(container, 2, 0);
    let menu = await within(document.body).findByRole("menu", { name: "Cell actions" });
    await user.click(within(contextSubmenu(menu, "Filter")).getByRole("menuitem", { name: "Create filter" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.filters.default?.range).toEqual({
        start: { row: 0, col: 0 },
        end: { row: 4, col: 1 },
      });
      expect(sheet.filters.default?.criteria).toEqual({});
      expect(within(container).getByTestId("workbook-table-filter-0")).toBeTruthy();
      expect(within(container).getByTestId("workbook-table-filter-1")).toBeTruthy();
      expect(within(container).getByTestId("workbook-table-filter-0").getAttribute("aria-haspopup")).toBe("dialog");
      expect(within(container).getByTestId("workbook-table-filter-1").getAttribute("aria-haspopup")).toBe("dialog");
    });

    await user.click(within(container).getByTestId("workbook-table-filter-0"));
    let filterDialog = within(document.body).getByRole("dialog", { name: "Filter Status" });
    const search = within(filterDialog).getByRole("searchbox", { name: "Search values for Status" });
    await user.type(search, "pend");
    expect(within(filterDialog).getByRole("checkbox", { name: /Pending/ })).toBeTruthy();
    expect(within(filterDialog).queryByRole("checkbox", { name: /Closed/ })).toBeNull();

    await user.clear(search);
    await user.click(within(filterDialog).getByTestId("workbook-table-filter-auto-apply"));

    await user.click(within(filterDialog).getByRole("checkbox", { name: /Open/ }));
    await user.click(within(filterDialog).getByRole("checkbox", { name: /Pending/ }));
    await user.click(within(filterDialog).getByRole("button", { name: "Apply" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.filters.default?.criteria[0]).toEqual({ type: "equals", value: "Closed" });
      expect(sheet.filteredRows).toEqual({ 1: true, 3: true, 4: true });
    });

    await user.click(within(container).getByTestId("workbook-table-filter-0"));
    filterDialog = within(document.body).getByRole("dialog", { name: "Filter Status" });
    await user.click(within(filterDialog).getByRole("button", { name: "Clear filter" }));

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.filters.default?.criteria).toEqual({});
      expect(sheet.filteredRows).toEqual({});
    });
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 3);
    await act(async () => {for (let index = 0; index < 3; index++) await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  });

  it("pastes values from the row context menu using the row anchor", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "=1+1");
      await setCellInput(0, 1, "=2+2");
      setSelection({ row: 0, col: 0 }, { row: 0, col: 1 });
    });

    rightClickCell(container, 0, 0);
    await user.click(await within(document.body).findByRole("menuitem", { name: "Copy" }));

    const before = session.snapshot();
    rightClickRowHeader(container, 2);
    const menu = await within(document.body).findByRole("menu", { name: "Row actions" });
    const pasteSpecialMenu = contextSubmenu(menu, "Paste special");
    fireEvent.click(within(pasteSpecialMenu).getByRole("menuitem", { name: "Values" }));

    await waitFor(() => {
      const state = session.snapshot();
      expect(cell(2, 0)?.input).toBe("2");
      expect(cell(2, 1)?.input).toBe("4");
      expect(state.selection.ranges[0]).toEqual({
        start: { row: 2, col: 0 },
        end: { row: 2, col: 1 },
      });
    });
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  });

  it("pastes into a selected column from the column context menu using the column anchor", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "20");
      await setCellInput(1, 0, "30");
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
    });

    rightClickCell(container, 0, 0);
    await user.click(await within(document.body).findByRole("menuitem", { name: "Copy" }));

    const before = session.snapshot();
    rightClickColumnHeader(container, 2);
    const menu = await within(document.body).findByRole("menu", { name: "Column actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Paste" }));

    await waitFor(() => {
      const state = session.snapshot();
      expect(cell(0, 2)?.input).toBe("20");
      expect(cell(1, 2)?.input).toBe("30");
      expect(state.selection.ranges[0]).toEqual({
        start: { row: 0, col: 2 },
        end: { row: 1, col: 2 },
      });
    });
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  });

  it("shows column paste special options including column widths", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "20");
      await setCellInput(1, 0, "30");
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
    });

    rightClickCell(container, 0, 0);
    await user.click(await within(document.body).findByRole("menuitem", { name: "Copy" }));

    rightClickColumnHeader(container, 2);
    const menu = await within(document.body).findByRole("menu", { name: "Column actions" });
    const pasteSpecialMenu = contextSubmenu(menu, "Paste special");

    expect(within(pasteSpecialMenu).getByRole("menuitem", { name: "Values" })).toBeTruthy();
    expect(within(pasteSpecialMenu).getByRole("menuitem", { name: "Formats" })).toBeTruthy();
    expect(within(pasteSpecialMenu).getByRole("menuitem", { name: "Formulas" })).toBeTruthy();
    expect(within(pasteSpecialMenu).getByRole("menuitem", { name: "Validation" })).toBeTruthy();
    expect(within(pasteSpecialMenu).getByRole("menuitem", { name: "Column widths" })).toBeTruthy();
  });

  it("shows a column-scoped menu when right-clicking inside a selected whole column", async () => {

    const { container } = mount();

    await act(async () => {
      await session.selectHeader(sheetId, {kind: "column", index: 1});
    });

    const before = session.snapshot();
    rightClickCell(container, 5, 1);
    const menu = await within(document.body).findByRole("menu", { name: "Column actions" });
    expect(within(menu).getByRole("menuitem", { name: "Cut" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Copy" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Paste" })).toBeTruthy();
    expect(within(menu).getByRole("group", { name: "Paste special" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Hide columns" })).toBeTruthy();
    expect(within(menu).queryByRole("menuitem", { name: "Insert rows above" })).toBeNull();
    expect(within(menu).getByRole("menuitem", { name: "Insert columns left" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Clear content" })).toBeTruthy();
    expect(session.snapshot().selection).toEqual(before.selection);
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
  });

  it("shows a row-scoped menu when right-clicking inside a selected whole row", async () => {

    const { container } = mount();

    await act(async () => {
      await session.selectHeader(sheetId, {kind: "row", index: 4});
    });

    const before = session.snapshot();
    rightClickCell(container, 4, 3);
    const menu = await within(document.body).findByRole("menu", { name: "Row actions" });
    expect(within(menu).getByRole("menuitem", { name: "Cut" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Copy" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Paste" })).toBeTruthy();
    expect(within(menu).getByRole("group", { name: "Paste special" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Hide rows" })).toBeTruthy();
    expect(within(menu).queryByRole("menuitem", { name: "Insert columns left" })).toBeNull();
    expect(within(menu).getByRole("menuitem", { name: "Insert rows above" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Clear content" })).toBeTruthy();
    expect(session.snapshot().selection).toEqual(before.selection);
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
  });

  it("copies a selected row from the row context menu", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(1, 0, "20");
      await setCellInput(1, 1, "30");
    });

    rightClickRowHeader(container, 1);
    const menu = await within(document.body).findByRole("menu", { name: "Row actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Copy" }));

    expect(session.snapshot().clipboard).toMatchObject({mode: "copy", sheetId,
      range: {start: {row: 1, col: 0}, end: {row: 1, col: 9}}, rows: 1, cols: 10});
    expect(clipboardValues.get("text/plain")?.split("\t").slice(0, 2)).toEqual(["20", "30"]);
    const before = session.snapshot();
    rightClickRowHeader(container, 3);
    await user.click(await within(document.body).findByRole("menuitem", {name: "Paste"}));
    await waitFor(() => {expect(cell(3, 0)?.input).toBe("20"); expect(cell(3, 1)?.input).toBe("30");});
    expect(cell(1, 0)?.input).toBe("20"); expect(cell(1, 1)?.input).toBe("30");
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());

  });

  it("cuts a selected column from the column context menu", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 1, "20");
      await setCellInput(1, 1, "30");
    });

    rightClickColumnHeader(container, 1);
    const menu = await within(document.body).findByRole("menu", { name: "Column actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Cut" }));

    expect(session.snapshot().clipboard).toMatchObject({mode: "cut", sheetId,
      range: {start: {row: 0, col: 1}, end: {row: 19, col: 1}}, rows: 20, cols: 1});
    expect(clipboardValues.get("text/plain")?.split(/\r?\n/).slice(0, 2)).toEqual(["20", "30"]);
    const before = session.snapshot();
    rightClickColumnHeader(container, 3);
    await user.click(await within(document.body).findByRole("menuitem", {name: "Paste"}));
    await waitFor(() => {expect(cell(0, 3)?.input).toBe("20"); expect(cell(1, 3)?.input).toBe("30");});
    expect(cell(0, 1)).toBeUndefined(); expect(cell(1, 1)).toBeUndefined();
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());

  });

  it("pastes into a selected row from the row context menu using the row anchor", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "20");
      await setCellInput(0, 1, "30");
      setSelection({ row: 0, col: 0 }, { row: 0, col: 1 });
    });

    rightClickCell(container, 0, 0);
    await user.click(await within(document.body).findByRole("menuitem", { name: "Copy" }));

    rightClickRowHeader(container, 2);
    const menu = await within(document.body).findByRole("menu", { name: "Row actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Paste" }));

    await waitFor(() => {
      const state = session.snapshot();
      expect(cell(2, 0)?.input).toBe("20");
      expect(cell(2, 1)?.input).toBe("30");
      expect(state.selection.ranges[0]).toEqual({
        start: { row: 2, col: 0 },
        end: { row: 2, col: 1 },
      });
    });
  });

  it("shows row paste special options without column widths", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "20");
      await setCellInput(0, 1, "30");
      setSelection({ row: 0, col: 0 }, { row: 0, col: 1 });
    });

    rightClickCell(container, 2, 0);
    await user.click(await within(document.body).findByRole("menuitem", { name: "Copy" }));

    rightClickRowHeader(container, 2);
    const menu = await within(document.body).findByRole("menu", { name: "Row actions" });
    const pasteSpecialMenu = contextSubmenu(menu, "Paste special");

    expect(within(pasteSpecialMenu).getByRole("menuitem", { name: "Values" })).toBeTruthy();
    expect(within(pasteSpecialMenu).getByRole("menuitem", { name: "Formats" })).toBeTruthy();
    expect(within(pasteSpecialMenu).getByRole("menuitem", { name: "Formulas" })).toBeTruthy();
    expect(within(pasteSpecialMenu).getByRole("menuitem", { name: "Validation" })).toBeTruthy();
    expect(within(pasteSpecialMenu).queryByRole("menuitem", { name: "Column widths" })).toBeNull();
  });

  it("shows a cell context menu with clear actions and structural actions", async () => {
    const user = userEvent.setup();

    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "=1+1");
    });

    rightClickCell(container, 0, 0);
    let menu = await within(document.body).findByRole("menu", { name: "Cell actions" });
    const clearMenu = contextSubmenu(menu, "Clear");
    expect(within(clearMenu).getByRole("menuitem", { name: "Clear content" })).toBeTruthy();
    expect(within(clearMenu).getByRole("menuitem", { name: "Clear formatting" })).toBeTruthy();
    expect(within(clearMenu).getByRole("menuitem", { name: "Clear all" })).toBeTruthy();
    const insertMenu = contextSubmenu(menu, "Insert");
    expect(within(insertMenu).getByRole("menuitem", { name: "Insert rows above" })).toBeTruthy();
    expect(within(insertMenu).getByRole("menuitem", { name: "Insert columns left" })).toBeTruthy();
    await user.click(within(menu).getByRole("menuitem", { name: "Copy" }));
    await waitFor(() => {
      expect(session.snapshot().clipboard?.mode).toBe("copy");
    });

    rightClickCell(container, 0, 1);
    await waitFor(() => {
      expect(session.snapshot().selection.activeCell).toEqual({ row: 0, col: 1 });
    });

    menu = await within(document.body).findByRole("menu", { name: "Cell actions" });
    const pasteSpecialMenu = contextSubmenu(menu, "Paste special");
    fireEvent.click(within(pasteSpecialMenu).getByRole("menuitem", { name: "Values" }));

    await waitFor(() => {
      expect(cell(0, 0)?.input).toBe("=1+1");
      expect(cell(0, 1)?.input).toBe("2");
    });

    rightClickCell(container, 0, 1);
    menu = await within(document.body).findByRole("menu", { name: "Cell actions" });
    await user.click(within(contextSubmenu(menu, "Clear")).getByRole("menuitem", { name: "Clear content" }));

    await waitFor(() => {
      expect(cell(0, 1)).toBeUndefined();
    });

    expect(within(document.body).queryByTestId("workbook-context-menu")).toBeNull();
  });

  it("inserts copied cells from the cell context menu", async () => {
    const user = userEvent.setup();

    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "10");
      await setCellInput(1, 0, "20");
      await setCellInput(0, 2, "Copied");
    });

    const before = session.snapshot();
    rightClickCell(container, 0, 2);
    await user.click(await within(document.body).findByRole("menuitem", { name: "Copy" }));

    rightClickCell(container, 0, 0);
    const menu = await within(document.body).findByRole("menu", { name: "Cell actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Insert copied cells, shift down" }));

    await waitFor(() => {
      expect(cell(0, 0)?.input).toBe("Copied");
      expect(cell(1, 0)?.input).toBe("10");
      expect(cell(2, 0)?.input).toBe("20");
    });
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  });

  it("opens a row header context menu with row insertion commands", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(1, 0, "20");
    });

    const before = session.snapshot();
    rightClickRowHeader(container, 1);
    const menu = await within(document.body).findByRole("menu", { name: "Row actions" });
    expect(within(menu).getByRole("menuitem", { name: "Cut" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Copy" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Paste" })).toBeTruthy();
    expect(within(menu).getByRole("group", { name: "Paste special" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Hide rows" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Group rows" })).toBeTruthy();
    expect(within(menu).queryByRole("menuitem", { name: "Insert columns left" })).toBeNull();
    expect(within(menu).getByRole("menuitem", { name: "Clear content" })).toBeTruthy();

    await user.click(within(menu).getByRole("menuitem", { name: "Insert rows above" }));

    await waitFor(() => {
      const state = session.snapshot();
      expect(cell(2, 0)?.input).toBe("20");
      expect(cell(1, 0)).toBeUndefined();
      expect(state.selection.ranges[0]).toEqual({whole: "rows",
        start: { row: 1, col: 0 },
        end: { row: 1, col: 9 },
      });
    });
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  });

  it("opens a column header context menu with column insertion commands", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 1, "20");
    });

    const before = session.snapshot();
    rightClickColumnHeader(container, 1);
    const menu = await within(document.body).findByRole("menu", { name: "Column actions" });
    expect(within(menu).getByRole("menuitem", { name: "Cut" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Copy" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Paste" })).toBeTruthy();
    expect(within(menu).getByRole("group", { name: "Paste special" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Hide columns" })).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: "Group columns" })).toBeTruthy();
    expect(within(menu).queryByRole("menuitem", { name: "Insert rows above" })).toBeNull();
    expect(within(menu).getByRole("menuitem", { name: "Clear content" })).toBeTruthy();

    await user.click(within(menu).getByRole("menuitem", { name: "Insert columns left" }));

    await waitFor(() => {
      const state = session.snapshot();
      expect(cell(0, 2)?.input).toBe("20");
      expect(cell(0, 1)).toBeUndefined();
      expect(state.selection.ranges[0]).toEqual({whole: "columns",
        start: { row: 0, col: 1 },
        end: { row: 19, col: 1 },
      });
    });
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  });

  it("keeps the clipboard overlay visible while navigating to a paste destination", async () => {
    const user = userEvent.setup(), {container} = mount(), grid = getGrid(container);
    await act(async () => {await setCellInput(0, 0, "Hello");});
    await clipboardCommand(container, user, "Copy");
    const before = session.snapshot();
    expectClipboardCanvas(container);
    fireEvent.keyDown(grid, {key: "ArrowRight"});
    expect(session.snapshot().selection.activeCell).toEqual({row: 0, col: 1});
    expectClipboardCanvas(container);
    clickCell(container, 2, 2);
    expect(session.snapshot().selection.activeCell).toEqual({row: 2, col: 2});
    expectClipboardCanvas(container);
    expect(session.snapshot().clipboard).toEqual(before.clipboard);
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
    await clipboardCommand(container, user, "Paste");
    await waitFor(() => expect(cell(2, 2)?.input).toBe("Hello"));
    expect(cell(0, 0)?.input).toBe("Hello");
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  });

  it("copies and pastes through the toolbar clipboard commands", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Hello");
    });

    clickCell(container, 0, 0);
    await clipboardCommand(container, user, "Copy");

    const before = session.snapshot().workbook.document();
    clickCell(container, 2, 2);
    await clipboardCommand(container, user, "Paste");

    await waitFor(() => {
      expect(cell(2, 2)?.input).toBe("Hello");
    });
    const after = session.snapshot().workbook.document();
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before);
    await act(async () => {await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(after);
  });

  it("paints formatting through the toolbar drag mode and cancels from the command finder", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Source A");
      await setCellInput(0, 1, "Source B");
      setActiveCell({ row: 0, col: 0 });
      await formatSelectedCells({ bold: true, displayFormat: "#,##0.00" });
      setActiveCell({ row: 0, col: 1 });
      await formatSelectedCells({ bgColor: "#ffee88", italic: true });
      setSelection({ row: 0, col: 0 }, { row: 0, col: 1 });
      await setCellInput(3, 3, "Keep A");
      await setCellInput(3, 4, "=D4&\" Keep B\"");
    });

    const before = session.snapshot().workbook.document(), undoDepth = session.snapshot().history.undoDepth;
    const formatPainter = within(container).getByTitle("Format painter");
    expect(formatPainter.getAttribute("data-testid")).toBe("workbook-format-painter");
    await user.click(formatPainter);

    await waitFor(() => {
      expect(formatPainter.getAttribute("aria-pressed")).toBe("true");
      expect(session.snapshot().formatPainter).not.toBeNull();
      expect(getGrid(container).style.cursor).toBe("crosshair");
    });

    dragCells(container, 3, 3, 4, 6);

    await waitFor(() => {
      expect(cell(3, 3)).toMatchObject({
        input: "Keep A",
        format: { bold: true, displayFormat: "#,##0.00" },
      });
      expect(cell(3, 4)).toMatchObject({
        input: "=D4&\" Keep B\"",
        format: { bgColor: "#ffee88", italic: true },
      });
      expect(cell(4, 5)?.format?.bold).toBe(true);
      expect(cell(4, 6)?.format?.bgColor).toBe("#ffee88");
      expect(formatPainter.getAttribute("aria-pressed")).toBe("false");
      expect(getGrid(container).style.cursor).not.toBe("crosshair");
      expect(controller.getState().cellSelectionPointerId).toBeNull();
    });

    const after = session.snapshot().workbook.document();
    expect(session.snapshot().history.undoDepth).toBe(undoDepth + 1);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before);
    await act(async () => {await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(after);

    act(() => setSelection({ row: 0, col: 0 }, { row: 0, col: 1 }));
    fireEvent.keyDown(document, { key: "/", altKey: true });
    const finder = within(document.body).getByRole("dialog", { name: "Command finder" });
    await user.type(
      within(finder).getByTestId("command-finder-input"),
      "format painter",
    );
    const finderCommand = within(finder).getByRole("option", { name: /^Format painter/ });
    expect(finderCommand.getAttribute("data-command-id")).toBe("format-painter");
    await user.click(finderCommand);
    expect(session.snapshot().formatPainter).not.toBeNull();

    fireEvent.keyDown(getGrid(container), { key: "Escape" });
    await waitFor(() => {
      expect(controller.getState().cellSelectionPointerId).toBeNull();
      expect(session.snapshot().formatPainter).toBeNull();
      expect(getGrid(container).style.cursor).not.toBe("crosshair");
    });
    expect(session.snapshot().workbook.document()).toEqual(after);
    expect(session.snapshot().history.undoDepth).toBe(undoDepth + 1);
  });

  it("writes an encoded blank cell for toolbar copy and cut", async () => {
    const user = userEvent.setup();
    const { container } = mount();

      clickCell(container, 0, 0);
      await clipboardCommand(container, user, "Copy");
      expect(clipboardValues.get("text/plain")).toBe('""');

      await clipboardCommand(container, user, "Cut");
      expect(clipboardValues.get("text/plain")).toBe('""');
      expect(execCommand).toHaveBeenCalledTimes(2);
      expect(session.snapshot().clipboard?.mode).toBe("cut");
  });

  it("runs paste special values from the Edit menu", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "10");
      await setCellInput(0, 1, "=A1*2");
    });

    clickCell(container, 0, 1);
    await clipboardCommand(container, user, "Copy");

    await act(async () => {
      await setCellInput(0, 0, "30");
    });

    clickCell(container, 2, 2);
    await user.click(appMenuItem(container, "paste-special-values"));

    await waitFor(() => {
      expect(cell(2, 2)?.input).toBe("20");
    });
  });

  it("runs paste special validation from the Edit menu without replacing content", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Allowed");
      await execute({kind: "dataValidation.create", sheetId, definition: {
        ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
        condition: {kind: "list", source: { kind: "literal", values: ["Allowed"] }},
        invalidBehavior: "reject",
        allowBlank: false,
      }});
      await setCellInput(2, 2, "Keep");
    });

    clickCell(container, 0, 0);
    await clipboardCommand(container, user, "Copy");
    clickCell(container, 2, 2);
    await user.click(appMenuItem(container, "paste-special-validation"));

    await waitFor(() => {
      expect(cell(2, 2)?.input).toBe("Keep");
      expect(session.snapshot().workbook.dataValidation(sheetId, { row: 2, col: 2 })?.rule.condition)
        .toMatchObject({
          kind: "list",
          source: { kind: "literal", values: ["Allowed"] },
        });
    });
  });

  it("runs paste special values from formulas with exact values and localized editor numbers", async () => {
    const user = userEvent.setup();
    await execute({kind: "workbook.setSettings", settings: {locale: "fr-FR", decimalSeparator: ","}});
    mockGridLayout();

    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "120000");
      await setCellInput(1, 0, "=A1/1,3");
      setSelection({ row: 1, col: 0 }, { row: 1, col: 0 });
      await formatSelectedCells({ displayFormat: "#,##0.00" });
    });

    clickCell(container, 1, 0);
    await clipboardCommand(container, user, "Copy");

    clickCell(container, 3, 0);
    await user.click(appMenuItem(container, "paste-special-values"));

    await waitFor(() => {
      const pasted = cell(3, 0);
      expect(session.snapshot().workbook.cellEditorInput(sheetId, {row: 3, col: 0})).toBe("92307,6923076923");
      expect(unwrapCellValue(pasted?.value ?? null)).toBe(92307.6923076923);
    });
  });

  it("creates and clears filters from the Data menu using the current region", async () => {
    mockGridLayout();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Status");
      await setCellInput(0, 1, "Amount");
      await setCellInput(1, 0, "Open");
      await setCellInput(1, 1, "10");
      await setCellInput(2, 0, "Closed");
      await setCellInput(2, 1, "20");
      await setCellInput(3, 0, "Pending");
      await setCellInput(3, 1, "30");
      setSelection({ row: 2, col: 1 }, { row: 2, col: 1 });
    });

    // The filter command has no toolbar slot; the Data menu shows Create or Clear for the current state.
    expect(appMenuItem(container, "create-filter").dataset.commandId).toBe("create-filter");
    fireEvent.keyDown(document, {key: "Escape"});
    runAppMenuCommand(container, "create-filter");

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.filters.default?.range).toEqual({
        start: { row: 0, col: 0 },
        end: { row: 3, col: 1 },
      });
      expect(within(container).getByTestId("workbook-table-filter-0")).toBeTruthy();
      expect(within(container).getByTestId("workbook-table-filter-1")).toBeTruthy();
    });

    const filtered = session.snapshot().workbook.document();
    expect(container.querySelector('[data-command-id="create-filter"]')).toBeNull();
    runAppMenuCommand(container, "clear-filter");

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.filters).toEqual({});
      expect(sheet.filteredRows).toEqual({});
    });
    const cleared = session.snapshot().workbook.document();
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(filtered);
    await act(async () => {await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(cleared);
  });

});

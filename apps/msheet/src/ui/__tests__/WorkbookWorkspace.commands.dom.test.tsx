// @vitest-environment jsdom
import {appMenuItem, contextSubmenu} from "./workbook-toolbar-test-helpers";
import {afterEach, beforeEach, describe, expect, it, vi} from "vitest";
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import {getWorkbookCellShiftDialogReadModel, createWorkbookSession, type WorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import type {WorkbookCommand} from "@msheet/workbook-runtime";
import type {CellCoord} from "@msheet/core";
import {unwrapCellValue} from "../../test-utils/cell-values";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {mockGridLayout} from "./grid-canvas-dom-test-harness";
vi.mock("../../store/spreadsheet-store", () => {throw Error("Current command tests must not load the legacy store.");});
describe("current workspace command entry points", () => {
  let session: WorkbookSession, controller: WorkbookInteractionController;
  const onError = vi.fn();
  beforeEach(() => {mockGridLayout(); session = createWorkbookSession({rows: 20, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, onError); controller = new WorkbookInteractionController(session, onError);});
  afterEach(() => {cleanup(); controller.dispose(); session.dispose(); expect(onError).not.toHaveBeenCalled(); onError.mockClear(); vi.restoreAllMocks(); localStorage.clear();});
  const mount = () => render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" onError={onError} viewport={{width: 1200, height: 800, scrollLeft: 0, scrollTop: 0}} />);
  const execute = async (command: WorkbookCommand) => expect((await session.execute(command)).status).toBe("committed");
  const setCellInput = (row: number, col: number, input: string) => execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row, col, input}]});
  const setSelection = (start: CellCoord, end: CellCoord) => session.select(session.snapshot().activeSheetId, {activeCell: start, ranges: [{start, end}]});
  const setActiveCell = (cell: CellCoord) => setSelection(cell, cell);
  const getCellData = (sheetId: string, row: number, col: number) => session.snapshot().workbook.cell(sheetId, {row, col});
  const getGrid = (container: HTMLElement) => within(container).getByTestId("workbook-grid");
  const getFormulaBarInput = (container: HTMLElement) => within(container).getByRole("textbox", {name: "Formula bar"}) as HTMLTextAreaElement;
  const openAppSubmenu = (container: HTMLElement, category: string, submenu: string) => {
    fireEvent.click(within(container).getByRole("menuitem", {name: category}));
    fireEvent.mouseEnter(within(container).getByRole("menuitem", {name: submenu}));
    return within(document.body).getByRole("menu", {name: submenu});
  };
  const clipboardOverlay = () => ({hasClipboard: session.snapshot().clipboard !== null, mode: session.snapshot().clipboard?.mode, visible: session.snapshot().clipboardOverlayVisible});
  const rightClickCell = (container: HTMLElement, row: number, col: number) => fireEvent.contextMenu(getGrid(container), {clientX: 60 + col * 100, clientY: 34 + row * 24});
  const rightClickRowHeader = (container: HTMLElement, row: number) => fireEvent.contextMenu(getGrid(container), {clientX: 10, clientY: 34 + row * 24});
  it("starts an editable AutoSum preview from Alt+= and keeps it out of the workbook until commit", async () => {
    await setCellInput(0, 0, "10"); await setCellInput(1, 0, "20"); setActiveCell({row: 2, col: 0});
    const before = session.snapshot(), {container} = mount();
    expect(fireEvent.keyDown(getGrid(container), {key: "≠", code: "Equal", altKey: true})).toBe(false);
    await waitFor(() => expect(session.snapshot().editing?.input).toBe("=SUM(A1:A2)"));
    expect(session.snapshot().selection).toEqual(before.selection);
    expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toEqual(before.history);
    expect(getCellData("sheet-1", 2, 0)).toBeUndefined();
    expect(controller.getState().keyboardTarget).toBe("editor");
    const formulaBar = getFormulaBarInput(container);
    fireEvent.change(formulaBar, {target: {value: "=COUNT(A1:A2)"}});
    fireEvent.keyDown(formulaBar, {key: "Enter"});
    await waitFor(() => expect(getCellData("sheet-1", 2, 0)?.input).toBe("=COUNT(A1:A2)"));
    expect(unwrapCellValue(getCellData("sheet-1", 2, 0)?.value ?? null)).toBe(2);
    expect(controller.getState().keyboardTarget).toBe("grid");
  });
  it("routes formatting shortcuts through the session while in grid mode", async () => {
    await setCellInput(0, 0, "text"); const {container} = mount();
    expect(fireEvent.keyDown(getGrid(container), {key: "u", ctrlKey: true})).toBe(false);
    await waitFor(() => expect(getCellData("sheet-1", 0, 0)?.format?.underline).toBe(true));
    expect(controller.getState().keyboardTarget).toBe("grid");
  });
  it("trims whitespace through one shared cleanup command without changing formulas", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "  Tea   house  ");
      await setCellInput(0, 1, '=\"  formula   text  \"');
      setSelection({ row: 0, col: 0 }, { row: 0, col: 1 });
    });

    const before = session.snapshot();
    // Trim whitespace has no toolbar slot (docs/ui-shell.md, "Toolbar").
    expect(within(container).queryByRole("button", {name: "Trim whitespace", hidden: true})).toBeNull();

    const cleanupMenu = openAppSubmenu(container, "Data", "Data cleanup");
    const dataCommand = within(cleanupMenu).getByRole("menuitem", { name: "Trim whitespace" });
    expect(dataCommand.getAttribute("data-command-id")).toBe("trim-whitespace");
    await user.keyboard("{Escape}");

    fireEvent.keyDown(getGrid(container), { key: "/", altKey: true });
    const finder = within(document.body).getByRole("dialog", { name: "Command finder" });
    await user.type(within(finder).getByTestId("command-finder-input"), "trim whitespace");
    expect(within(finder).getByRole("option", { name: /Trim whitespace/ })
      .getAttribute("data-command-id")).toBe("trim-whitespace");
    await user.keyboard("{Escape}");

    rightClickCell(container, 0, 0);
    const contextMenu = await within(document.body).findByRole("menu", { name: "Cell actions" });
    const contextCommand = within(contextSubmenu(contextMenu, "Data tools")).getByRole("menuitem", {
      name: "Trim whitespace",
    });
    expect(contextCommand.getAttribute("data-testid")).toBe("workbook-context-trimWhitespace");
    await user.click(contextCommand);

    await waitFor(() => {
      const state = session.snapshot();
      expect(getCellData(state.activeSheetId, 0, 0)?.input).toBe("Tea house");
      expect(getCellData(state.activeSheetId, 0, 1)).toMatchObject({
        input: '=\"  formula   text  \"',
        source: { kind: "formula" },
        value: "  formula   text  ",
      });
      expect(within(document.body).queryByRole("menu", { name: "Cell actions" })).toBeNull();
      expect(within(document.body).getByTestId("workbook-grid")).toBe(document.activeElement);
    });

    const after = session.snapshot();
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await act(async () => {await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  });

  it("executes Trim Whitespace from Data and restores grid focus", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    await act(async () => {
      await setCellInput(0, 0, "  Data   menu  ");
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });

    const before = session.snapshot();
    const cleanupMenu = openAppSubmenu(container, "Data", "Data cleanup");
    await user.click(within(cleanupMenu).getByRole("menuitem", { name: "Trim whitespace" }));

    await waitFor(() => {
      const state = session.snapshot();
      expect(getCellData(state.activeSheetId, 0, 0)?.input).toBe("Data menu");
      expect(within(document.body).getByTestId("workbook-grid")).toBe(document.activeElement);
    });
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  });

  it("executes Trim Whitespace from the command finder and restores grid focus", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    await act(async () => {
      await setCellInput(0, 0, "  Command   finder  ");
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });

    const before = session.snapshot();
    fireEvent.keyDown(getGrid(container), { key: "/", altKey: true });
    const finder = within(document.body).getByRole("dialog", { name: "Command finder" });
    await user.type(within(finder).getByTestId("command-finder-input"), "trim whitespace");
    await user.click(within(finder).getByRole("option", { name: /Trim whitespace/ }));

    await waitFor(() => {
      const state = session.snapshot();
      expect(getCellData(state.activeSheetId, 0, 0)?.input).toBe("Command finder");
      expect(within(document.body).queryByRole("dialog", { name: "Command finder" }))
        .toBeNull();
      expect(within(document.body).getByTestId("workbook-grid")).toBe(document.activeElement);
    });
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  });

  it("removes duplicates from an ordinary range through shared cleanup entry points", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Product");
      await setCellInput(0, 1, "Qty");
      await setCellInput(0, 2, "Price");
      await setCellInput(1, 0, "Tea");
      await setCellInput(1, 1, "2");
      await setCellInput(1, 2, "5");
      await setCellInput(2, 0, "Coffee");
      await setCellInput(2, 1, "3");
      await setCellInput(2, 2, "7");
      await setCellInput(3, 0, "tea");
      await setCellInput(3, 1, "2");
      await setCellInput(3, 2, "9");
      await setCellInput(4, 0, "Mint");
      await setCellInput(4, 1, "4");
      await setCellInput(4, 2, "11");
      await setCellInput(4, 4, "outside");
      setSelection({ row: 0, col: 0 }, { row: 4, col: 2 });
    });

    // Remove duplicates has no toolbar slot (docs/ui-shell.md, "Toolbar").
    expect(within(container).queryByRole("button", {name: /Remove duplicates/i, hidden: true})).toBeNull();
    const before = session.snapshot();

    const cleanupMenu = openAppSubmenu(container, "Data", "Data cleanup");
    const dataCommand = within(cleanupMenu).getByRole("menuitem", {
      name: /Remove duplicates/i,
    });
    expect(dataCommand.getAttribute("data-command-id")).toBe("remove-duplicates");
    await user.keyboard("{Escape}");

    fireEvent.keyDown(getGrid(container), { key: "/", altKey: true });
    const finder = within(document.body).getByRole("dialog", { name: "Command finder" });
    await user.type(within(finder).getByTestId("command-finder-input"), "remove duplicates");
    expect(within(finder).getByRole("option", { name: /Remove duplicates/i })
      .getAttribute("data-command-id")).toBe("remove-duplicates");
    await user.keyboard("{Escape}");

    rightClickCell(container, 2, 1);
    const contextMenu = await within(document.body).findByRole("menu", { name: "Cell actions" });
    const contextCommand = within(contextSubmenu(contextMenu, "Data tools")).getByRole("menuitem", {
      name: /Remove duplicates/i,
    });
    expect(contextCommand.getAttribute("data-testid")).toBe("workbook-context-removeDuplicates");
    await user.click(contextCommand);

    const dialog = within(document.body).getByRole("dialog", { name: "Remove duplicates" });
    expect(within(dialog).getByText(/A1:C5/)).toBeTruthy();
    expect((within(dialog).getAllByRole("checkbox")[0] as HTMLInputElement)
      .checked).toBe(true);
    await user.click(within(dialog).getByRole("checkbox", { name: "Price" }));
    await user.click(within(dialog).getByRole("button", { name: "OK" }));

    await waitFor(() => {
      const state = session.snapshot();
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
    expect(within(dialog).getByRole("status").textContent).toBe("Duplicate rows removed: 1. Unique rows remaining: 3.");
    await user.click(within(dialog).getByRole("button", {name: "OK"}));
    expect(within(document.body).queryByRole("dialog", { name: "Remove duplicates" }))
      .toBeNull();
    expect(document.activeElement).toBe(getGrid(container));
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  });

  it("groups a row and toggles its renderer-owned outline control", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    rightClickRowHeader(container, 1);
    const menu = await within(document.body).findByRole("menu", { name: "Row actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Group rows" }));

    let groupId = "";
    await waitFor(() => {
      const group = session.snapshot().workbook.sheet("sheet-1").rowGroups?.[0];
      expect(group).toMatchObject({ start: 1, end: 1, collapsed: false });
      groupId = group!.id;
      expect(
        within(container)
          .getByTestId(`workbook-outline-control-row-${groupId}`)
          .getAttribute("aria-label"),
      ).toBe("Collapse rows 2–2");
    });

    const before = session.snapshot();
    await user.click(within(container).getByTestId(`workbook-outline-control-row-${groupId}`));
    await waitFor(() => {
      expect(session.snapshot().workbook.sheet("sheet-1").rowGroups?.[0]?.collapsed).toBe(true);
      expect(session.snapshot().selection)
        .toMatchObject({
          activeCell: { row: 2, col: 0 },
          ranges: [{
            start: { row: 2, col: 0 },
            end: { row: 2, col: 9 },
          }],
        });
      expect(
        within(container)
          .getByTestId(`workbook-outline-control-row-${groupId}`)
          .getAttribute("aria-label"),
      ).toBe("Expand rows 2–2");
    });

    await act(async () => {await session.undo();});
    await waitFor(() => {
      expect(session.snapshot().workbook.sheet("sheet-1").rowGroups?.[0]?.collapsed).toBe(false);
    });
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth);
  });

  it("keeps adjacent collapsed groups independently expandable", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    let firstGroupId = "";
    let secondGroupId = "";

    await act(async () => {
      await execute({kind: "outline.create", sheetId: "sheet-1", axis: "row", start: 0, end: 2, collapsed: true});
      await execute({kind: "outline.create", sheetId: "sheet-1", axis: "row", start: 3, end: 5, collapsed: true});
      const groups = session.snapshot().workbook.sheet("sheet-1").rowGroups!;
      firstGroupId = groups[0]!.id; secondGroupId = groups[1]!.id;
    });
    const before = session.snapshot();

    await waitFor(() => {
      expect(within(container).getByTestId(`workbook-outline-control-row-${firstGroupId}`))
        .toBeTruthy();
      expect(within(container).getByTestId(`workbook-outline-control-row-${secondGroupId}`))
        .toBeTruthy();
    });
    await user.click(within(container).getByTestId(`workbook-outline-control-row-${firstGroupId}`));
    await waitFor(() => {
      const groups = session.snapshot().workbook.sheet("sheet-1").rowGroups ?? [];
      expect(groups.find((group) => group.id === firstGroupId)?.collapsed).toBe(false);
      expect(groups.find((group) => group.id === secondGroupId)?.collapsed).toBe(true);
    });
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth);
  });

  it("renders Excel-style outline brackets and applies numbered depth controls", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await execute({kind: "outline.create", sheetId: "sheet-1", axis: "row", start: 1, end: 6, collapsed: false});
      await execute({kind: "outline.create", sheetId: "sheet-1", axis: "row", start: 2, end: 3, collapsed: false});
    });
    const before = session.snapshot();

    await waitFor(() => {
      expect(within(container).getByTestId("workbook-outline-gutter").querySelectorAll('[aria-hidden="true"]').length).toBeGreaterThanOrEqual(2);
      expect(within(within(container).getByTestId("workbook-outline-gutter")).getByRole("button", {
        name: "Show row outline level 1",
      })).toBeTruthy();
      expect(within(within(container).getByTestId("workbook-outline-gutter")).getByRole("button", {
        name: "Show row outline level 2",
      })).toBeTruthy();
      expect(within(within(container).getByTestId("workbook-outline-gutter")).getByRole("button", {
        name: "Show row outline level 3",
        pressed: true,
      })).toBeTruthy();
    });

    await user.click(within(within(container).getByTestId("workbook-outline-gutter")).getByRole("button", {
      name: "Show row outline level 2",
    }));
    await waitFor(() => {
      expect(session.snapshot().workbook.sheet("sheet-1").rowGroups).toMatchObject([
        { start: 1, end: 6, collapsed: false },
        { start: 2, end: 3, collapsed: true },
      ]);
      expect(within(within(container).getByTestId("workbook-outline-gutter")).getByRole("button", {
        name: "Show row outline level 2",
        pressed: true,
      })).toBeTruthy();
    });

    await act(async () => {await session.undo();});
    await waitFor(() => {
      expect(session.snapshot().workbook.sheet("sheet-1").rowGroups?.every((group) => !group.collapsed)).toBe(true);
      expect(within(within(container).getByTestId("workbook-outline-gutter")).getByRole("button", {
        name: "Show row outline level 3",
        pressed: true,
      })).toBeTruthy();
    });
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth);
  });

  it("shares editable formula suggestions across menu and toolbar entry points", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const grid = getGrid(container);

    await act(async () => {
      await setCellInput(0, 0, "10");
      await setCellInput(1, 0, "20");
      setActiveCell({ row: 2, col: 0 });
    });
    const sheetId = session.snapshot().activeSheetId;

    const before = session.snapshot().workbook.document(), undoDepth = session.snapshot().history.undoDepth;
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
    expect(session.snapshot().selection.activeCell)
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

    expect(session.snapshot().workbook.document()).toEqual(before);
    expect(session.snapshot().history.undoDepth).toBe(undoDepth);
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

    const after = session.snapshot().workbook.document();
    expect(session.snapshot().history.undoDepth).toBe(undoDepth + 1);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before);
    expect(getCellData(sheetId, 2, 0)).toBeUndefined();
    await act(async () => {await session.redo();});
    expect(getCellData(sheetId, 2, 0)?.input).toBe("=MAX(A1:A2)");
    expect(session.snapshot().workbook.document()).toEqual(after);
  });

  it("shares fill commands across shortcuts, menus, command finder, dialog, and context menu", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const grid = getGrid(container);
    const sheetId = session.snapshot().activeSheetId;

    expect(fireEvent.keyDown(grid, { key: "d", ctrlKey: true })).toBe(false);
    expect(fireEvent.keyDown(grid, { key: "r", ctrlKey: true })).toBe(false);

    await act(async () => {
      await setCellInput(0, 0, "5");
      setSelection({ row: 0, col: 0 }, { row: 2, col: 0 });
    });
    fireEvent.keyDown(grid, { key: "d", ctrlKey: true });
    await waitFor(() => expect(unwrapCellValue(getCellData(sheetId, 2, 0)?.value ?? null)).toBe(5));

    await act(async () => {
      await setCellInput(0, 1, "7");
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

    await act(async () => {
      await setCellInput(0, 1, "1");
      await setCellInput(0, 2, "");
      await setCellInput(0, 3, "");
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

    await act(async () => {
      await setCellInput(4, 0, "Context");
      setSelection({ row: 4, col: 0 }, { row: 6, col: 0 });
    });
    const before = session.snapshot().workbook.document(), undoDepth = session.snapshot().history.undoDepth;
    rightClickCell(container, 5, 0);
    const contextMenu = await within(document.body).findByRole("menu", { name: "Cell actions" });
    const contextFillDown = within(contextSubmenu(contextMenu, "Fill")).getByRole("menuitem", { name: "Fill down" });
    expect(contextFillDown.getAttribute("data-testid")).toBe("workbook-context-fill.down");
    await user.click(contextFillDown);
    await waitFor(() => {
      expect(unwrapCellValue(getCellData(sheetId, 6, 0)?.value ?? null)).toBe("Context");
    });
    const after = session.snapshot().workbook.document();
    expect(session.snapshot().history.undoDepth).toBe(undoDepth + 1);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before);
    await act(async () => {await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(after);
  });

  it("shares insert and delete cell commands across menus, command finder, dialogs, and context menu", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const sheetId = session.snapshot().activeSheetId;

    await act(async () => {
      await setCellInput(0, 0, "10");
      await setCellInput(1, 0, "20");
      await setCellInput(0, 2, "=A1");
      setActiveCell({ row: 0, col: 0 });
    });

    const cellsMenu = openAppSubmenu(container, "Insert", "Cells");
    const insertCells = within(cellsMenu).getByRole("menuitem", { name: /^Insert cells…/ });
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
    const menu = await within(document.body).findByRole("menu", { name: "Cell actions" });
    const shiftDown = within(contextSubmenu(menu, "Insert")).getByRole("menuitem", {
      name: "Insert cells, shift down",
    });
    expect(shiftDown.getAttribute("data-testid")).toBe("workbook-context-cellShift.insert.row");
    await user.click(shiftDown);
    await waitFor(() => {
      expect(getCellData(sheetId, 0, 0)).toBeUndefined();
      expect(unwrapCellValue(getCellData(sheetId, 1, 0)?.value ?? null)).toBe(10);
    });
  });
  it.each([
    { shift: "up", source: { row: 4, col: 3 }, label: "Delete cells, shift up" },
    { shift: "left", source: { row: 3, col: 4 }, label: "Delete cells, shift left" },
  ] as const)(
    "runs rich Delete Cells Shift $shift from the context menu with exact history and clipboard isolation",
    async ({ label, source }) => {
      const user = userEvent.setup();
      const { container } = mount();
      const sheetId = session.snapshot().activeSheetId;
      const target = { row: 3, col: 3 };

      await act(async () => {
        await execute({kind: "workbook.batch", commands: [
          {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "clipboard sentinel"}, {...target, input: "delete"}, {...source, input: "shifted"}]},
          {kind: "cells.format", sheetId, writes: [{...source, format: {bgColor: "#dbeafe", bold: true}}]},
          {kind: "cells.annotate", sheetId, writes: [{...source, hyperlink: {kind: "external", target: "https://example.test/delete-cells-dom"}, note: {author: "Ada", text: "Shifted note"}}]},
        ]});
        setActiveCell({ row: 0, col: 0 });
        expect(session.copySelection().status).toBe("copied");
        setActiveCell(target);
      });
      const clipboardBefore = session.exportClipboardDocuments();
      const selectionBefore = structuredClone(session.snapshot().selection);
      const documentBefore = session.snapshot().workbook.document(), undoDepth = session.snapshot().history.undoDepth;
      expect(clipboardOverlay()).toEqual({
        hasClipboard: true,
        mode: "copy",
        visible: true,
      });

      rightClickCell(container, target.row, target.col);
      const menu = await within(document.body).findByRole("menu", { name: "Cell actions" });
      const command = within(contextSubmenu(menu, "Delete")).getByRole("menuitem", { name: label });
      expect((command as HTMLButtonElement).disabled).toBe(false);
      await user.click(command);

      await waitFor(() => {
        expect(getCellData(sheetId, target.row, target.col)).toMatchObject({
          input: "shifted",
          format: { bgColor: "#dbeafe", bold: true },
          hyperlink: { kind: "external", target: "https://example.test/delete-cells-dom" },
          note: { author: "Ada", text: "Shifted note" },
        });
      });
      expect(session.snapshot().selection).toEqual(selectionBefore);
      expect(session.exportClipboardDocuments()).toEqual(clipboardBefore);
      expect(clipboardOverlay()).toEqual({
        hasClipboard: true,
        mode: "copy",
        visible: false,
      });
      expect(session.snapshot().history).toMatchObject({undoDepth: undoDepth + 1, redoDepth: 0});
      const documentAfter = session.snapshot().workbook.document();

      await act(async () => {await session.undo();});
      expect(session.snapshot().workbook.document()).toEqual(documentBefore);
      expect(session.exportClipboardDocuments()).toEqual(clipboardBefore);
      await act(async () => {await session.redo();});
      expect(session.snapshot().workbook.document()).toEqual(documentAfter);
      expect(session.exportClipboardDocuments()).toEqual(clipboardBefore);
    },
  );

  it("keeps a guarded Delete Cells context menu and all session state intact", async () => {
    const { container } = mount();
    const sheetId = session.snapshot().activeSheetId;
    const deleteRange = {
      start: { row: 3, col: 3 },
      end: { row: 4, col: 4 },
    };

    await act(async () => {
      await setCellInput(0, 0, "clipboard sentinel");
      setActiveCell({ row: 0, col: 0 });
      expect(session.copySelection().status).toBe("copied");
      await execute({kind: "cells.merge", sheetId, range: {start: {row: 5, col: 2}, end: {row: 7, col: 3}}, mode: "all", coveredContent: "discard"});
      setSelection(deleteRange.start, deleteRange.end);
    });
    const documentBefore = session.snapshot().workbook.document();
    const stateBefore = session.snapshot();
    const clipboardBefore = session.exportClipboardDocuments();
    const overlayBefore = clipboardOverlay();
    const feedbackBefore = within(container).queryAllByRole("alert").map(node => node.textContent);

    rightClickCell(container, deleteRange.start.row, deleteRange.start.col);
    const menu = await within(document.body).findByRole("menu", { name: "Cell actions" });
    const command = within(contextSubmenu(menu, "Delete")).getByRole("menuitem", { name: "Delete cells, shift up" });
    expect((command as HTMLButtonElement).disabled).toBe(true);
    const preparedState = session.snapshot();
    expect(preparedState).toEqual({...stateBefore, cellShiftAvailability: preparedState.cellShiftAvailability});
    fireEvent.click(command);

    expect(within(document.body).getByRole("menu", { name: "Cell actions" })).toBe(menu);
    expect(session.snapshot().workbook.document()).toEqual(documentBefore);
    expect(session.snapshot()).toBe(preparedState);
    expect(session.exportClipboardDocuments()).toEqual(clipboardBefore);
    expect(clipboardOverlay()).toEqual(overlayBefore);
    expect(within(container).queryAllByRole("alert").map(node => node.textContent)).toEqual(feedbackBefore);
  });


  it("keeps Insert/Delete Cells entry points enabled when a table blocks only directional shifts", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const sheetId = session.snapshot().activeSheetId;

    await act(async () => {
      await execute({kind: "cells.write", sheetId, writes: [
        {row: 0, col: 0, input: "Name"}, {row: 0, col: 1, input: "Value"},
        {row: 1, col: 0, input: "Tea"}, {row: 1, col: 1, input: "2"},
      ]});
      await execute({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 2, col: 1}, name: "Sales"});
      setActiveCell({row: 0, col: 0});
    });
    const before = session.snapshot();

    const cellsMenu = openAppSubmenu(container, "Insert", "Cells");
    const insertCells = within(cellsMenu).getByRole("menuitem", { name: /^Insert cells…/ });
    expect((insertCells as HTMLButtonElement).disabled).toBe(false);

    await user.click(insertCells);
    let dialog = within(document.body).getByRole("dialog", { name: "Insert cells" });
    expect((within(dialog).getByRole("radio", { name: "Entire row" }) as HTMLInputElement).checked)
      .toBe(true);
    expect((within(dialog).getByRole("radio", {name: "Shift cells right"}) as HTMLInputElement).disabled).toBe(true);
    expect((within(dialog).getByRole("radio", {name: "Shift cells down"}) as HTMLInputElement).disabled).toBe(true);
    await user.click(within(dialog).getByRole("button", { name: "Cancel" }));

    const deleteMenu = openAppSubmenu(container, "Edit", "Delete");
    const deleteCells = within(deleteMenu).getByRole("menuitem", { name: /^Delete cells…/ });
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
    expect((within(dialog).getByRole("radio", {name: "Shift cells left"}) as HTMLInputElement).disabled).toBe(true);
    expect((within(dialog).getByRole("radio", {name: "Shift cells up"}) as HTMLInputElement).disabled).toBe(true);
    await user.click(within(dialog).getByRole("button", {name: "Cancel"}));
    expect(within(document.body).queryByRole("dialog", {name: "Delete cells"})).toBeNull();
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
    expect(session.snapshot().selection).toEqual(before.selection);
  });

  it("disables Insert/Delete Cells entry points when a PivotTable protects every option", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    const sheetId = session.snapshot().activeSheetId;
    await act(async () => {
      await execute({kind: "cells.write", sheetId, writes: [
        {row: 0, col: 0, input: "Region"}, {row: 0, col: 1, input: "Sales"},
        {row: 1, col: 0, input: "East"}, {row: 1, col: 1, input: "20"},
        {row: 2, col: 0, input: "West"}, {row: 2, col: 1, input: "30"},
      ]});
      await execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 5, col: 4},
        source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["region", "sales"], refreshPolicy: "manual"},
        definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}});
      const range = session.snapshot().workbook.pivotReports()[0].range;
      if (!range) throw Error("Expected a generated PivotTable region");
      setActiveCell({row: range.start.row + 1, col: range.start.col + 1});
    });
    const before = session.snapshot();
    for (const mode of ["insert", "delete"] as const) {
      const model = getWorkbookCellShiftDialogReadModel(before, mode);
      expect(model.enabled).toBe(false);
      expect(model.options).toHaveLength(4);
      expect(model.options.every(option => !option.enabled)).toBe(true);
    }

    const cellsMenu = openAppSubmenu(container, "Insert", "Cells");
    expect((within(cellsMenu).getByRole("menuitem", {
      name: /^Insert cells…/,
    }) as HTMLButtonElement).disabled).toBe(true);
    const deleteMenu = openAppSubmenu(container, "Edit", "Delete");
    expect((within(deleteMenu).getByRole("menuitem", {
      name: /^Delete cells…/,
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
    fireEvent.click(within(finder).getByRole("option", {name: /^Delete cells…/}));
    expect(within(document.body).queryByRole("dialog", {name: "Delete cells"})).toBeNull();
    expect(within(document.body).getByRole("dialog", {name: "Command finder"})).toBe(finder);
    fireEvent.keyDown(document, {key: "Escape"});
    const cell = before.selection.activeCell;
    rightClickCell(container, cell.row, cell.col);
    const context = await within(document.body).findByRole("menu", {name: "Cell actions"});
    // Every Insert and Delete option is disabled, so both submenus are disabled and do not open.
    for (const submenu of ["insert", "delete"]) {
      const trigger = within(context).getByTestId(`workbook-context-${submenu}-trigger`) as HTMLButtonElement;
      expect(trigger.disabled).toBe(true);
      fireEvent.click(trigger, {detail: 1}); fireEvent.keyDown(trigger, {key: "ArrowRight"});
      expect(within(document.body).queryByTestId(`workbook-context-${submenu}-menu`)).toBeNull();
      expect(within(document.body).getByRole("menu", {name: "Cell actions"})).toBe(context);
    }
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
    expect(session.snapshot().selection).toEqual(before.selection);
  });


  it("shares the full paste special dialog across Edit, command finder, and context menu", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const sheetId = session.snapshot().activeSheetId;

    await act(async () => {
      await setCellInput(0, 0, "2");
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
      expect(session.copySelection().status).toBe("copied");
      await setCellInput(3, 3, "10");
      await setCellInput(3, 4, "Keep");
      setActiveCell({ row: 3, col: 3 });
    });

    const before = session.snapshot();
    const clipboard = session.exportClipboardDocuments();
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
    const after = session.snapshot();
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(unwrapCellValue(getCellData(sheetId, 3, 3)?.value ?? null)).toBe(10);
    expect(getCellData(sheetId, 3, 4)?.input).toBe("Keep");
    await act(async () => {await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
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
    const contextMenu = await within(document.body).findByRole("menu", { name: "Cell actions" });
    const more = within(contextSubmenu(contextMenu, "Paste special")).getByRole("menuitem", {name: "More paste options…"});
    expect(more.getAttribute("data-testid")).toBe("workbook-context-pasteSpecial.dialog");
    await user.click(more);
    dialog = within(document.body).getByRole("dialog", {name: "Paste special"});
    expect(within(dialog).getByText("Copy A1:A2 to F6:F7")).toBeTruthy();
    await user.click(within(dialog).getByRole("button", {name: "Cancel"}));
    expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
    expect(session.snapshot().history).toEqual(after.history);
    expect(session.exportClipboardDocuments()).toEqual(clipboard);
    await waitFor(() => expect(document.activeElement).toBe(getGrid(container)));
  });


  it("previews and applies Text to columns with destination and overwrite validation", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const sheetId = session.snapshot().activeSheetId;

    await act(async () => {
      await setCellInput(0, 0, 'Tea,"Rabat, Morocco",12');
      await setCellInput(1, 0, "Coffee,Casablanca,8");
      await setCellInput(2, 4, "keep");
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
    });

    const before = session.snapshot();
    // Text to columns has no toolbar slot (docs/ui-shell.md, "Toolbar").
    expect(within(container).queryByRole("button", {name: "Text to columns", hidden: true})).toBeNull();

    await user.click(within(container).getByRole("menuitem", { name: "Data" }));
    const dataMenu = within(container).getByRole("menu", { name: "Data" });
    const menuCommand = within(dataMenu).getByRole("menuitem", { name: "Text to columns…" });
    expect(menuCommand.getAttribute("data-command-id")).toBe("text-to-columns");
    await user.click(menuCommand);

    const dialog = within(document.body).getByRole("dialog", { name: "Text to columns" });
    expect(within(dialog).getByTestId("text-to-columns-preview").textContent)
      .toContain("Rabat, Morocco");
    expect(within(dialog).getByTestId("text-to-columns-output-range").textContent)
      .toContain("Sheet1!A1:C2");

    const anchor = within(dialog).getByTestId(
      "text-to-columns-destination-anchor",
    ) as HTMLInputElement;
    await user.clear(anchor);
    await user.type(anchor, "not-a-cell");
    expect((within(dialog).getByTestId("text-to-columns-apply") as HTMLButtonElement).disabled).toBe(true);
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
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
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
    await user.click(apply);

    await waitFor(() => {
      expect(within(document.body).queryByRole("dialog", { name: "Text to columns" })).toBeNull();
      expect(getCellData(sheetId, 0, 0)?.input).toBe('Tea,"Rabat, Morocco",12');
      expect(getCellData(sheetId, 2, 3)?.input).toBe("Tea");
      expect(getCellData(sheetId, 2, 4)?.input).toBe("Rabat, Morocco");
      expect(getCellData(sheetId, 2, 5)?.input).toBe("12");
      expect(session.snapshot().selection.ranges[0]).toEqual({
        start: { row: 2, col: 3 },
        end: { row: 3, col: 5 },
      });
    });

    const after = session.snapshot();
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(getCellData(sheetId, 2, 3)).toBeUndefined();
    expect(getCellData(sheetId, 2, 4)?.input).toBe("keep");
    await act(async () => {await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
    expect(getCellData(sheetId, 2, 4)?.input).toBe("Rabat, Morocco");

    act(() => setSelection({ row: 0, col: 0 }, { row: 1, col: 0 }));
    fireEvent.keyDown(document, { key: "/", altKey: true });
    const finder = within(document.body).getByRole("dialog", { name: "Command finder" });
    await user.type(within(finder).getByTestId("command-finder-input"), "text to columns");
    const finderCommand = within(finder).getByRole("option", { name: /^Text to columns/ });
    expect(finderCommand.getAttribute("data-command-id")).toBe("text-to-columns");
    await user.click(finderCommand);
    expect(within(document.body).getByRole("dialog", { name: "Text to columns" })).toBeTruthy();
    await user.click(within(within(document.body).getByRole("dialog", {name: "Text to columns"})).getByRole("button", { name: "Cancel" }));
    expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
    expect(session.snapshot().history).toEqual(after.history);
    await waitFor(() => {
      expect(getGrid(container)).toBe(document.activeElement);
    });
  });


  it("shares command identities and execution between menus and the command finder", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const before = session.snapshot();

    const zoomMenu = openAppSubmenu(container, "View", "Zoom");
    const menuZoomIn = within(zoomMenu).getByRole("menuitem", { name: "Zoom in" });
    expect(menuZoomIn.getAttribute("data-command-id")).toBe("zoom-in");
    await user.click(menuZoomIn);
    expect(within(within(container).getByTestId("status-bar")).getByRole("button", { name: "Reset zoom to 100%" }).textContent)
      .toBe("110%");

    fireEvent.keyDown(document, { key: "/", altKey: true });
    const finder = within(document.body).getByRole("dialog", { name: "Command finder" });
    await user.type(within(finder).getByTestId("command-finder-input"), "zoom in");
    const finderZoomIn = within(finder).getByRole("option", { name: /Zoom in/ });
    expect(finderZoomIn.getAttribute("data-command-id")).toBe("zoom-in");
    await user.click(finderZoomIn);
    expect(within(within(container).getByTestId("status-bar")).getByRole("button", { name: "Reset zoom to 100%" }).textContent)
      .toBe("120%");
    const beforeDocument = before.workbook.document();
    expect(session.snapshot().workbook.document()).toEqual({...beforeDocument, sheets: {...beforeDocument.sheets,
      "sheet-1": {...beforeDocument.sheets["sheet-1"], zoom: 120}}});
    expect(session.snapshot().workbook.revision).toBe(before.workbook.revision + 2);
    expect(session.snapshot().history).toEqual(before.history);
  });

  it("dispatches menu finder and status-bar zoom to the active second sheet", async () => {
    const user = userEvent.setup();
    await session.execute({kind: "sheet.setZoom", sheetId: "sheet-1", zoom: 80});
    await session.createSheet("Other");
    session.activateSheet("sheet-2");
    const {container} = mount(), before = session.snapshot();
    expect(within(container).getAllByRole("tab")).toHaveLength(2);
    const assertZoom = (value: number) => {
      const document = session.snapshot().workbook.document();
      expect(document.sheetOrder).toEqual(["sheet-1", "sheet-2"]);
      expect(document.sheets["sheet-1"].zoom).toBe(80);
      expect(document.sheets["sheet-2"].zoom).toBe(value);
      expect(within(within(container).getByTestId("status-bar")).getByRole("button", {name: "Reset zoom to 100%"}).textContent).toBe(`${value}%`);
    };
    await user.click(within(openAppSubmenu(container, "View", "Zoom")).getByRole("menuitem", {name: "Zoom in"}));
    assertZoom(110);
    fireEvent.keyDown(document, {key: "/", altKey: true});
    const finder = within(document.body).getByRole("dialog", {name: "Command finder"});
    await user.type(within(finder).getByTestId("command-finder-input"), "zoom in");
    await user.click(within(finder).getByRole("option", {name: /Zoom in/}));
    assertZoom(120);
    await user.click(within(within(container).getByTestId("status-bar")).getByRole("button", {name: "Zoom in"}));
    assertZoom(130);
    expect(session.snapshot().workbook.revision).toBe(before.workbook.revision + 3);
    expect(session.snapshot().history).toEqual(before.history);
  });

  it("shares the Edit > Clear command identities with the command finder", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Formatted");
      await execute({kind: "cells.format", sheetId: session.snapshot().activeSheetId, writes: [{row: 0, col: 0, format: {bold: true, bgColor: "#ff00ff"}}]});
    });
    const before = session.snapshot();

    const toolbarCommand = appMenuItem(container, "clear-formatting");
    expect(toolbarCommand.closest('[role="menu"]')?.getAttribute("data-testid")).toBe("app-menu-submenu-edit-clear-menu");
    expect(toolbarCommand.textContent).toBe("Clear formatting");
    await user.click(toolbarCommand);
    await waitFor(() => expect(getCellData(session.snapshot().activeSheetId, 0, 0)?.format).toBeUndefined());
    const toolbarDocument = session.snapshot().workbook.document();
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());

    fireEvent.keyDown(document, { key: "/", altKey: true });
    const finder = within(document.body).getByRole("dialog", { name: "Command finder" });
    await user.type(within(finder).getByTestId("command-finder-input"), "clear formatting");
    const finderCommand = within(finder).getByRole("option", { name: /Clear formatting/ });
    expect(finderCommand.getAttribute("data-command-id")).toBe("clear-formatting");
    await user.click(finderCommand);

    await waitFor(() => {
      expect(getCellData(session.snapshot().activeSheetId, 0, 0)?.input).toBe("Formatted");
      expect(getCellData(session.snapshot().activeSheetId, 0, 0)?.format).toBeUndefined();
    });
    const after = session.snapshot();
    const finderDocument = after.workbook.document();
    // Independent commits capture fresh clock/random inputs; this fixture has no formulas.
    expect(finderDocument).toEqual({...toolbarDocument, results: {...toolbarDocument.results, evaluation: finderDocument.results.evaluation}});
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await act(async () => {await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  });

  it("opens the command finder with Alt+/ and runs a searched command", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const before = session.snapshot();

    fireEvent.keyDown(document, { key: "/", altKey: true });
    const dialog = within(document.body).getByRole("dialog", { name: "Command finder" });
    const input = within(dialog).getByTestId("command-finder-input");
    expect(input).toBe(document.activeElement);

    await user.type(input, "zoom in");
    await user.click(within(dialog).getByRole("option", { name: /Zoom in/ }));

    await waitFor(() => {
      expect(within(document.body).queryByRole("dialog", { name: "Command finder" })).toBeNull();
      expect(within(within(container).getByTestId("status-bar")).getByRole("button", { name: "Reset zoom to 100%" }).textContent)
        .toBe("110%");
    });
    const beforeDocument = before.workbook.document();
    expect(session.snapshot().workbook.document()).toEqual({...beforeDocument, sheets: {...beforeDocument.sheets,
      "sheet-1": {...beforeDocument.sheets["sheet-1"], zoom: 110}}});
    expect(session.snapshot().workbook.revision).toBe(before.workbook.revision + 1);
    expect(session.snapshot().history).toEqual(before.history);
  });


});

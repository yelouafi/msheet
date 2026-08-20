// @vitest-environment jsdom

import { describe, expect, it, vi } from "vitest";
import { act, fireEvent, render, waitFor, within } from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import { Spreadsheet } from "../Spreadsheet";
import { initializeSpreadsheetStore, resetSpreadsheetStore } from "../../store/spreadsheet-store";
import { getSpreadsheetSessionRuntimeBinding } from "../../store/spreadsheet-session-runtime-binding";
import { getSpreadsheetStoreDebugSnapshot } from "../../../tests/spreadsheet-store-debug";
import { copy as copyClipboard, createToolbarActionsViewModel, dispatchFilterHeaderMenuCommand, dispatchToolbarTableCommand, getActiveSheet, getCellData, getClipboardPayload, redo, undo, setActiveCell, setCellInput, setSelection, setTableColumnTotal } from "../../test-utils/spreadsheet-test-commands";
import { DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT } from "@msheet/core/spreadsheet-defaults";
import type { PersistenceAdapter, PersistedState } from "@msheet/workbook";
import { cellKey } from "@msheet/core/cell-address";
import { unwrapCellValue } from "../../test-utils/cell-values";
import {
  addSheet,
  clickCell,
  clickGridCanvasPoint,
  COL_HEADER_HEIGHT,
  createTableFromReference,
  defineNamedRange,
  expectClipboardCanvas,
  findLastCanvasTextOperation,
  formatSelectedCells,
  getCurrentCanvasFillRectOperations,
  getFormulaBarInput,
  getGrid,
  getGridCanvas,
  getNameBoxInput,
  getOverlayCanvasFillRects,
  getSelectionCanvasFillRects,
  hasTableResizeHandleCanvas,
  hasTableResizePreviewCanvas,
  installSpreadsheetDomTestSetup,
  mockGridLayout,
  NORMAL_RANGE_SELECTION_FILL,
  openAppSubmenu,
  pointerDownGridCanvas,
  renameSheet,
  rightClickCell,
  rightClickColumnHeader,
  rightClickRowHeader,
  ROW_HEADER_WIDTH,
  setActiveSheet,
} from "./spreadsheet-dom-test-harness";

describe("Spreadsheet DOM interactions: grid data", () => {
  installSpreadsheetDomTestSetup();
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
});

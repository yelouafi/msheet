// @vitest-environment jsdom
import {appMenuItem, runAppMenuCommand, contextSubmenu} from "./workbook-toolbar-test-helpers";
import {afterEach, beforeEach, describe, expect, it, vi} from "vitest";
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import {createWorkbookSession, getWorkbookToolbarFilterReadModel, type WorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT} from "@msheet/core/spreadsheet-defaults";
import type {CellCoord} from "@msheet/core";
import {unwrapCellValue} from "../../test-utils/cell-values";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {COL_HEADER_HEIGHT, ROW_HEADER_WIDTH, getSelectionCanvasFillRects, mockGridLayout, getGridCanvas, getCurrentCanvasFillRectOperations, findLastCanvasTextOperation, hasTableResizeHandleCanvas, hasTableResizePreviewCanvas} from "./grid-canvas-dom-test-harness";
vi.mock("../../store/spreadsheet-store", () => {throw Error("Current table tests must not load the legacy store.");});
describe("current workspace table commands", () => {
  let session: WorkbookSession, controller: WorkbookInteractionController;
  const onError = vi.fn();
  beforeEach(() => {mockGridLayout(); session = createWorkbookSession({rows: 20, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, onError); controller = new WorkbookInteractionController(session, onError);});
  afterEach(() => {cleanup(); controller.dispose(); session.dispose(); expect(onError).not.toHaveBeenCalled(); onError.mockClear(); vi.restoreAllMocks(); localStorage.clear();});
  const mount = (displayLanguage: "en" | "fr" = "en") => render(<WorkbookWorkspace session={session} controller={controller} displayLanguage={displayLanguage} onError={onError} viewport={{width: 1200, height: 800, scrollLeft: 0, scrollTop: 0}} />);
  const setCellInput = async (row: number, col: number, input: string) => expect((await session.execute({kind: "cells.write", sheetId: session.snapshot().activeSheetId, writes: [{row, col, input}]})).status).toBe("committed");
  const setActiveCell = (cell: CellCoord) => session.select(session.snapshot().activeSheetId, {activeCell: cell, ranges: [{start: cell, end: cell}]});
  const getCellData = (sheetId: string, row: number, col: number) => session.snapshot().workbook.cell(sheetId, {row, col});
  const rightClickCell = (container: HTMLElement, row: number, col: number) => fireEvent.contextMenu(within(container).getByTestId("workbook-grid"), {clientX: 60 + col * 100, clientY: 34 + row * 24});
  const NORMAL_RANGE_SELECTION_FILL = "#e8f0fe";
  const setSelection = (start: CellCoord, end: CellCoord) => session.select(session.snapshot().activeSheetId, {activeCell: start, ranges: [{start, end}]});
  const clickGridCanvasPoint = async (container: HTMLElement, clientX: number, clientY: number) => {
    const surface = within(container).getByTestId("workbook-grid");
    const event = {clientX, clientY, button: 0, buttons: 1, isPrimary: true, pointerId: 1, pointerType: "mouse"};
    await act(async () => {fireEvent.pointerDown(surface, event); fireEvent.pointerUp(surface, {...event, buttons: 0});});
  };
  it("keeps filter menu open/close state in the UI without publishing session changes", async () => {
    await session.pasteText("Status\tAmount\nOpen\t10\nClosed\t20");
    await session.execute({kind: "filter.set", target: {kind: "range", sheetId: session.snapshot().activeSheetId},
      range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, criteria: {}});
    const {container} = mount(), before = session.snapshot(), listener = vi.fn();
    const off = session.subscribe(listener);
    const first = within(container).getByTestId("workbook-table-filter-0");
    const second = within(container).getByTestId("workbook-table-filter-1");
    fireEvent.click(first);
    expect(first.getAttribute("aria-expanded")).toBe("true");
    expect(within(document.body).getByRole("dialog")).toBeTruthy();
    fireEvent.click(first);
    expect(first.getAttribute("aria-expanded")).toBe("false");
    expect(within(document.body).queryByRole("dialog")).toBeNull();
    fireEvent.click(first); fireEvent.click(second);
    expect(first.getAttribute("aria-expanded")).toBe("false");
    expect(second.getAttribute("aria-expanded")).toBe("true");
    const dialog = within(document.body).getByRole("dialog");
    expect(dialog.getAttribute("aria-label")).toContain("Amount");
    fireEvent.click(within(dialog).getByRole("button", {name: "Cancel"}));
    expect(within(document.body).queryByRole("dialog")).toBeNull();
    expect(document.activeElement).toBe(second);
    expect(listener).not.toHaveBeenCalled(); expect(session.snapshot()).toBe(before);
    off();
  });
  it("enables table totals from the toolbar", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Product");
      await setCellInput(0, 1, "Qty");
      await setCellInput(1, 0, "Tea");
      await setCellInput(1, 1, "3");
      expect((await session.createTableFromReference("A1:B2", true)).ok).toBe(true);
      setActiveCell({ row: 0, col: 1 });
    });

    const before = session.snapshot();
    runAppMenuCommand(container, "table-options");

    const tableMenu = within(container).getByTestId("workbook-table-design-panel");
    const totalToggle = within(tableMenu).getByRole("checkbox", { name: "Total row" }) as HTMLInputElement;
    expect(totalToggle.checked).toBe(false);

    await user.click(totalToggle);

    await waitFor(() => {
      const state = session.snapshot();
      const table = Object.values(state.workbook.tables)[0];
      expect(table?.showTotals).toBe(true);
      expect(getCellData(state.activeSheetId, 2, 0)?.input).toBe("Total");
    });

    expect(within(tableMenu).queryByTestId("workbook-table-total-function")).toBeNull();

    const canvas = getGridCanvas(container);
    await waitFor(() => {
      expect(findLastCanvasTextOperation(canvas, "Total")).toBeTruthy();
      expect(getCurrentCanvasFillRectOperations(canvas).length).toBeGreaterThan(0);
    });
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    const after = session.snapshot().workbook.document();
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await act(async () => {await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(after);
  });

  it("sets table total functions from the active total-row cell", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Product");
      await setCellInput(0, 1, "Qty");
      await setCellInput(1, 0, "Tea");
      await setCellInput(1, 1, "3");
      expect((await session.createTableFromReference("A1:B2", true)).ok).toBe(true);
      const table = Object.values(session.snapshot().workbook.tables)[0];
      expect(table).toBeTruthy();
      expect((await session.execute({kind: "table.setTotalsVisible", tableId: table!.id, visible: true})).status).toBe("committed");
      expect(session.snapshot().workbook.tables[table!.id]?.showTotals).toBe(true);
      setActiveCell({ row: 2, col: 1 });
    });

    const before = session.snapshot();
    const trigger = await within(container).findByTestId("workbook-table-total-function") as HTMLSelectElement;
    expect(Number.parseFloat(trigger.style.left)).toBeGreaterThanOrEqual((DEFAULT_COL_WIDTH * 2) - 1);
    expect(trigger.value).toBe("none");
    expect(within(trigger).getByRole<HTMLOptionElement>("option", {name: "None"}).selected).toBe(true);
    await user.selectOptions(trigger, "average");

    await waitFor(() => {
      const state = session.snapshot();
      const table = Object.values(state.workbook.tables)[0];
      expect(table?.columns[1].total).toEqual({ function: "average" });
      expect(getCellData(state.activeSheetId, 2, 1)?.input).toBe("=SUBTOTAL(101,Table1[Qty])");
      expect(trigger.value).toBe("average");
      expect(unwrapCellValue(getCellData(state.activeSheetId, 2, 1)?.value ?? null)).toBe(3);
    });
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    const after = session.snapshot().workbook.document();
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await act(async () => {await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(after);
  });

  it("keeps localized table total function menu labels unwrapped", async () => {
    const { container } = mount("fr");

    await act(async () => {
      await setCellInput(0, 0, "Produit");
      await setCellInput(0, 1, "Quantite");
      await setCellInput(1, 0, "P1");
      await setCellInput(1, 1, "3");
      expect((await session.createTableFromReference("A1:B2", true)).ok).toBe(true);
      const table = Object.values(session.snapshot().workbook.tables)[0];
      expect(table).toBeTruthy();
      expect((await session.execute({kind: "table.setTotalsVisible", tableId: table!.id, visible: true})).status).toBe("committed");
      expect(session.snapshot().workbook.tables[table!.id]?.showTotals).toBe(true);
      setActiveCell({ row: 2, col: 1 });
    });

    const before = session.snapshot();
    const selector = await within(container).findByTestId("workbook-table-total-function") as HTMLSelectElement;
    expect(selector.tagName).toBe("SELECT");
    expect(within(selector).getByRole("option", {name: "Nombre de nombres"}).textContent).toBe("Nombre de nombres");
    expect(within(selector).getByRole("option", {name: "Écart type"})).toBeTruthy();
    expect(selector.value).toBe("none");
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
  });
  it("resizes an active table from its bottom-right handle", async () => {
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Product");
      await setCellInput(0, 1, "Qty");
      await setCellInput(0, 2, "Region");
      await setCellInput(1, 0, "Tea");
      await setCellInput(1, 1, "3");
      await setCellInput(1, 2, "West");
      expect((await session.createTableFromReference("A1:B2", true)).ok).toBe(true);
    });

    const before = session.snapshot();
    const grid = within(container).getByTestId("workbook-grid");
    expect(within(container).queryByTestId("table-resize-handle")).toBeNull();
    expect(hasTableResizeHandleCanvas(container)).toBe(true);
    const startX = ROW_HEADER_WIDTH + (2 * DEFAULT_COL_WIDTH);
    const startY = COL_HEADER_HEIGHT + (2 * DEFAULT_ROW_HEIGHT);
    const nearTargetX = ROW_HEADER_WIDTH + (2 * DEFAULT_COL_WIDTH) + 10;
    const nearTargetY = COL_HEADER_HEIGHT + (2 * DEFAULT_ROW_HEIGHT) + 6;
    const targetX = ROW_HEADER_WIDTH + (2 * DEFAULT_COL_WIDTH) + 60;
    const targetY = COL_HEADER_HEIGHT + (3 * DEFAULT_ROW_HEIGHT) + 18;

    fireEvent.pointerDown(grid, {
      button: 0, buttons: 1, isPrimary: true, pointerType: "mouse",
      clientX: startX,
      clientY: startY,
      pointerId: 3,
    });
    fireEvent.pointerMove(grid, {
      clientX: nearTargetX,
      clientY: nearTargetY,
      button: 0,
      buttons: 1,
      isPrimary: true,
      pointerId: 3,
      pointerType: "mouse",
    });

    expect(hasTableResizePreviewCanvas(container)).toBe(true);
    expect(Object.values(session.snapshot().workbook.tables)[0]?.range).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 1, col: 1 },
    });

    fireEvent.pointerUp(grid, {
      clientX: nearTargetX,
      clientY: nearTargetY,
      button: 0,
      buttons: 0,
      isPrimary: true,
      pointerId: 3,
      pointerType: "mouse",
    });
    expect(Object.values(session.snapshot().workbook.tables)[0]?.range).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 1, col: 1 },
    });

    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
    for (const cancel of [() => fireEvent.pointerCancel(grid, {pointerId: 5}),
      () => fireEvent.keyDown(grid, {key: "Escape"}), () => fireEvent.blur(window)]) {
      fireEvent.pointerDown(grid, {clientX: startX, clientY: startY, pointerId: 5, pointerType: "mouse", isPrimary: true, button: 0, buttons: 1});
      fireEvent.pointerMove(grid, {clientX: targetX, clientY: targetY, pointerId: 5, pointerType: "mouse", isPrimary: true, button: 0, buttons: 1});
      expect(hasTableResizePreviewCanvas(container)).toBe(true);
      cancel();
      fireEvent.pointerUp(grid, {clientX: targetX, clientY: targetY, pointerId: 5});
      expect(hasTableResizePreviewCanvas(container)).toBe(false);
      expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
      expect(session.snapshot().history).toEqual(before.history);
    }

    fireEvent.pointerDown(grid, {
      button: 0, buttons: 1, isPrimary: true, pointerType: "mouse",
      clientX: startX,
      clientY: startY,
      pointerId: 4,
    });
    fireEvent.pointerMove(grid, {
      clientX: targetX,
      clientY: targetY,
      button: 0,
      buttons: 1,
      isPrimary: true,
      pointerId: 4,
      pointerType: "mouse",
    });
    fireEvent.pointerUp(grid, {
      clientX: targetX,
      clientY: targetY,
      button: 0,
      buttons: 0,
      isPrimary: true,
      pointerId: 4,
      pointerType: "mouse",
    });

    await waitFor(() => expect(Object.values(session.snapshot().workbook.tables)[0]?.range.end).toEqual({row: 3, col: 2}));
    const table = Object.values(session.snapshot().workbook.tables)[0];
    expect(table?.range).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 3, col: 2 },
    });
    expect(table?.columns.map((column) => column.name)).toEqual(["Product", "Qty", "Region"]);
    expect(hasTableResizePreviewCanvas(container)).toBe(false);
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    const after = session.snapshot().workbook.document();
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await act(async () => {await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(after);
  });
  it("selects table column data from the top edge and the full table column on the second click", async () => {
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Product");
      await setCellInput(0, 1, "Qty");
      await setCellInput(0, 2, "Region");
      await setCellInput(1, 0, "Tea");
      await setCellInput(1, 1, "3");
      await setCellInput(1, 2, "West");
      await setCellInput(2, 0, "Coffee");
      await setCellInput(2, 1, "7");
      await setCellInput(2, 2, "East");
      expect((await session.createTableFromReference("A1:C3", true)).ok).toBe(true);
    });

    const before = session.snapshot();
    const clientX = ROW_HEADER_WIDTH + DEFAULT_COL_WIDTH + 12;
    const clientY = COL_HEADER_HEIGHT + 2;
    await clickGridCanvasPoint(container, clientX, clientY);

    expect(session.snapshot().selection).toEqual({
      activeCell: { row: 1, col: 1 },
      ranges: [{
        start: { row: 1, col: 1 },
        end: { row: 2, col: 1 },
      }],
    });

    await clickGridCanvasPoint(container, clientX, clientY);
    fireEvent.doubleClick(getGridCanvas(container), {
      clientX,
      clientY,
      button: 0,
      detail: 2,
    });

    expect(session.snapshot().selection).toEqual({
      activeCell: { row: 0, col: 1 },
      ranges: [{
        start: { row: 0, col: 1 },
        end: { row: 2, col: 1 },
      }],
    });
    expect(session.snapshot().editing).toBeNull();
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
  });

  it("tints non-active table cells after a table edge selection while preserving the active cell fill", async () => {
    const { container } = mount();
    const canvas = getGridCanvas(container);

    await act(async () => {
      await setCellInput(0, 0, "Product");
      await setCellInput(0, 1, "Qty");
      await setCellInput(0, 2, "Region");
      await setCellInput(1, 0, "Tea");
      await setCellInput(1, 1, "3");
      await setCellInput(1, 2, "West");
      await setCellInput(2, 0, "Coffee");
      await setCellInput(2, 1, "7");
      await setCellInput(2, 2, "East");
      expect((await session.createTableFromReference("A1:C3", true)).ok).toBe(true);
      setSelection({ row: 4, col: 4 }, { row: 5, col: 4 });
    });

    const before = session.snapshot();
    await waitFor(() => {
      expect(getSelectionCanvasFillRects(container).some((operation) =>
        operation.fillStyle === NORMAL_RANGE_SELECTION_FILL
      )).toBe(true);
    });

    await clickGridCanvasPoint(
      container,
      ROW_HEADER_WIDTH + DEFAULT_COL_WIDTH + 12,
      COL_HEADER_HEIGHT + 2,
    );

    await waitFor(() => {
      const fillRects = getCurrentCanvasFillRectOperations(canvas);
      const activeTableCellFills = fillRects.filter((operation) =>
        operation.x === DEFAULT_COL_WIDTH
        && operation.y === DEFAULT_ROW_HEIGHT
        && operation.width === DEFAULT_COL_WIDTH
        && operation.height === DEFAULT_ROW_HEIGHT
      );
      expect(activeTableCellFills).toEqual([{
        type: "fillRect",
        x: 100,
        y: 24,
        width: 100,
        height: 24,
        fillStyle: "#eef7fb",
      }]);
      expect(fillRects.filter((operation) =>
        operation.fillStyle === NORMAL_RANGE_SELECTION_FILL
      )).toEqual([{
        type: "fillRect",
        x: 100,
        y: 48,
        width: 100,
        height: 24,
        fillStyle: "#e8f0fe",
      }]);
    });
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
  });

  it("selects table rows from the left edge", async () => {
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Product");
      await setCellInput(0, 1, "Qty");
      await setCellInput(0, 2, "Region");
      await setCellInput(1, 0, "Tea");
      await setCellInput(1, 1, "3");
      await setCellInput(1, 2, "West");
      await setCellInput(2, 0, "Coffee");
      await setCellInput(2, 1, "7");
      await setCellInput(2, 2, "East");
      expect((await session.createTableFromReference("A1:C3", true)).ok).toBe(true);
    });

    const before = session.snapshot();
    await clickGridCanvasPoint(
      container,
      ROW_HEADER_WIDTH + 2,
      COL_HEADER_HEIGHT + (DEFAULT_ROW_HEIGHT * 2) + 8,
    );

    expect(session.snapshot().selection).toEqual({
      activeCell: { row: 2, col: 0 },
      ranges: [{
        start: { row: 2, col: 0 },
        end: { row: 2, col: 2 },
      }],
    });
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
  });

  it("selects table data from the upper-left corner and the full table on the second click", async () => {
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Product");
      await setCellInput(0, 1, "Qty");
      await setCellInput(0, 2, "Region");
      await setCellInput(1, 0, "Tea");
      await setCellInput(1, 1, "3");
      await setCellInput(1, 2, "West");
      await setCellInput(2, 0, "Coffee");
      await setCellInput(2, 1, "7");
      await setCellInput(2, 2, "East");
      expect((await session.createTableFromReference("A1:C3", true)).ok).toBe(true);
    });

    const before = session.snapshot();
    const clientX = ROW_HEADER_WIDTH + 2;
    const clientY = COL_HEADER_HEIGHT + 2;
    await clickGridCanvasPoint(container, clientX, clientY);

    expect(session.snapshot().selection).toEqual({
      activeCell: { row: 1, col: 0 },
      ranges: [{
        start: { row: 1, col: 0 },
        end: { row: 2, col: 2 },
      }],
    });

    await clickGridCanvasPoint(container, clientX, clientY);

    expect(session.snapshot().selection).toEqual({
      activeCell: { row: 0, col: 0 },
      ranges: [{
        start: { row: 0, col: 0 },
        end: { row: 2, col: 2 },
      }],
    });
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
  });  it("filters a table from its header dropdown without creating a sheet range filter", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Status");
      await setCellInput(0, 1, "Amount");
      await setCellInput(1, 0, "Open");
      await setCellInput(1, 1, "10");
      await setCellInput(2, 0, "Closed");
      await setCellInput(2, 1, "20");
      await setCellInput(3, 0, "Open");
      await setCellInput(3, 1, "30");
      expect((await session.createTableFromReference("A1:B4", true)).ok).toBe(true);
    });

    const before = session.snapshot();
    let tableId = "";
    await waitFor(() => {
      const table = Object.values(session.snapshot().workbook.tables)[0];
      expect(table).toBeTruthy();
      tableId = table!.id;
      const trigger = within(container).getByTestId("workbook-table-filter-0");
      expect(trigger.getAttribute("aria-label")).toBe("Filter Status");
    });

    await user.click(within(container).getByTestId("workbook-table-filter-0"));
    const filterDialog = within(document.body).getByRole("dialog", { name: "Filter Status" });
    await user.click(within(filterDialog).getByRole("checkbox", { name: /Closed/ }));

    await waitFor(() => {
      const state = session.snapshot();
      const table = state.workbook.tables[tableId];
      expect(table?.filter?.criteria[0]).toEqual({
        type: "equals",
        value: "Open",
      });
      expect(session.snapshot().workbook.sheet(session.snapshot().activeSheetId).filters).toEqual({});
      expect(session.snapshot().workbook.sheet(session.snapshot().activeSheetId).filteredRows).toEqual({ 2: true });
      expect(getWorkbookToolbarFilterReadModel(session.snapshot()).canClearFilters).toBe(false);
    });

    await user.click(within(filterDialog).getByRole("button", { name: "Clear filter" }));
    await waitFor(() => {
      const state = session.snapshot();
      expect(state.workbook.tables[tableId]?.filter).toEqual({criteria: {}, hiddenRows: {}});
      expect(session.snapshot().workbook.sheet(session.snapshot().activeSheetId).filteredRows).toEqual({});
    });
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 2);
    await act(async () => {for (let index = 0; index < 2; index++) await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  });

  it("sorts a table from its header dropdown and marks the sorted header", async () => {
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
      expect((await session.createTableFromReference("A1:B4", true)).ok).toBe(true);
    });

    const before = session.snapshot();
    let tableId = "";
    await waitFor(() => {
      const table = Object.values(session.snapshot().workbook.tables)[0];
      expect(table).toBeTruthy();
      tableId = table!.id;
      const amountFilterButton = within(container).getByTestId("workbook-table-filter-1");
      expect(amountFilterButton.getAttribute("data-sorted")).toBe("false");
      expect(amountFilterButton.style.background).toBe("var(--color-surface)");
    });

    await user.click(within(container).getByTestId("workbook-table-filter-1"));
    const filterDialog = within(document.body).getByRole("dialog", { name: "Filter Amount" });
    await user.click(within(filterDialog).getByRole("button", { name: "Ascending" }));

    await waitFor(() => {
      const state = session.snapshot();
      expect(getCellData(state.activeSheetId, 1, 0)?.input).toBe("Open");
      expect(getCellData(state.activeSheetId, 2, 0)?.input).toBe("Closed");
      expect(getCellData(state.activeSheetId, 3, 0)?.input).toBe("Pending");
      expect(state.workbook.tables[tableId]?.filter?.sort).toEqual({
        kind: "value",
        col: 1,
        order: "asc",
      });
      expect(session.snapshot().workbook.sheet(session.snapshot().activeSheetId).filters).toEqual({});
      const amountFilterButton = within(container).getByTestId("workbook-table-filter-1");
      expect(amountFilterButton.getAttribute("data-sorted")).toBe("true");
      expect(amountFilterButton.style.background).toBe("var(--color-accent-subtle)");
    });

    await user.click(within(container).getByTestId("workbook-table-filter-1"));
    const reopenedDialog = within(document.body).getByRole("dialog", { name: "Filter Amount" });
    expect(within(reopenedDialog).getByRole("button", { name: "Ascending" }).getAttribute("aria-pressed"))
      .toBe("true");
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    await act(async () => {for (let index = 0; index < 1; index++) await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  });

  it("edits table body rows from the cell context menu", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Product");
      await setCellInput(0, 1, "Qty");
      await setCellInput(1, 0, "Tea");
      await setCellInput(1, 1, "3");
      await setCellInput(2, 0, "Coffee");
      await setCellInput(2, 1, "4");
      expect((await session.createTableFromReference("A1:B3", true)).ok).toBe(true);
      const table = Object.values(session.snapshot().workbook.tables)[0];
      expect(table).toBeTruthy();
      expect((await session.execute({kind: "table.setTotalsVisible", tableId: table!.id, visible: true})).status).toBe("committed");
      expect((await session.execute({kind: "table.setColumnTotal", tableId: table!.id, columnId: table!.columns[1]!.id, total: {kind: "aggregate", function: "sum"}})).status).toBe("committed");
      setActiveCell({ row: 1, col: 0 });
    });

    const before = session.snapshot();
    rightClickCell(container, 1, 0);
    let menu = await within(document.body).findByRole("menu", { name: "Cell actions" });
    let tableMenu = contextSubmenu(menu, "Table");
    expect(within(tableMenu).getByRole("menuitem", { name: "Insert rows above" })).toBeTruthy();
    expect(within(tableMenu).getByRole("menuitem", { name: "Insert rows below" })).toBeTruthy();
    expect(within(tableMenu).getByRole("menuitem", { name: "Delete rows" })).toBeTruthy();

    await user.click(within(tableMenu).getByRole("menuitem", { name: "Insert rows below" }));

    await waitFor(() => {
      const state = session.snapshot();
      const table = Object.values(state.workbook.tables)[0];
      expect(table?.range).toEqual({
        start: { row: 0, col: 0 },
        end: { row: 4, col: 1 },
      });
      expect(getCellData(state.activeSheetId, 2, 0)).toBeUndefined();
      expect(getCellData(state.activeSheetId, 4, 1)?.input).toBe("=SUBTOTAL(109,Table1[Qty])");
      expect(state.selection.ranges[0]).toEqual({
        start: { row: 2, col: 0 },
        end: { row: 2, col: 1 },
      });
    });

    rightClickCell(container, 2, 0);
    menu = await within(document.body).findByRole("menu", { name: "Cell actions" });
    tableMenu = contextSubmenu(menu, "Table");
    await user.click(within(tableMenu).getByRole("menuitem", { name: "Delete rows" }));

    await waitFor(() => {
      const state = session.snapshot();
      const table = Object.values(state.workbook.tables)[0];
      expect(table?.range).toEqual({
        start: { row: 0, col: 0 },
        end: { row: 3, col: 1 },
      });
      expect(getCellData(state.activeSheetId, 3, 1)?.input).toBe("=SUBTOTAL(109,Table1[Qty])");
    });
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 2);
    await act(async () => {await session.undo(); await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  });

  it("edits table columns from the cell context menu", async () => {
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
      expect((await session.createTableFromReference("A1:C3", true)).ok).toBe(true);
      const table = Object.values(session.snapshot().workbook.tables)[0];
      expect(table).toBeTruthy();
      expect((await session.execute({kind: "table.setTotalsVisible", tableId: table!.id, visible: true})).status).toBe("committed");
      expect((await session.execute({kind: "table.setColumnTotal", tableId: table!.id, columnId: table!.columns[2]!.id, total: {kind: "aggregate", function: "sum"}})).status).toBe("committed");
      setActiveCell({ row: 1, col: 1 });
    });

    const before = session.snapshot();
    rightClickCell(container, 1, 1);
    let menu = await within(document.body).findByRole("menu", { name: "Cell actions" });
    let tableMenu = contextSubmenu(menu, "Table");
    expect(within(tableMenu).getByRole("menuitem", { name: "Insert columns left" })).toBeTruthy();
    expect(within(tableMenu).getByRole("menuitem", { name: "Insert columns right" })).toBeTruthy();
    expect(within(tableMenu).getByRole("menuitem", { name: "Delete columns" })).toBeTruthy();

    await user.click(within(tableMenu).getByTestId("workbook-context-table.column.insertBefore"));

    await waitFor(() => {
      const state = session.snapshot();
      const table = Object.values(state.workbook.tables)[0];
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
      expect(getCellData(state.activeSheetId, 3, 3)?.input).toBe("=SUBTOTAL(109,Table1[Price])");
      expect(state.selection.ranges[0]).toEqual({
        start: { row: 0, col: 1 },
        end: { row: 3, col: 1 },
      });
    });

    rightClickCell(container, 1, 1);
    menu = await within(document.body).findByRole("menu", { name: "Cell actions" });
    tableMenu = contextSubmenu(menu, "Table");
    await user.click(within(tableMenu).getByTestId("workbook-context-table.column.delete"));

    await waitFor(() => {
      const state = session.snapshot();
      const table = Object.values(state.workbook.tables)[0];
      expect(table?.range).toEqual({
        start: { row: 0, col: 0 },
        end: { row: 3, col: 2 },
      });
      expect(table?.columns.map((column) => column.name)).toEqual(["Product", "Qty", "Price"]);
      expect(getCellData(state.activeSheetId, 3, 2)?.input).toBe("=SUBTOTAL(109,Table1[Price])");
    });
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 2);
    await act(async () => {await session.undo(); await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  });

  it("uses visible table bounds for hidden-header table column context actions", async () => {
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
      expect((await session.createTableFromReference("A1:C3", true)).ok).toBe(true);
      const table = Object.values(session.snapshot().workbook.tables)[0];
      expect(table).toBeTruthy();
      expect((await session.execute({kind: "table.setStyle", tableId: table!.id, options: {showHeaderRow: false}})).status).toBe("committed");
      setActiveCell({ row: 1, col: 1 });
    });

    const before = session.snapshot();
    rightClickCell(container, 0, 1);
    let menu = await within(document.body).findByRole("menu", { name: "Cell actions" });
    expect(within(menu).queryByRole("group", { name: "Table" })).toBeNull();

    rightClickCell(container, 1, 1);
    menu = await within(document.body).findByRole("menu", { name: "Cell actions" });
    let tableMenu = contextSubmenu(menu, "Table");
    await user.click(within(tableMenu).getByTestId("workbook-context-table.column.insertBefore"));

    await waitFor(() => {
      const state = session.snapshot();
      const table = Object.values(state.workbook.tables)[0];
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
    menu = await within(document.body).findByRole("menu", { name: "Cell actions" });
    tableMenu = contextSubmenu(menu, "Table");
    await user.click(within(tableMenu).getByTestId("workbook-context-table.column.delete"));

    await waitFor(() => {
      const state = session.snapshot();
      const table = Object.values(state.workbook.tables)[0];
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
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 2);
    await act(async () => {await session.undo(); await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  });

  it("updates table style options from the toolbar", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Product");
      await setCellInput(0, 1, "Qty");
      await setCellInput(0, 2, "Amount");
      await setCellInput(0, 3, "Tax");
      await setCellInput(1, 0, "Tea");
      await setCellInput(1, 1, "3");
      await setCellInput(1, 2, "30");
      await setCellInput(1, 3, "3");
      await setCellInput(2, 0, "Coffee");
      await setCellInput(2, 1, "2");
      await setCellInput(2, 2, "20");
      await setCellInput(2, 3, "2");
      expect((await session.createTableFromReference("A1:D3", true)).ok).toBe(true);
      setActiveCell({ row: 1, col: 0 });
    });

    let tableId = "";
    await waitFor(() => {
      const table = Object.values(session.snapshot().workbook.tables)[0];
      expect(table).toBeTruthy();
      tableId = table!.id;
      expect(within(container).getByTestId("workbook-table-filter-0")).toBeTruthy();
    });
    const canvas = getGridCanvas(container);
    await waitFor(() => {
      expect(findLastCanvasTextOperation(canvas, "Product")).toBeTruthy();
      expect(findLastCanvasTextOperation(canvas, "Tea")).toBeTruthy();
    });

    await act(async () => {
      const table = session.snapshot().workbook.tables[tableId]!;
      expect((await session.execute({kind: "session.setTableColumnFilter", tableId,
        columnId: table.columns[0]!.id, criterion: {type: "equals", value: "Tea"}})).status).toBe("committed");
    });
    await waitFor(() => {
      const state = session.snapshot();
      expect(state.workbook.tables[tableId]?.filter?.criteria[0]).toEqual({ type: "equals", value: "Tea" });
      expect(session.snapshot().workbook.sheet(session.snapshot().activeSheetId).filteredRows).toEqual({ 2: true });
    });

    const before = session.snapshot();
    runAppMenuCommand(container, "table-options");
    const tableMenu = within(container).getByTestId("workbook-table-design-panel");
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
      const state = session.snapshot();
      const table = state.workbook.tables[tableId];
      expect(table?.style).toMatchObject({
        showHeaderRow: false,
        showFilterButtons: false,
        bandedRows: false,
        bandedColumns: true,
        firstColumn: true,
        lastColumn: true,
      });
      expect(table?.filter).toBeUndefined();
      expect(session.snapshot().workbook.sheet(session.snapshot().activeSheetId).filteredRows).toEqual({});
    });
    expect(within(container).queryByTestId("workbook-table-filter-0")).toBeNull();

    await waitFor(() => {
      expect(getCurrentCanvasFillRectOperations(canvas).length).toBeGreaterThan(0);
      expect(findLastCanvasTextOperation(canvas, "Tea")?.font).toContain("700");
      expect(findLastCanvasTextOperation(canvas, "Product")).toBeUndefined();
      expect(findLastCanvasTextOperation(canvas, "Amount")).toBeUndefined();
    });
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 6);
    await act(async () => {for (let index = 0; index < 6; index++) await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  });

  it("cancels table sort and duplicate cleanup without changing the workbook", async () => {
    const user = userEvent.setup();
    const {container} = mount();
    await act(async () => {
      await setCellInput(0, 0, "Region");
      await setCellInput(0, 1, "Product");
      await setCellInput(1, 0, "West");
      await setCellInput(1, 1, "Tea");
      expect((await session.createTableFromReference("A1:B2", true)).ok).toBe(true);
      setActiveCell({row: 1, col: 0});
    });
    const before = session.snapshot();
    runAppMenuCommand(container, "table-options");
    const controls = within(container).getByTestId("workbook-table-design-panel");
    await user.selectOptions(within(controls).getByRole("combobox", {name: "Order 1"}), "desc");
    // The sort draft is one-shot: closing the panel discards it without sorting.
    await user.click(within(controls).getByRole("button", {name: "Close inspector"}));
    expect(within(container).queryByTestId("workbook-table-design-panel")).toBeNull();
    await waitFor(() => expect(document.activeElement).toBe(within(container).getByTestId("workbook-grid")));
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);

    runAppMenuCommand(container, "remove-duplicates");
    const dialog = within(document.body).getByRole("dialog", {name: "Remove duplicates"});
    await user.click(within(dialog).getByRole("checkbox", {name: "Product"}));
    await user.click(within(dialog).getByRole("button", {name: "Cancel"}));
    await waitFor(() => {
      expect(within(document.body).queryByRole("dialog", {name: "Remove duplicates"})).toBeNull();
      expect(document.activeElement).toBe(within(container).getByTestId("workbook-grid"));
    });
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
  });

  it("fills calculated table columns from formula bar edits", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Product");
      await setCellInput(0, 1, "Qty");
      await setCellInput(0, 2, "Price");
      await setCellInput(0, 3, "Amount");
      await setCellInput(1, 0, "Tea");
      await setCellInput(1, 1, "2");
      await setCellInput(1, 2, "5");
      await setCellInput(2, 0, "Coffee");
      await setCellInput(2, 1, "3");
      await setCellInput(2, 2, "7");
      expect((await session.createTableFromReference("A1:D3", true)).ok).toBe(true);
      setActiveCell({ row: 1, col: 3 });
    });

    const before = session.snapshot();
    const formulaBarInput = within(container).getByRole("textbox", {name: "Formula bar"});
    await user.click(formulaBarInput);
    fireEvent.change(formulaBarInput, {
      target: { value: "=[@Qty]*[@Price]" },
    });
    fireEvent.keyDown(formulaBarInput, { key: "Enter", code: "Enter" });

    await waitFor(() => {
      const state = session.snapshot();
      const table = Object.values(state.workbook.tables)[0];
      expect(table?.columns[3]?.calculatedFormula).toBe("=[@Qty]*[@Price]");
      expect(getCellData(state.activeSheetId, 1, 3)?.input).toBe("=[@Qty]*[@Price]");
      expect(getCellData(state.activeSheetId, 2, 3)?.input).toBe("=[@Qty]*[@Price]");
      expect(unwrapCellValue(getCellData(state.activeSheetId, 1, 3)?.value ?? null)).toBe(10);
      expect(unwrapCellValue(getCellData(state.activeSheetId, 2, 3)?.value ?? null)).toBe(21);
    });
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    const calculated = session.snapshot().workbook.document();
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await act(async () => {await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(calculated);
  });

  it("sorts the active table from the toolbar dialog", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Region");
      await setCellInput(0, 1, "Product");
      await setCellInput(0, 2, "Qty");
      await setCellInput(1, 0, "West");
      await setCellInput(1, 1, "Tea");
      await setCellInput(1, 2, "1");
      await setCellInput(2, 0, "East");
      await setCellInput(2, 1, "Pear");
      await setCellInput(2, 2, "2");
      await setCellInput(2, 4, "outside");
      await setCellInput(3, 0, "East");
      await setCellInput(3, 1, "Banana");
      await setCellInput(3, 2, "5");
      expect((await session.createTableFromReference("A1:C4", true)).ok).toBe(true);
      setActiveCell({ row: 1, col: 0 });
    });

    const before = session.snapshot();
    const table = Object.values(before.workbook.tables)[0]!;
    runAppMenuCommand(container, "table-options");
    const panel = within(container).getByTestId("workbook-table-design-panel");
    await user.click(within(panel).getByRole("button", {name: "Add level"}));
    await user.selectOptions(within(panel).getByRole("combobox", {name: "Then by 2"}), table.columns[2]!.id);
    await user.selectOptions(within(panel).getByRole("combobox", {name: "Order 2"}), "desc");
    await user.click(within(panel).getByRole("button", {name: "Apply"}));

    await waitFor(() => {
      const state = session.snapshot();
      expect(getCellData(state.activeSheetId, 1, 1)?.input).toBe("Banana");
      expect(getCellData(state.activeSheetId, 2, 1)?.input).toBe("Pear");
      expect(getCellData(state.activeSheetId, 3, 1)?.input).toBe("Tea");
      expect(getCellData(state.activeSheetId, 2, 4)?.input).toBe("outside");
      expect(Object.values(state.workbook.tables)[0]?.filter?.sort).toEqual({
        kind: "value",
        col: 0,
        order: "asc",
      });
    });
    await waitFor(() => {
      expect(within(document.body).getByTestId("workbook-grid")).toBe(document.activeElement);
      // The panel stays open on its table after sorting.
      expect(within(container).getByTestId("workbook-table-design-panel")).toBe(panel);
    });
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  });

  it("creates a table from the compact Create table dialog", async () => {
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Product");
      await setCellInput(0, 1, "Qty");
      await setCellInput(1, 0, "Tea");
      await setCellInput(1, 1, "3");
      setActiveCell({ row: 1, col: 1 });
    });

    const before = session.snapshot();
    fireEvent.keyDown(within(container).getByTestId("workbook-grid"), { key: "t", ctrlKey: true });

    const dialog = within(document.body).getByRole("dialog", { name: "Create table" });
    const input = within(dialog).getByTestId("workbook-create-table-range") as HTMLInputElement;
    expect(input.value).toBe("=$A$1:$B$2");
    // The range field picks from the grid itself: there is no separate "Use current selection" link.
    expect(within(dialog).queryByRole("button", { name: "Use current selection" })).toBeNull();
    expect(within(dialog).getByRole("button", { name: "Select range from the sheet" })).toBeTruthy();

    fireEvent.click(within(dialog).getByRole("button", { name: "OK" }));

    await waitFor(() => {
      expect(Object.values(session.snapshot().workbook.tables)).toHaveLength(1);
    });
    const table = Object.values(session.snapshot().workbook.tables)[0];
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
    expect(session.snapshot().selection).toMatchObject({
      activeCell: { row: 0, col: 0 },
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 1, col: 1 } }],
    });
    const canvas = getGridCanvas(container);
    await waitFor(() => {
      expect(getCurrentCanvasFillRectOperations(canvas).length).toBeGreaterThan(0);
      expect(findLastCanvasTextOperation(canvas, "Product")).toBeTruthy();
    });
    expect(within(document.body).queryByRole("dialog", { name: "Create table" })).toBeNull();
    expect(appMenuItem(container, "create-table").dataset.commandId).toBe("create-table");
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    await act(async () => {for (let index = 0; index < 1; index++) await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  });

  it("renames and converts the active table from the toolbar", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Product");
      await setCellInput(0, 1, "Qty");
      await setCellInput(1, 0, "Tea");
      await setCellInput(1, 1, "3");
      expect((await session.createTableFromReference("A1:B2", true)).ok).toBe(true);
    });

    const before = session.snapshot();
    runAppMenuCommand(container, "table-options");
    const tableMenu = within(container).getByTestId("workbook-table-design-panel");
    const nameInput = within(tableMenu).getByRole("textbox", {name: "Table name"}) as HTMLInputElement;
    expect(nameInput.value).toBe("Table1");

    await user.clear(nameInput);
    await user.type(nameInput, "SalesData{Enter}");

    await waitFor(() => {
      const table = Object.values(session.snapshot().workbook.tables)[0];
      expect(table?.name).toBe("SalesData");
      expect((within(tableMenu).getByRole("textbox", {name: "Table name"}) as HTMLInputElement).value)
        .toBe("SalesData");
    });

    const renamedInput = within(tableMenu).getByRole("textbox", {name: "Table name"}) as HTMLInputElement;
    await user.clear(renamedInput);
    await user.type(renamedInput, "A1{Enter}");

    await waitFor(() => {
      const invalidInput = within(tableMenu).getByRole("textbox", {name: "Table name"}) as HTMLInputElement;
      expect(invalidInput.value).toBe("A1");
      expect(within(tableMenu).getByRole("alert")).toBeTruthy();
      expect(Object.values(session.snapshot().workbook.tables)[0]?.name).toBe("SalesData");
    });

    await user.click(within(tableMenu).getByRole("button", { name: "Convert to range" }));

    await waitFor(() => {
      expect(Object.values(session.snapshot().workbook.tables)).toHaveLength(0);
    });
    expect(getCellData(
      session.snapshot().activeSheetId,
      0,
      0,
    )?.input).toBe("Product");
    expect(within(container).queryByTestId("workbook-table-design-panel")).toBeNull();
    expect(hasTableResizeHandleCanvas(container)).toBe(false);
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 2);
    await act(async () => {for (let index = 0; index < 2; index++) await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  });

  it("removes table duplicates from the toolbar dialog", async () => {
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
      await setCellInput(3, 0, "Tea");
      await setCellInput(3, 1, "2");
      await setCellInput(3, 2, "9");
      await setCellInput(3, 4, "outside");
      await setCellInput(4, 0, "Mint");
      await setCellInput(4, 1, "4");
      await setCellInput(4, 2, "11");
      expect((await session.createTableFromReference("A1:C5", true)).ok).toBe(true);
      setActiveCell({ row: 1, col: 0 });
    });

    const before = session.snapshot();
    runAppMenuCommand(container, "remove-duplicates");

    const dialog = within(document.body).getByRole("dialog", { name: "Remove duplicates" });
    const priceCheckbox = within(dialog).getByRole("checkbox", { name: "Price" }) as HTMLInputElement;
    expect(priceCheckbox.checked).toBe(true);
    await user.click(priceCheckbox);
    await user.click(within(dialog).getByRole("button", { name: "OK" }));

    await waitFor(() => {
      const state = session.snapshot();
      const table = Object.values(state.workbook.tables)[0];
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
    expect(within(dialog).getByRole("status").textContent).toBe("Duplicate rows removed: 1. Unique rows remaining: 3.");
    await user.click(within(dialog).getByRole("button", {name: "OK"}));
    await waitFor(() => {
      expect(within(document.body).queryByRole("dialog", { name: "Remove duplicates" })).toBeNull();
      expect(within(document.body).getByTestId("workbook-grid")).toBe(document.activeElement);
    });
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    await act(async () => {for (let index = 0; index < 1; index++) await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  });

});

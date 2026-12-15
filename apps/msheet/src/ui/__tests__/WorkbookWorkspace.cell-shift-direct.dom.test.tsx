// @vitest-environment jsdom
import {afterEach, beforeEach, describe, expect, it, vi} from "vitest";
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import {createWorkbookSession, type WorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import type {SelectionState} from "@msheet/core";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {mockGridLayout} from "./grid-canvas-dom-test-harness";
import {appMenuItem} from "./workbook-toolbar-test-helpers";

// Insert/Delete cells skip the dialog for whole rows or columns, as Excel does (Excel 16.114 Mac, probed
// 2026-10-22), and ask otherwise. The session read model decides; every entry point follows it.
describe("Insert and Delete cells entry points", () => {
  let session: WorkbookSession, controller: WorkbookInteractionController;
  const onError = vi.fn(), sheetId = "sheet-1";
  beforeEach(async () => {
    mockGridLayout();
    session = createWorkbookSession({rows: 20, cols: 4}, onError);
    controller = new WorkbookInteractionController(session, onError);
    await session.pasteText("11\n21\n31\n41\n51\n61");
    session.clearHistory();
  });
  afterEach(() => {cleanup(); controller.dispose(); session.dispose(); expect(onError).not.toHaveBeenCalled(); onError.mockClear(); vi.restoreAllMocks(); localStorage.clear();});
  const mount = () => render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" onError={onError} viewport={{width: 1200, height: 800, scrollLeft: 0, scrollTop: 0}} />);
  const grid = (container: HTMLElement) => within(container).getByTestId("workbook-grid");
  const columnA = () => Array.from({length: 8}, (_, row) => session.snapshot().workbook.cell(sheetId, {row, col: 0})?.input ?? "");
  const wholeRows = (...rows: number[]): SelectionState => ({activeCell: {row: rows[0], col: 0}, ranges: rows.map(row => ({start: {row, col: 0}, end: {row, col: 3}}))});
  const select = (selection: SelectionState) => act(() => session.select(sheetId, selection));
  const selectWhole = (selection: SelectionState, axis: "row" | "column" = "row") => act(async () => {
    const key = axis === "row" ? "row" : "col";
    for (const [index, range] of selection.ranges.entries()) {
      await session.selectHeader(sheetId, {kind: axis, index: range.start[key]}, false, index > 0);
      if (range.end[key] !== range.start[key]) await session.selectHeader(sheetId, {kind: axis, index: range.end[key]}, true);
    }
    session.select(sheetId, {...session.snapshot().selection, activeCell: selection.activeCell});
  });
  const cellsMenuItem = (container: HTMLElement, commandId: "insert-cells" | "delete-cells") => {
    const item = appMenuItem(container, commandId);
    expect(item.textContent).toContain(commandId === "insert-cells" ? "Insert cells…" : "Delete cells…");
    return item;
  };
  const dialogs = () => within(document.body).queryAllByRole("dialog").map(dialog => dialog.getAttribute("aria-label") ?? dialog.textContent);

  it("inserts whole rows from the menu without opening the dialog, as one undo entry", async () => {
    const user = userEvent.setup(), {container} = mount();
    await selectWhole({activeCell: {row: 1, col: 0}, ranges: [{start: {row: 1, col: 0}, end: {row: 2, col: 3}}]});
    await user.click(cellsMenuItem(container, "insert-cells"));
    await waitFor(() => expect(columnA()).toEqual(["11", "", "", "21", "31", "41", "51", "61"]));
    expect(within(document.body).queryByRole("dialog", {name: "Insert cells"})).toBeNull();
    expect(session.snapshot().history.undoDepth).toBe(1);
  });

  it("deletes whole rows selected apart from the command finder without the dialog", async () => {
    const user = userEvent.setup();
    mount();
    await selectWhole(wholeRows(1, 4));
    fireEvent.keyDown(document, {key: "/", altKey: true});
    const finder = within(document.body).getByRole("dialog", {name: "Command finder"});
    await user.type(within(finder).getByTestId("command-finder-input"), "delete cells");
    await user.click(within(finder).getByRole("option", {name: /^Delete cells…/}));
    await waitFor(() => expect(columnA()).toEqual(["11", "31", "41", "61", "", "", "", ""]));
    expect(within(document.body).queryByRole("dialog", {name: "Delete cells"})).toBeNull();
    expect(session.snapshot().history.undoDepth).toBe(1);
  });

  it("opens the dialog from the menu for a partial or disjoint partial selection", async () => {
    const user = userEvent.setup(), {container} = mount();
    await select({activeCell: {row: 1, col: 0}, ranges: [{start: {row: 1, col: 0}, end: {row: 2, col: 1}}]});
    await user.click(cellsMenuItem(container, "insert-cells"));
    let dialog = await within(document.body).findByRole("dialog", {name: "Insert cells"});
    await user.click(within(dialog).getByRole("button", {name: "Cancel"}));
    await waitFor(() => expect(within(document.body).queryByRole("dialog", {name: "Insert cells"})).toBeNull());
    await select({activeCell: {row: 4, col: 0}, ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 1}}, {start: {row: 4, col: 0}, end: {row: 4, col: 1}}]});
    await user.click(cellsMenuItem(container, "delete-cells"));
    dialog = await within(document.body).findByRole("dialog", {name: "Delete cells"});
    expect(within(dialog).getAllByRole("radio")).toHaveLength(4);
    expect(columnA()).toEqual(["11", "21", "31", "41", "51", "61", "", ""]);
  });

  it("runs Ctrl+Shift+= and Ctrl+- directly for whole rows and opens the dialog otherwise", async () => {
    const {container} = mount();
    await selectWhole(wholeRows(1));
    expect(fireEvent.keyDown(grid(container), {key: "+", code: "Equal", ctrlKey: true, shiftKey: true})).toBe(false);
    await waitFor(() => expect(columnA()).toEqual(["11", "", "21", "31", "41", "51", "61", ""]));
    await selectWhole(wholeRows(1));
    expect(fireEvent.keyDown(grid(container), {key: "-", code: "Minus", metaKey: true})).toBe(false);
    await waitFor(() => expect(columnA()).toEqual(["11", "21", "31", "41", "51", "61", "", ""]));
    expect(session.snapshot().history.undoDepth).toBe(2);
    expect(dialogs()).toEqual([]);
    await act(() => session.selectCell(sheetId, {row: 1, col: 0}));
    expect(fireEvent.keyDown(grid(container), {key: "-", code: "Minus", ctrlKey: true})).toBe(false);
    const dialog = await within(document.body).findByRole("dialog", {name: "Delete cells"});
    fireEvent.keyDown(dialog, {key: "Escape"});
    await waitFor(() => expect(within(document.body).queryByRole("dialog", {name: "Delete cells"})).toBeNull());
    expect(fireEvent.keyDown(grid(container), {key: "=", code: "Equal", ctrlKey: true, shiftKey: true})).toBe(false);
    expect(await within(document.body).findByRole("dialog", {name: "Insert cells"})).toBeTruthy();
    expect(columnA()).toEqual(["11", "21", "31", "41", "51", "61", "", ""]);
  });

  it("disables the menu item when the direct option is unavailable and leaves the shortcut to the browser", async () => {
    await act(async () => {await session.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, insertRows: true}}});});
    const user = userEvent.setup(), {container} = mount();
    await selectWhole(wholeRows(1, 4));
    const remove = cellsMenuItem(container, "delete-cells");
    expect((remove as HTMLButtonElement).disabled).toBe(true);
    await user.keyboard("{Escape}");
    expect(fireEvent.keyDown(grid(container), {key: "-", code: "Minus", ctrlKey: true})).toBe(true);
    expect((cellsMenuItem(container, "insert-cells") as HTMLButtonElement).disabled).toBe(false);
    expect(columnA()).toEqual(["11", "21", "31", "41", "51", "61", "", ""]);
    expect(dialogs()).toEqual([]);
  });

  it("shows a rejected direct insert in the message area", async () => {
    // A column insert that would push content past the last column is rejected by the workbook.
    controller.dispose(); session.dispose();
    session = createWorkbookSession({rows: 20, cols: 16384}, onError); controller = new WorkbookInteractionController(session, onError);
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 16383, input: "last"}]});
    const {container} = mount();
    await selectWhole({activeCell: {row: 0, col: 1}, ranges: [{start: {row: 0, col: 1}, end: {row: 19, col: 1}}]}, "column");
    const before = session.snapshot().workbook.document(), history = session.snapshot().history;
    fireEvent.keyDown(grid(container), {key: "+", code: "Equal", ctrlKey: true, shiftKey: true});
    const message = await within(container).findByTestId("workbook-message-text");
    expect(message.textContent?.length).toBeGreaterThan(0);
    expect(session.snapshot().workbook.document()).toEqual(before);
    expect(session.snapshot().history).toEqual(history);
    expect(dialogs()).toEqual([]);
  });

  it("offers the row context menu, not the cell dialog, for whole rows and inserts directly", async () => {
    const user = userEvent.setup(), {container} = mount();
    await selectWhole(wholeRows(1, 4));
    fireEvent.contextMenu(grid(container), {clientX: 60, clientY: 34 + 4 * 24});
    const menu = await within(document.body).findByRole("menu", {name: "Row actions"});
    expect(within(menu).queryByRole("menuitem", {name: /Insert cells/})).toBeNull();
    await user.click(within(menu).getByRole("menuitem", {name: "Insert rows above"}));
    await waitFor(() => expect(columnA()).toEqual(["11", "", "21", "31", "41", "", "51", "61"]));
    expect(session.snapshot().history.undoDepth).toBe(1);
    expect(dialogs()).toEqual([]);
  });

  it("disables menu, finder, shortcut and row context menu alike for rows apart that touch a PivotTable", async () => {
    await act(async () => {
      expect((await session.execute({kind: "pivot.createOnNewSheet", name: "Report", sheetName: "Report",
        source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, fieldIds: ["value"], refreshPolicy: "manual"},
        definition: {rowFieldIds: ["value"], columnFieldIds: [], filters: [], measures: []}})).status).toBe("committed");
    });
    const report = session.snapshot().workbook.pivotReports()[0];
    const top = Math.min(report.range!.start.row, report.range!.end.row), bottom = Math.max(report.range!.start.row, report.range!.end.row);
    const user = userEvent.setup(), {container} = mount();
    await act(async () => {
      await session.selectHeader(report.sheetId, {kind: "row", index: top});
      await session.selectHeader(report.sheetId, {kind: "row", index: bottom + 3}, false, true);
    });
    const before = session.snapshot().workbook.document();
    expect((cellsMenuItem(container, "insert-cells") as HTMLButtonElement).disabled).toBe(true);
    await user.keyboard("{Escape}");
    fireEvent.keyDown(document, {key: "/", altKey: true});
    const finder = within(document.body).getByRole("dialog", {name: "Command finder"});
    await user.type(within(finder).getByTestId("command-finder-input"), "delete cells");
    expect((within(finder).getByRole("option", {name: /^Delete cells…/}) as HTMLButtonElement).disabled).toBe(true);
    fireEvent.keyDown(within(finder).getByTestId("command-finder-input"), {key: "Escape"});
    await waitFor(() => expect(dialogs()).toEqual([]));
    expect(fireEvent.keyDown(grid(container), {key: "+", code: "Equal", ctrlKey: true, shiftKey: true})).toBe(true);
    expect(fireEvent.keyDown(grid(container), {key: "-", code: "Minus", ctrlKey: true})).toBe(true);
    fireEvent.contextMenu(grid(container), {clientX: 60, clientY: 34 + (bottom + 3) * 24});
    const menu = await within(document.body).findByRole("menu", {name: "Row actions"});
    for (const name of ["Insert rows above", "Delete rows"])
      expect((within(menu).getByRole("menuitem", {name}) as HTMLButtonElement).disabled).toBe(true);
    expect(session.snapshot().workbook.document()).toEqual(before);
    expect(dialogs()).toEqual([]);
  });
});

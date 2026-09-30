// @vitest-environment jsdom
import {afterEach, beforeEach, describe, expect, it, vi} from "vitest";
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import {createWorkbookSession, type WorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import type {CellCoord} from "@msheet/core";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {mockGridLayout} from "./grid-canvas-dom-test-harness";
vi.mock("@msheet/workbook", () => {throw Error("Current navigation tests must not load the legacy engine.");});
vi.mock("../../store/spreadsheet-store", () => {throw Error("Current navigation tests must not load the legacy store.");});
describe("current workspace Go To, Find and Replace", () => {
  let session: WorkbookSession, controller: WorkbookInteractionController;
  const onError = vi.fn();
  beforeEach(() => {mockGridLayout(); session = createWorkbookSession({rows: 20, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, onError); controller = new WorkbookInteractionController(session, onError);});
  afterEach(() => {cleanup(); controller.dispose(); session.dispose(); expect(onError).not.toHaveBeenCalled(); onError.mockClear(); vi.restoreAllMocks(); localStorage.clear();});
  const mount = () => render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" onError={onError} viewport={{width: 1200, height: 800, scrollLeft: 0, scrollTop: 0}} />);
  const setCellInput = async (row: number, col: number, input: string) => expect((await session.execute({kind: "cells.write", sheetId: session.snapshot().activeSheetId, writes: [{row, col, input}]})).status).toBe("committed");
  const setActiveCell = (cell: CellCoord) => session.select(session.snapshot().activeSheetId, {activeCell: cell, ranges: [{start: cell, end: cell}]});
  it("opens Go To from the keyboard and moves the active selection", async () => {
    const user = userEvent.setup();
    const {container} = mount();
    const grid = within(container).getByTestId("workbook-grid");

    act(() => { expect(session.copySelection().status).toBe("copied"); });
    const before = session.snapshot();
    expect(before.clipboardOverlayVisible).toBe(true);
    fireEvent.keyDown(grid, { key: "F5" });

    const dialog = within(document.body).getByRole("dialog", { name: "Go To" });
    const input = within(dialog).getByLabelText("Reference") as HTMLInputElement;
    await user.clear(input);
    await user.type(input, "D5{Enter}");

    await waitFor(() => {
      expect(session.snapshot().selection).toMatchObject({
        activeCell: { row: 4, col: 3 },
        ranges: [{ start: { row: 4, col: 3 }, end: { row: 4, col: 3 } }],
      });
    });
    expect(within(document.body).queryByRole("dialog", { name: "Go To" })).toBeNull();
    expect(session.snapshot().recentGoToTargets).toEqual(["D5"]);
    expect(session.snapshot().clipboardOverlayVisible).toBe(false);
    expect(session.snapshot().clipboard).toBe(before.clipboard);
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
  });

  it("opens compact Find from the keyboard and selects matches", async () => {
    const user = userEvent.setup();
    const {container} = mount();
    const grid = within(container).getByTestId("workbook-grid");

    await act(async () => {
      await setCellInput(0, 0, "needle");
      await setCellInput(0, 2, "needle");
      await setCellInput(1, 0, "=SUM(2,3)");
      setActiveCell({ row: 0, col: 0 });
      expect(session.copySelection().status).toBe("copied");
    });

    const before = session.snapshot();
    expect(before.clipboardOverlayVisible).toBe(true);
    fireEvent.keyDown(grid, { key: "f", ctrlKey: true });

    const dialog = within(document.body).getByRole("dialog", { name: "Find" });
    const input = within(dialog).getByLabelText("Find what") as HTMLInputElement;
    await user.type(input, "needle");
    await user.click(within(dialog).getByRole("button", { name: "Find Next" }));

    await waitFor(() => {
      expect(session.snapshot().selection).toMatchObject({
        activeCell: { row: 0, col: 2 },
        ranges: [{ start: { row: 0, col: 2 }, end: { row: 0, col: 2 } }],
      });
    });
    expect(within(document.body).getByRole("dialog", { name: "Find" })).toBeTruthy();
    expect(session.snapshot().clipboardOverlayVisible).toBe(false);
    expect(session.snapshot().clipboard).toBe(before.clipboard);
    act(() => {session.copySelection();}); const copiedForFindAll = session.snapshot().clipboard;

    await user.click(within(dialog).getByRole("button", { name: "Find All" }));
    expect(within(dialog).getByText("2 cell(s) found")).toBeTruthy();
    expect(session.snapshot().clipboardOverlayVisible).toBe(true);
    await user.click(within(dialog).getByText("Sheet1!A1"));
    await waitFor(() => {
      expect(session.snapshot().selection).toMatchObject({
        activeCell: { row: 0, col: 0 },
        ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      });
    });
    expect(session.snapshot().recentGoToTargets).toEqual([]);
    expect(session.snapshot().clipboardOverlayVisible).toBe(false);
    expect(session.snapshot().clipboard).toBe(copiedForFindAll);

    await user.clear(input);
    await user.type(input, "SUM");
    await user.click(within(dialog).getByRole("button", { name: "Find Next" }));

    await waitFor(() => {
      expect(session.snapshot().selection).toMatchObject({
        activeCell: { row: 1, col: 0 },
        ranges: [{ start: { row: 1, col: 0 }, end: { row: 1, col: 0 } }],
      });
    });
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
  });

  it("returns focus to the grid after closing Find", async () => {
    const {container} = mount();
    const grid = within(container).getByTestId("workbook-grid");

    const before = session.snapshot();
    fireEvent.keyDown(grid, { key: "f", ctrlKey: true });

    const dialog = within(document.body).getByRole("dialog", { name: "Find" });
    expect(within(dialog).getByLabelText("Find what")).toBe(document.activeElement);

    fireEvent.keyDown(document.activeElement!, { key: "Escape" });

    await waitFor(() => {
      expect(within(document.body).queryByRole("dialog", { name: "Find" })).toBeNull();
      expect(within(document.body).getByTestId("workbook-grid")).toBe(document.activeElement);
    });
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
  });

  it("opens compact Replace from the keyboard and replaces all matches with undo", async () => {
    const user = userEvent.setup();
    const {container} = mount();
    const grid = within(container).getByTestId("workbook-grid");

    await act(async () => {
      await setCellInput(0, 0, "old old");
      await setCellInput(0, 1, "old");
    });

    const before = session.snapshot();
    fireEvent.keyDown(grid, { key: "h", ctrlKey: true });

    const dialog = within(document.body).getByRole("dialog", { name: "Replace" });
    await user.type(within(dialog).getByLabelText("Find what"), "old");
    await user.type(within(dialog).getByLabelText("Replace with"), "new");
    await user.click(within(dialog).getByRole("button", { name: "Replace All" }));

    expect(await within(dialog).findByText("3 replacement(s) made")).toBeTruthy();
    await waitFor(() => {
      const state = session.snapshot();
      const cell = (row: number, col: number) => state.workbook.cell(state.activeSheetId, {row, col});
      expect(cell(0, 0)?.input).toBe("new new");
      expect(cell(0, 1)?.input).toBe("new");
    });

    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    await act(async () => {
      await session.undo();
    });

    await waitFor(() => {
      const state = session.snapshot();
      const cell = (row: number, col: number) => state.workbook.cell(state.activeSheetId, {row, col});
      expect(cell(0, 0)?.input).toBe("old old");
      expect(cell(0, 1)?.input).toBe("old");
    });
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  });

  it("replaces the highlighted Find match and advances to the next match", async () => {
    const user = userEvent.setup();
    const {container} = mount();
    const grid = within(container).getByTestId("workbook-grid");

    await act(async () => {
      await setCellInput(0, 0, "old");
      await setCellInput(0, 1, "old");
      setActiveCell({ row: 0, col: 0 });
    });

    const before = session.snapshot();
    fireEvent.keyDown(grid, { key: "f", ctrlKey: true });

    const dialog = within(document.body).getByRole("dialog", { name: "Find" });
    await user.type(within(dialog).getByLabelText("Find what"), "old");
    await user.click(within(dialog).getByRole("button", { name: "Find Next" }));

    await waitFor(() => {
      expect(session.snapshot().selection.activeCell).toEqual({ row: 0, col: 1 });
    });

    await user.click(within(dialog).getByRole("button", { name: "Replace" }));
    await user.type(within(dialog).getByLabelText("Replace with"), "new");
    let replaceButtons = within(dialog).getAllByRole("button", { name: "Replace" });
    await user.click(replaceButtons[replaceButtons.length - 1]!);

    await waitFor(() => {
      const state = session.snapshot();
      const cell = (row: number, col: number) => state.workbook.cell(state.activeSheetId, {row, col});
      expect(cell(0, 0)?.input).toBe("old");
      expect(cell(0, 1)?.input).toBe("new");
      expect(state.selection.activeCell).toEqual({ row: 0, col: 0 });
    });

    replaceButtons = within(dialog).getAllByRole("button", { name: "Replace" });
    await user.click(replaceButtons[replaceButtons.length - 1]!);

    await waitFor(() => {
      const state = session.snapshot();
      const cell = (row: number, col: number) => state.workbook.cell(state.activeSheetId, {row, col});
      expect(cell(0, 0)?.input).toBe("new");
      expect(cell(0, 1)?.input).toBe("new");
      expect(state.selection.activeCell).toEqual({ row: 0, col: 0 });
    });
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 2);
    await act(async () => {await session.undo(); await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  });

  it("keeps the modeless Find and Replace panel compact and matches settings label styling", async () => {
    const user = userEvent.setup();
    const {container} = mount();
    const grid = within(container).getByTestId("workbook-grid");

    const before = session.snapshot();
    fireEvent.keyDown(grid, { key: "f", ctrlKey: true });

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
    expect(session.snapshot().history).toEqual(before.history);
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  });

});

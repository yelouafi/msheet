// @vitest-environment jsdom
import {afterEach, beforeEach, describe, expect, it, vi} from "vitest";
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {createWorkbookSession, type WorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {MIN_ROW_HEIGHT} from "@msheet/core/spreadsheet-defaults";
import {mockGridLayout} from "./grid-canvas-dom-test-harness";
vi.mock("@msheet/workbook", () => {throw Error("Current selection tests must not load the legacy engine.");});
vi.mock("../../store/spreadsheet-store", () => {throw Error("Current selection tests must not load the legacy store.");});
describe("current workspace header resizing", () => {
  let session: WorkbookSession, controller: WorkbookInteractionController;
  const onError = vi.fn();
  beforeEach(() => {mockGridLayout(); session = createWorkbookSession({rows: 20, cols: 10}, onError); controller = new WorkbookInteractionController(session, onError);});
  afterEach(() => {cleanup(); controller.dispose(); session.dispose(); expect(onError).not.toHaveBeenCalled(); onError.mockClear(); vi.restoreAllMocks();});
  const mount = () => render(<WorkbookWorkspace session={session} controller={controller} onError={onError} viewport={{width: 1200, height: 800, scrollLeft: 0, scrollTop: 0}} />);
  const pointer = {pointerId: 1, pointerType: "mouse", isPrimary: true, button: 0, buttons: 1};
  for (const axis of ["column", "row"] as const) it(`resizes all selected ${axis === "column" ? "columns" : "rows"} when dragging a selected ${axis} handle`, async () => {
    const sheetId = session.snapshot().activeSheetId;
    session.select(sheetId, {activeCell: axis === "column" ? {row: 0, col: 1} : {row: 1, col: 0}, ranges: axis === "column" ? [
      {start: {row: 0, col: 1}, end: {row: 19, col: 1}},
      {start: {row: 0, col: 3}, end: {row: 19, col: 3}},
    ] : [{start: {row: 1, col: 0}, end: {row: 3, col: 9}}]});
    const {container} = mount(), grid = within(container).getByTestId("workbook-grid");
    const start = axis === "column" ? {clientX: 450, clientY: 12} : {clientX: 25, clientY: 120};
    const end = axis === "column" ? {clientX: 470, clientY: 12} : {clientX: 25, clientY: 138};
    fireEvent.pointerDown(grid, {...pointer, ...start});
    fireEvent.pointerMove(grid, {...pointer, ...end});
    expect(grid.style.cursor).toBe(axis === "column" ? "col-resize" : "row-resize");
    expect(session.snapshot().history.undoDepth).toBe(0);
    expect(within(container).getByTestId("workbook-resize-preview").style[axis === "column" ? "left" : "top"]).toBe(axis === "column" ? "470px" : "138px");
    await act(async () => {fireEvent.pointerUp(grid, {...pointer, ...end, buttons: 0});});
    const dimensions = () => session.snapshot().workbook.sheet(sheetId)[axis === "column" ? "columnWidths" : "rowHeights"];
    const expected = axis === "column" ? {1: 120, 3: 120} : {1: 42, 2: 42, 3: 42};
    expect(dimensions()).toEqual(expected);
    expect(session.snapshot().history.undoDepth).toBe(1);
    expect(within(container).queryByTestId("workbook-resize-preview")).toBeNull();
    await act(async () => {await session.undo();}); expect(dimensions()).toEqual({});
    await act(async () => {await session.redo();}); expect(dimensions()).toEqual(expected);
  });
  for (const axis of ["column", "row"] as const) it(`shows a ghost guide for ${axis} resize and commits once on mouseup`, async () => {
    const {container} = mount(), grid = within(container).getByTestId("workbook-grid");
    const start = axis === "column" ? {clientX: 150, clientY: 12} : {clientX: 25, clientY: 48};
    const end = axis === "column" ? {clientX: 190, clientY: 12} : {clientX: 25, clientY: 66};
    const dimensions = () => session.snapshot().workbook.sheet("sheet-1")[axis === "column" ? "columnWidths" : "rowHeights"];
    fireEvent.pointerDown(grid, {...pointer, ...start});
    fireEvent.pointerMove(grid, {...pointer, ...end});
    expect(grid.style.cursor).toBe(axis === "column" ? "col-resize" : "row-resize");
    expect(dimensions()[0]).toBeUndefined();
    expect(within(container).getByTestId("workbook-resize-preview").style[axis === "column" ? "left" : "top"]).toBe(axis === "column" ? "190px" : "66px");
    expect(within(container).getByTestId("workbook-resize-size").textContent).toBe(axis === "column" ? "140px" : "42px");
    await act(async () => {fireEvent.pointerUp(grid, {...pointer, ...end, buttons: 0});});
    // The pointer handler submits a scheduled command; React's act does not
    // guarantee that preparation has finished at its next task checkpoint.
    await waitFor(() => expect(dimensions()[0]).toBe(axis === "column" ? 140 : 42));
    expect(session.snapshot().history.undoDepth).toBe(1);
    expect(within(container).queryByTestId("workbook-resize-preview")).toBeNull();
    expect(within(container).queryByTestId("workbook-resize-size")).toBeNull();
  });
  it("clamps row resize drag to the minimum row height", async () => {
    const {container} = mount(), grid = within(container).getByTestId("workbook-grid");
    fireEvent.pointerDown(grid, {...pointer, clientX: 25, clientY: 48});
    fireEvent.pointerMove(grid, {...pointer, clientX: 25, clientY: -100});
    expect(within(container).getByTestId("workbook-resize-size").textContent).toBe(`${MIN_ROW_HEIGHT}px`);
    expect(within(container).getByTestId("workbook-resize-preview").style.top).toBe(`${24 + MIN_ROW_HEIGHT}px`);
    await act(async () => {fireEvent.pointerUp(grid, {...pointer, clientX: 25, clientY: -100, buttons: 0});});
    expect(session.snapshot().workbook.sheet("sheet-1").rowHeights[0]).toBe(MIN_ROW_HEIGHT);
  });
  it("clears both resize indicators on Escape, pointer cancellation and window blur without a write", () => {
    const {container} = mount(), grid = within(container).getByTestId("workbook-grid");
    for (const cancel of [() => fireEvent.keyDown(grid, {key: "Escape"}), () => fireEvent.pointerCancel(grid, pointer), () => fireEvent(window, new Event("blur"))]) {
      fireEvent.pointerDown(grid, {...pointer, clientX: 150, clientY: 12});
      fireEvent.pointerMove(grid, {...pointer, clientX: 190, clientY: 12});
      expect(within(container).getByTestId("workbook-resize-size").textContent).toBe("140px");
      cancel();
      expect(within(container).queryByTestId("workbook-resize-size")).toBeNull();
      expect(within(container).queryByTestId("workbook-resize-preview")).toBeNull();
      expect(session.snapshot().history.undoDepth).toBe(0);
    }
  });

  const fit = async (container: HTMLElement, x: number, y: number) => {
    const depth = session.snapshot().history.undoDepth;
    await act(async () => {fireEvent.doubleClick(within(container).getByTestId("workbook-grid"), {clientX: x, clientY: y});});
    await waitFor(() => expect(session.snapshot().history.undoDepth).toBe(depth + 1));
  };
  const write = (row: number, col: number, input: string) => session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row, col, input}]});
  const dimension = (axis: "row" | "column", index: number, size: number) => session.execute({kind: "sheet.setDimensions", sheetId: "sheet-1", axis, writes: [{index, size}]});
  it("double-click auto-fits a column to the natural content width", async () => {
    await write(0, 0, "A somewhat longer value"); await dimension("column", 0, 260);
    const {container} = mount(); await fit(container, 310, 12);
    expect(session.snapshot().workbook.sheet("sheet-1").columnWidths[0]).toBe(192);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.sheet("sheet-1").columnWidths[0]).toBe(260);
    await act(async () => {await session.redo();});
    expect(session.snapshot().workbook.sheet("sheet-1").columnWidths[0]).toBe(192);
  });
  it("double-click auto-fits a column narrower than the default width", async () => {
    await write(0, 0, "B"); const {container} = mount(); await fit(container, 150, 12);
    expect(session.snapshot().workbook.sheet("sheet-1").columnWidths[0]).toBe(30);
  });
  it("double-click auto-fits all selected columns", async () => {
    await write(0, 1, "ABCDEFGHIJKLM"); await write(0, 2, "ABCDEFGHIJKLMNOPQRST");
    await dimension("column", 1, 260); await dimension("column", 2, 260);
    session.select("sheet-1", {activeCell: {row: 0, col: 1}, ranges: [{start: {row: 0, col: 1}, end: {row: 19, col: 2}}]});
    const {container} = mount(); await fit(container, 410, 12);
    expect(session.snapshot().workbook.sheet("sheet-1").columnWidths).toMatchObject({1: 112, 2: 168});
  });
  it("double-click auto-fits a row to the natural content height", async () => {
    await write(0, 0, "Row content"); await dimension("row", 0, 60);
    const {container} = mount(); await fit(container, 25, 84);
    expect(session.snapshot().workbook.sheet("sheet-1").rowHeights[0]).toBe(24);
  });
  it("double-click auto-fits all selected rows", async () => {
    await write(1, 0, "Row content"); await write(2, 0, "line1\nline2");
    await dimension("row", 1, 60); await dimension("row", 2, 60);
    session.select("sheet-1", {activeCell: {row: 1, col: 0}, ranges: [{start: {row: 1, col: 0}, end: {row: 2, col: 9}}]});
    const {container} = mount(); await fit(container, 25, 108);
    expect(session.snapshot().workbook.sheet("sheet-1").rowHeights).toMatchObject({1: 24, 2: 44});
  });

});

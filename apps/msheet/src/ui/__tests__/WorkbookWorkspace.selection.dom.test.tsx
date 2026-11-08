// @vitest-environment jsdom
import {afterEach, beforeEach, describe, expect, it, vi} from "vitest";
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {createWorkbookSession, getWorkbookDataValidationReadModel, type WorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {mockGridLayout, getGridCanvas, getSelectionCanvasFillRects, ROW_HEADER_WIDTH, COL_HEADER_HEIGHT} from "./grid-canvas-dom-test-harness";
import {DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT} from "@msheet/core/spreadsheet-defaults";
vi.mock("../../store/spreadsheet-store", () => {throw Error("Current selection tests must not load the legacy store.");});
describe("current workspace pointer selection", () => {
  let session: WorkbookSession, controller: WorkbookInteractionController;
  const onError = vi.fn();
  beforeEach(() => {mockGridLayout(); session = createWorkbookSession({rows: 20, cols: 10}, onError); controller = new WorkbookInteractionController(session, onError);});
  afterEach(() => {cleanup(); controller.dispose(); session.dispose(); expect(onError).not.toHaveBeenCalled(); onError.mockClear(); vi.restoreAllMocks();});
  const mount = () => render(<WorkbookWorkspace session={session} controller={controller} onError={onError} viewport={{width: 1200, height: 800, scrollLeft: 0, scrollTop: 0}} />);
  const setSelection = (start: {row: number; col: number}, end: {row: number; col: number}) => session.select(session.snapshot().activeSheetId, {activeCell: start, ranges: [{start, end}]});
  const grid = (container: HTMLElement) => within(container).getByTestId("workbook-grid");
  const pointer = {pointerId: 1, pointerType: "mouse", isPrimary: true, button: 0, buttons: 1};
  const mouseDownColumnHeader = (container: HTMLElement, col: number, extra = {}) => fireEvent.pointerDown(grid(container), {...pointer, clientX: ROW_HEADER_WIDTH + col * DEFAULT_COL_WIDTH + 10, clientY: COL_HEADER_HEIGHT / 2, ...extra});
  const mouseDownRowHeader = (container: HTMLElement, row: number, extra = {}) => fireEvent.pointerDown(grid(container), {...pointer, clientX: ROW_HEADER_WIDTH / 2, clientY: COL_HEADER_HEIGHT + row * DEFAULT_ROW_HEIGHT + 6, ...extra});
  const clickCell = (container: HTMLElement, row: number, col: number) => {
    const event = {...pointer, clientX: ROW_HEADER_WIDTH + col * DEFAULT_COL_WIDTH + 10, clientY: COL_HEADER_HEIGHT + row * DEFAULT_ROW_HEIGHT + 6};
    fireEvent.pointerDown(grid(container), event); fireEvent.pointerUp(grid(container), {...event, buttons: 0});
  };
  it("keeps ordinary hyperlink clicks selectable and activates only on modifier-click", async () => {
    const sheetId = session.snapshot().activeSheetId;
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 2, input: "Docs"}]});
    await session.execute({kind: "cells.annotate", sheetId, writes: [{row: 2, col: 2,
      hyperlink: {kind: "external", target: "https://example.com/docs"}}]});
    const open = vi.spyOn(window, "open").mockReturnValue(null), before = session.snapshot(), {container} = mount();
    clickCell(container, 2, 2);
    await waitFor(() => expect(session.snapshot().selection.activeCell).toEqual({row: 2, col: 2}));
    expect(open).not.toHaveBeenCalled();
    const event = {...pointer, ctrlKey: true, clientX: ROW_HEADER_WIDTH + 2 * DEFAULT_COL_WIDTH + 10,
      clientY: COL_HEADER_HEIGHT + 2 * DEFAULT_ROW_HEIGHT + 6};
    fireEvent.pointerDown(grid(container), event); fireEvent.pointerUp(grid(container), {...event, buttons: 0});
    expect(open).toHaveBeenCalledWith("https://example.com/docs", "_blank", "noopener,noreferrer");
    expect(open).toHaveBeenCalledTimes(1);
    expect(controller.getState().cellSelectionPointerId).toBeNull();
    expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toEqual(before.history);
  });
  it("adds a disjoint range on ctrl-click and hides the fill handle", () => {
    const { container } = mount();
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

    expect(session.snapshot().selection).toEqual({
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

  it("selects an entire column from the header and shift-extends across columns", () => {
    const { container } = mount();

    mouseDownColumnHeader(container, 1);

    expect(session.snapshot().selection.activeCell).toEqual({ row: 0, col: 1 });
    expect(session.snapshot().selection.ranges[0]).toEqual({whole: "columns",
      start: { row: 0, col: 1 },
      end: { row: 19, col: 1 },
    });

    mouseDownColumnHeader(container, 3, {
      shiftKey: true,
    });

    expect(session.snapshot().selection.activeCell).toEqual({ row: 0, col: 1 });
    expect(session.snapshot().selection.ranges[0]).toEqual({whole: "columns",
      start: { row: 0, col: 1 },
      end: { row: 19, col: 3 },
    });
  });

  it("selects an entire row from the header and shift-extends across rows", () => {
    const { container } = mount();

    mouseDownRowHeader(container, 2);

    expect(session.snapshot().selection.activeCell).toEqual({ row: 2, col: 0 });
    expect(session.snapshot().selection.ranges[0]).toEqual({whole: "rows",
      start: { row: 2, col: 0 },
      end: { row: 2, col: 9 },
    });

    mouseDownRowHeader(container, 4, {
      shiftKey: true,
    });

    expect(session.snapshot().selection.activeCell).toEqual({ row: 2, col: 0 });
    expect(session.snapshot().selection.ranges[0]).toEqual({whole: "rows",
      start: { row: 2, col: 0 },
      end: { row: 4, col: 9 },
    });
  });

  it("drags across column headers to select multiple entire columns", () => {
    const { container } = mount();

    mouseDownColumnHeader(container, 1);
    fireEvent.pointerMove(grid(container), {...pointer,
      clientX: ROW_HEADER_WIDTH + (DEFAULT_COL_WIDTH * 3) + 10,
      clientY: COL_HEADER_HEIGHT / 2,
      buttons: 1,
    });
    fireEvent.pointerUp(grid(container), {...pointer, buttons: 0, clientX: ROW_HEADER_WIDTH + (DEFAULT_COL_WIDTH * 3) + 10, clientY: COL_HEADER_HEIGHT / 2});

    expect(session.snapshot().selection.activeCell).toEqual({ row: 0, col: 1 });
    expect(session.snapshot().selection.ranges[0]).toEqual({whole: "columns",
      start: { row: 0, col: 1 },
      end: { row: 19, col: 3 },
    });
  });

  it("drags across row headers to select multiple entire rows", () => {
    const { container } = mount();

    mouseDownRowHeader(container, 2);
    fireEvent.pointerMove(grid(container), {...pointer,
      clientX: ROW_HEADER_WIDTH / 2,
      clientY: COL_HEADER_HEIGHT + (DEFAULT_ROW_HEIGHT * 4) + 6,
      buttons: 1,
    });
    fireEvent.pointerUp(grid(container), {...pointer, buttons: 0, clientX: ROW_HEADER_WIDTH / 2, clientY: COL_HEADER_HEIGHT + (DEFAULT_ROW_HEIGHT * 4) + 6});

    expect(session.snapshot().selection.activeCell).toEqual({ row: 2, col: 0 });
    expect(session.snapshot().selection.ranges[0]).toEqual({whole: "rows",
      start: { row: 2, col: 0 },
      end: { row: 4, col: 9 },
    });
  });

  it("adds entire columns on ctrl-click from the header", () => {
    const { container } = mount();

    mouseDownColumnHeader(container, 1);
    mouseDownColumnHeader(container, 3, {
      ctrlKey: true,
    });

    expect(session.snapshot().selection).toEqual({
      activeCell: { row: 0, col: 3 },
      ranges: [
        {whole: "columns",
          start: { row: 0, col: 1 },
          end: { row: 19, col: 1 },
        },
        {whole: "columns",
          start: { row: 0, col: 3 },
          end: { row: 19, col: 3 },
        },
      ],
    });
  });

  it("adds entire row ranges on ctrl-drag from the header", () => {
    const { container } = mount();

    mouseDownRowHeader(container, 1);
    mouseDownRowHeader(container, 3, {
      ctrlKey: true,
    });
    fireEvent.pointerMove(grid(container), {...pointer,
      clientX: ROW_HEADER_WIDTH / 2,
      clientY: COL_HEADER_HEIGHT + (DEFAULT_ROW_HEIGHT * 4) + 6,
      buttons: 1,
    });
    fireEvent.pointerUp(grid(container), {...pointer, buttons: 0, clientX: ROW_HEADER_WIDTH / 2, clientY: COL_HEADER_HEIGHT + (DEFAULT_ROW_HEIGHT * 4) + 6});

    expect(session.snapshot().selection).toEqual({
      activeCell: { row: 3, col: 0 },
      ranges: [
        {whole: "rows",
          start: { row: 1, col: 0 },
          end: { row: 1, col: 9 },
        },
        {whole: "rows",
          start: { row: 3, col: 0 },
          end: { row: 4, col: 9 },
        },
      ],
    });
  });

  it("selects the full sheet from the corner header", () => {
    const { container } = mount();

    act(() => {
      setSelection({ row: 2, col: 2 }, { row: 4, col: 4 });
    });

    fireEvent.pointerDown(grid(container), {...pointer,
      clientX: ROW_HEADER_WIDTH / 2,
      clientY: COL_HEADER_HEIGHT / 2,
      button: 0,
    });

    expect(session.snapshot().selection).toEqual({
      activeCell: { row: 0, col: 0 },
      ranges: [
        {whole: "sheet",
          start: { row: 0, col: 0 },
          end: { row: 19, col: 9 },
        },
      ],
    });
  });

  it("uses Command-click for additive cell and header selection", () => {
    const {container} = mount();
    const event = {...pointer, metaKey: true, clientX: ROW_HEADER_WIDTH + 210, clientY: COL_HEADER_HEIGHT + 54};
    fireEvent.pointerDown(grid(container), event); fireEvent.pointerUp(grid(container), {...event, buttons: 0});
    expect(session.snapshot().selection.ranges).toEqual([
      {start: {row: 0, col: 0}, end: {row: 0, col: 0}}, {start: {row: 2, col: 2}, end: {row: 2, col: 2}}]);
    mouseDownColumnHeader(container, 4, {metaKey: true});
    expect(session.snapshot().selection.ranges).toHaveLength(3);
    expect(session.snapshot().selection.ranges[2]).toEqual({whole: "columns",start: {row: 0, col: 4}, end: {row: 19, col: 4}});
    mouseDownRowHeader(container, 6, {metaKey: true});
    expect(session.snapshot().selection.ranges).toHaveLength(4);
    expect(session.snapshot().selection.ranges[3]).toEqual({whole: "rows",start: {row: 6, col: 0}, end: {row: 6, col: 9}});
  });
  it("extends the selection when the drag leaves the grid", () => {
    const { container } = mount();
    vi.mocked(window.requestAnimationFrame).mockImplementation(() => 1);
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

    expect(session.snapshot().selection.activeCell).toEqual({ row: 0, col: 0 });
    expect(session.snapshot().selection.ranges[0].end).toEqual({ row: 19, col: 9 });
  });

  it("autofills from the fill handle without starting a neighboring selection", async () => {
    const { container } = mount();
    const startX = ROW_HEADER_WIDTH + DEFAULT_COL_WIDTH - 1;
    const startY = COL_HEADER_HEIGHT + DEFAULT_ROW_HEIGHT - 1;
    const targetX = startX;
    const targetY = COL_HEADER_HEIGHT + DEFAULT_ROW_HEIGHT + 6;

    await act(async () => {
      await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 1, input: "7"}, {row: 0, col: 0, input: "=B1"}]});
      await session.execute({kind: "dataValidation.create", sheetId: "sheet-1", definition: {
        ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], allowBlank: false, invalidBehavior: "reject",
        condition: {kind: "customFormula", formula: "=A1=B1", formulaAnchor: {row: 0, col: 0}},
      }});
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });
    const before = session.snapshot().workbook;
    expect(within(container).queryByTestId("fill-handle")).toBeNull();
    expect(getSelectionCanvasFillRects(container).some((operation) => operation.fillStyle === "#1a73e8")).toBe(true);

    fireEvent.pointerDown(grid(container), {
      ...pointer,
      clientX: startX,
      clientY: startY,
      pointerId: 2,
    });
    fireEvent.pointerMove(grid(container), {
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
    expect(session.snapshot().workbook).toBe(before);
    await act(async () => {fireEvent.pointerUp(grid(container), {
      clientX: targetX,
      clientY: targetY,
      button: 0,
      buttons: 0,
      isPrimary: true,
      pointerId: 2,
      pointerType: "mouse",
    });});

    await waitFor(() => expect(session.snapshot().workbook.cell("sheet-1", {row: 1, col: 0})?.input).toBe("=B2"));
    const state = session.snapshot(), after = state.workbook.document();
    expect(state.selection.activeCell).toEqual({ row: 0, col: 0 });
    expect(state.selection.ranges[0].end).toEqual({ row: 1, col: 0 });
    expect(state.workbook.cell(state.activeSheetId, {row: 1, col: 0})?.input).toBe("=B2");
    act(() => {session.selectCell("sheet-1", {row: 1, col: 0});});
    expect(getWorkbookDataValidationReadModel(session.snapshot()).activeRule?.condition).toEqual({
      kind: "customFormula", formula: "=A2=B2", formulaAnchor: {row: 1, col: 0},
    });
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.document());
    await act(async () => {await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(after);

  });


  it("retains off-grid movement while the starting edit is committing", async () => {
    const {container} = mount(), surface = grid(container);
    vi.mocked(window.requestAnimationFrame).mockImplementation(() => 1);
    act(() => {session.beginEdit("saved draft");});
    await act(async () => {
      fireEvent.pointerDown(surface, {...pointer, clientX: 160, clientY: 54});
      fireEvent.pointerMove(surface, {...pointer, clientX: 1400, clientY: 850});
      fireEvent.pointerUp(surface, {...pointer, buttons: 0, clientX: 1400, clientY: 850});
    });
    await waitFor(() => expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("saved draft"));
    expect(session.snapshot().selection).toEqual({activeCell: {row: 1, col: 1}, ranges: [{start: {row: 1, col: 1}, end: {row: 19, col: 9}}]});
    expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("saved draft");
    expect(session.snapshot().history.undoDepth).toBe(1);
  });

});

// @vitest-environment jsdom
import {toolbarTools} from "./workbook-toolbar-test-helpers";
import {afterEach, beforeEach, describe, expect, it, vi} from "vitest";
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import {createWorkbookSession, type WorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import type {CellCoord} from "@msheet/core";
import {getCellBorderStyle, type BorderPreset} from "@msheet/core/borders";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {mockGridLayout, getBorderCanvasFillRects, findBorderCanvasFillRect} from "./grid-canvas-dom-test-harness";
vi.mock("@msheet/workbook", () => {throw Error("Current border tests must not load the legacy engine.");});
vi.mock("../../store/spreadsheet-store", () => {throw Error("Current border tests must not load the legacy store.");});
describe("current workspace borders", () => {
  let session: WorkbookSession, controller: WorkbookInteractionController;
  const onError = vi.fn();
  beforeEach(() => {mockGridLayout(); session = createWorkbookSession({rows: 20, cols: 10}, onError); controller = new WorkbookInteractionController(session, onError);});
  afterEach(() => {cleanup(); controller.dispose(); session.dispose(); expect(onError).not.toHaveBeenCalled(); onError.mockClear(); vi.restoreAllMocks();});
  const mount = () => render(<WorkbookWorkspace session={session} controller={controller} onError={onError} viewport={{width: 1200, height: 800, scrollLeft: 0, scrollTop: 0}} />);
  const getActiveSheet = () => session.snapshot().workbook.sheet("sheet-1");
  const setSelection = (start: CellCoord, end: CellCoord) => session.select("sheet-1", {activeCell: start, ranges: [{start, end}]});
  const setActiveCell = (cell: CellCoord) => setSelection(cell, cell);
  const applyBorderPreset = (preset: BorderPreset) => session.applyBorderPreset(preset);
  const hideColumns = () => session.execute({kind: "session.setSelectedAxisVisibility", axis: "column", operation: "hide"});
  const hideRows = () => session.execute({kind: "session.setSelectedAxisVisibility", axis: "row", operation: "hide"});
  const merge = () => session.execute({kind: "cells.merge", sheetId: "sheet-1", range: session.snapshot().selection.ranges[0], mode: "all", coveredContent: "discard"});
  const clickCell = (container: HTMLElement, row: number, col: number) => {
    const grid = within(container).getByTestId("workbook-grid"), event = {pointerId: 1, pointerType: "mouse", isPrimary: true, button: 0, clientX: 60 + col * 100, clientY: 30 + row * 24};
    fireEvent.pointerDown(grid, {...event, buttons: 1}); fireEvent.pointerUp(grid, {...event, buttons: 0});
  };
  const chooseBorderStroke = async (container: HTMLElement, user: ReturnType<typeof userEvent.setup>, label: string) => {
    const root = within(container).getByTestId("workbook-border-style-controls");
    fireEvent.submit(within(root).getByLabelText("Border Color").closest("form")!);
    await user.selectOptions(within(root).getByLabelText("Border Thickness"), label);
  };
  it("applies border presets from the toolbar", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    clickCell(container, 0, 0);

    await user.click(toolbarTools(container).getByText("Border options"));
    await user.click(within(container).getByRole("button", {name: "Borders"}));
    await user.click(within(container).getByRole("menuitem", {name: "All Borders"}));

    const sheet = getActiveSheet();
    expect(getCellBorderStyle(sheet.borderEdges, 0, 0, "top")).toMatchObject({ color: "#111827", width: 1 });
    expect(getCellBorderStyle(sheet.borderEdges, 0, 0, "right")).toMatchObject({ color: "#111827", width: 1 });
    expect(getCellBorderStyle(sheet.borderEdges, 0, 0, "bottom")).toMatchObject({ color: "#111827", width: 1 });
    expect(getCellBorderStyle(sheet.borderEdges, 0, 0, "left")).toMatchObject({ color: "#111827", width: 1 });
    expect(session.snapshot().history.undoDepth).toBe(1);
    await act(async () => {await session.undo();});
    expect(getActiveSheet().borderEdges).toEqual({});
    await act(async () => {await session.redo();});
    expect(getActiveSheet().borderEdges).toEqual(sheet.borderEdges);
  });

  it("applies inner horizontal borders from the toolbar", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
    });

    await user.click(toolbarTools(container).getByText("Border options"));
    await user.click(within(container).getByRole("button", {name: "Borders"}));
    await user.click(within(container).getByRole("menuitem", {name: "Inner Horizontal Borders"}));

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
    const { container } = mount();

    clickCell(container, 0, 0);

    await user.click(toolbarTools(container).getByText("Border options"));
    fireEvent.change(within(container).getByLabelText("Border Color"), {
      target: { value: "#ff0000" },
    });
    await chooseBorderStroke(container, user, "Thick");
    await user.click(within(container).getByRole("button", {name: "Borders"}));
    await user.click(within(container).getByRole("menuitem", {name: "All Borders"}));

    const sheet = getActiveSheet();
    expect(getCellBorderStyle(sheet.borderEdges, 0, 0, "top")).toMatchObject({ color: "#ff0000", width: 3, lineStyle: "solid" });
    expect(getCellBorderStyle(sheet.borderEdges, 0, 0, "right")).toMatchObject({ color: "#ff0000", width: 3, lineStyle: "solid" });
    expect(getCellBorderStyle(sheet.borderEdges, 0, 0, "bottom")).toMatchObject({ color: "#ff0000", width: 3, lineStyle: "solid" });
    expect(getCellBorderStyle(sheet.borderEdges, 0, 0, "left")).toMatchObject({ color: "#ff0000", width: 3, lineStyle: "solid" });
  });

  it("uses dashed border strokes from the toolbar menu", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    clickCell(container, 1, 1);

    await user.click(toolbarTools(container).getByText("Border options"));
    fireEvent.change(within(container).getByLabelText("Border Color"), {
      target: { value: "#ff0000" },
    });
    await chooseBorderStroke(container, user, "Dashed");
    await user.click(within(container).getByRole("button", {name: "Borders"}));
    await user.click(within(container).getByRole("menuitem", {name: "All Borders"}));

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
    const { container } = mount();

    await act(async () => {
      setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
      await applyBorderPreset("all");
    });

    await user.click(toolbarTools(container).getByText("Border options"));
    fireEvent.change(within(container).getByLabelText("Border Color"), {
      target: { value: "#ff0000" },
    });
    await chooseBorderStroke(container, user, "Thick");
    await user.click(within(container).getByRole("button", {name: "Borders"}));
    await user.click(within(container).getByRole("menuitem", {name: "Outside Borders"}));

    const sheet = getActiveSheet();
    expect(getCellBorderStyle(sheet.borderEdges, 0, 0, "top")).toMatchObject({ color: "#ff0000", width: 3, lineStyle: "solid" });
    expect(getCellBorderStyle(sheet.borderEdges, 0, 0, "left")).toMatchObject({ color: "#ff0000", width: 3, lineStyle: "solid" });
    expect(getCellBorderStyle(sheet.borderEdges, 0, 0, "right")).toMatchObject({ color: "#111827", width: 1, lineStyle: "solid" });
    expect(getCellBorderStyle(sheet.borderEdges, 0, 0, "bottom")).toMatchObject({ color: "#111827", width: 1, lineStyle: "solid" });
  });

  it("joins thick border corners into a clean centered overlay frame", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    clickCell(container, 1, 1);

    await user.click(toolbarTools(container).getByText("Border options"));
    fireEvent.change(within(container).getByLabelText("Border Color"), {
      target: { value: "#ff0000" },
    });
    await chooseBorderStroke(container, user, "Thick");
    await user.click(within(container).getByRole("button", {name: "Borders"}));
    await user.click(within(container).getByRole("menuitem", {name: "All Borders"}));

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

  it("hides internal border overlay seams inside merged cells", async () => {
    const { container } = mount();

    await act(async () => {
      setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
      await applyBorderPreset("all");
      await merge();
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
    // Canvas operations use absolute grid coordinates; neither internal edge may paint.
    expect(blackRects.filter(rect => rect.width > rect.height && rect.y >= 47 && rect.y <= 49)).toEqual([]);
    expect(blackRects.filter(rect => rect.height > rect.width && rect.x >= 149 && rect.x <= 151)).toEqual([]);
  });

  it("drops a collapsed column seam when the hidden column owns the border", async () => {
    const { container } = mount();

    await act(async () => {
      setActiveCell({ row: 1, col: 2 });
      await applyBorderPreset("right");
    });

    expect(findBorderCanvasFillRect(container, {
      fillStyle: "#111827",
      height: 25,
      width: 1,
      x: 350,
      y: 48,
    })).toBeTruthy();

    await act(async () => {
      setSelection({ row: 0, col: 2 }, { row: 19, col: 2 });
      await hideColumns();
    });

    await waitFor(() => {
      expect(getBorderCanvasFillRects(container).filter((operation) =>
        operation.fillStyle === "#111827"
      )).toHaveLength(0);
    });
  });

  it("keeps a collapsed column seam when the visible column owns the border", async () => {
    const { container } = mount();

    await act(async () => {
      setActiveCell({ row: 1, col: 3 });
      await applyBorderPreset("left");
      setSelection({ row: 0, col: 2 }, { row: 19, col: 2 });
      await hideColumns();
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
    const { container } = mount();

    await act(async () => {
      setActiveCell({ row: 2, col: 1 });
      await applyBorderPreset("bottom");
    });

    expect(findBorderCanvasFillRect(container, {
      fillStyle: "#111827",
      height: 1,
      width: 101,
      x: 150,
      y: 96,
    })).toBeTruthy();

    await act(async () => {
      setSelection({ row: 2, col: 0 }, { row: 2, col: 9 });
      await hideRows();
    });

    await waitFor(() => {
      expect(getBorderCanvasFillRects(container).filter((operation) =>
        operation.fillStyle === "#111827"
      )).toHaveLength(0);
    });
  });

  it("keeps a collapsed row seam when the visible row owns the border", async () => {
    const { container } = mount();

    await act(async () => {
      setActiveCell({ row: 3, col: 1 });
      await applyBorderPreset("top");
      setSelection({ row: 2, col: 0 }, { row: 2, col: 9 });
      await hideRows();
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

});

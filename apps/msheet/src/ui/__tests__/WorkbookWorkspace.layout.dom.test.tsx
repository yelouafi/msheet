// @vitest-environment jsdom
import {toolbarTools} from "./workbook-toolbar-test-helpers";
import {afterEach, beforeEach, describe, expect, it, vi} from "vitest";
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import {createWorkbookSession, type WorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import type {WorkbookCommand} from "@msheet/workbook-runtime";
import type {CellFormat, CellCoord} from "@msheet/core";
import {DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT} from "@msheet/core/spreadsheet-defaults";
import {getCellBorderStyle} from "@msheet/core/borders";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {CELL_FONT_FAMILY, CELL_EDITOR_BORDER_WIDTH, CELL_PADDING_X, CELL_PADDING_Y, getCellLineHeightForSize} from "../cell-text-layout";
import {getOverlayCanvasFillRects, canvasOperations, createMockFontFaceSetController, getCanvasDecorationOperations, mockGridLayout, getGridCanvas, findCanvasFillRect, findLastCanvasFillRectIndex, findLastCanvasTextOperation,
  getCurrentCanvasTextOperations, getSelectionCanvasFillRects, getColumnHeaderCanvas, getRowHeaderCanvas, getCornerHeaderCanvas, getCurrentCanvasFillRectOperations} from "./grid-canvas-dom-test-harness";
vi.mock("@msheet/workbook", () => {throw Error("Current layout tests must not load the legacy engine.");});
vi.mock("../../store/spreadsheet-store", () => {throw Error("Current layout tests must not load the legacy store.");});
describe("current workspace layout and text rendering", () => {
  let session: WorkbookSession, controller: WorkbookInteractionController;
  const onError = vi.fn();
  beforeEach(() => {
    mockGridLayout();
    session = createWorkbookSession({rows: 50, cols: 20}, onError);
    controller = new WorkbookInteractionController(session, onError);
  });
  afterEach(() => {cleanup(); controller.dispose(); session.dispose(); expect(onError).not.toHaveBeenCalled();
    vi.restoreAllMocks(); onError.mockClear(); localStorage.clear();});
  const mount = () => render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" onError={onError}
    viewport={{width: 1200, height: 800, scrollLeft: 0, scrollTop: 0}} />);
  const getGrid = (container: HTMLElement) => within(container).getByTestId("workbook-grid");
  const getActiveSheet = () => session.snapshot().workbook.sheet("sheet-1");
  const cell = (row: number, col: number) => session.snapshot().workbook.cell("sheet-1", {row, col});
  const execute = async (command: WorkbookCommand) => expect((await session.execute(command)).status).toBe("committed");
  const setCellInput = (row: number, col: number, input: string) => execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row, col, input}]});
  const setSelection = (start: CellCoord, end: CellCoord) => session.select("sheet-1", {activeCell: start, ranges: [{start, end}]});
  const formatSelectedCells = (format: Partial<CellFormat>) => session.formatSelection(format);
  const setColumnWidth = (index: number, size: number) => execute({kind: "sheet.setDimensions", sheetId: "sheet-1", axis: "column", writes: [{index, size}]});
  const setRowHeight = (index: number, size: number) => execute({kind: "sheet.setDimensions", sheetId: "sheet-1", axis: "row", writes: [{index, size}]});
  const doubleClickCell = (position: CellCoord) => {setSelection(position, position); session.beginEdit();};
  const commitEdit = () => session.commitEdit();
  const applyBorderPreset = (preset: "all") => execute({kind: "cells.borderPreset", sheetId: "sheet-1", ranges: session.snapshot().selection.ranges, preset, style: {color: "#000000"}});
  const addGreaterThanConditionalFormatRule = (value: number, format: Partial<CellFormat>) => execute({kind: "conditionalFormat.create", sheetId: "sheet-1",
    definition: {ranges: session.snapshot().selection.ranges, condition: {type: "cellValue", operator: "greaterThan", value}, format}});
  const clickCell = (container: HTMLElement, row: number, col: number) => {
    const grid = getGrid(container);
    fireEvent.pointerDown(grid, {pointerId: 1, pointerType: "mouse", isPrimary: true, button: 0, clientX: 50 + col * DEFAULT_COL_WIDTH + 10, clientY: 24 + row * DEFAULT_ROW_HEIGHT + 10});
    fireEvent.pointerUp(grid, {pointerId: 1, pointerType: "mouse", button: 0});
  };
  const openAppSubmenu = (container: HTMLElement, menu: string, submenu: string) => {
    fireEvent.click(within(container).getByRole("menuitem", {name: menu}));
    fireEvent.click(within(container).getByRole("menuitem", {name: submenu}), {detail: 1});
    return within(document.body).getByRole("menu", {name: submenu});
  };
  it("uses virtual scroll state for pointer hit testing after wheel scrolling", async () => {
    const {container} = mount(), grid = getGrid(container), before = session.snapshot();
    await act(async () => {fireEvent.wheel(grid, {deltaMode: 0, deltaX: DEFAULT_COL_WIDTH * 2, deltaY: DEFAULT_ROW_HEIGHT * 3});});
    clickCell(container, 0, 0);
    await waitFor(() => expect(session.snapshot().selection.activeCell).toEqual({row: 3, col: 2}));
    expect((within(container).getByTestId("active-cell-label") as HTMLInputElement).value).toBe("C4");
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
  });

  it("moves a renderer-positioned split bar without changing the selection", async () => {
    const user = userEvent.setup(), {container} = mount();
    act(() => {setSelection({row: 4, col: 1}, {row: 4, col: 1});});
    const before = session.snapshot();
    const menu = openAppSubmenu(container, "View", "Split");
    await user.click(within(menu).getByRole("menuitemcheckbox", {name: "Split vertically"}));
    const bar = within(container).getByTestId("grid-vertical-split-bar"), grid = getGrid(container);
    const originalLeft = bar.style.left;
    fireEvent.pointerDown(bar, {button: 0, clientX: parseFloat(originalLeft) + 3, clientY: 100, isPrimary: true, pointerId: 19});
    fireEvent.pointerMove(grid, {clientX: 360, clientY: 100, isPrimary: true, pointerId: 19});
    fireEvent.pointerUp(grid, {clientX: 360, clientY: 100, isPrimary: true, pointerId: 19});
    await waitFor(() => expect(bar.style.left).not.toBe(originalLeft));
    expect((within(container).getByTestId("active-cell-label") as HTMLInputElement).value).toBe("B5");
    expect(session.snapshot().selection).toEqual(before.selection);
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
    const ratio = JSON.parse(localStorage.getItem("msheet-split-pane-preferences")!)[before.activeSheetId].verticalRatio;
    expect(ratio).toBeGreaterThan(0); expect(ratio).toBeLessThan(0.5);
    expect(Number(bar.getAttribute("aria-valuenow"))).toBe(Math.round(ratio * 100));
  });

  it("freezes and unfreezes panes from the toolbar", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const before = session.snapshot();

    act(() => {
      setSelection({row: 2, col: 1}, {row: 2, col: 1});
    });

    await user.selectOptions(toolbarTools(container).getByRole("combobox", {name: "Freeze panes"}), "freeze-panes");

    expect(getActiveSheet()).toMatchObject({
      frozenRows: 2,
      frozenColumns: 1,
    });
    expect(getOverlayCanvasFillRects(container, "freeze-pane-divider-canvas")).toHaveLength(2);

    await user.selectOptions(toolbarTools(container).getByRole("combobox", {name: "Freeze panes"}), "unfreeze");

    expect(getActiveSheet()).toMatchObject({
      frozenRows: 0,
      frozenColumns: 0,
    });
    expect(getOverlayCanvasFillRects(container, "freeze-pane-divider-canvas")).toHaveLength(0);
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 2);
    await act(async () => {await session.undo(); await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  });

  it("creates horizontal, vertical, and combined split panes from the View menu", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const before = session.snapshot();
    act(() => setSelection({row: 3, col: 2}, {row: 3, col: 2}));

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
    expect((within(container).getByTestId("active-cell-label") as HTMLInputElement).value)
      .toBe("C4");
    expect(within(container).getByTestId("grid-page-view").getAttribute("data-split-pane-count")).toBe("4");
    const snapshot = session.snapshot();
    const persistedSplits = JSON.parse(
      localStorage.getItem("msheet-split-pane-preferences") ?? "{}",
    );
    expect(persistedSplits[snapshot.activeSheetId]).toEqual({
      horizontalRatio: 0.5,
      verticalRatio: 0.5,
    });
    expect(snapshot.history).toEqual(before.history);
    expect(snapshot.workbook.document()).toEqual(before.workbook.document());
    expect("splitPane" in snapshot.workbook.sheet(snapshot.activeSheetId)).toBe(false);

    splitMenu = openAppSubmenu(container, "View", "Split");
    await user.click(within(splitMenu).getByRole("menuitem", { name: "Remove split" }));
    expect(within(container).queryByTestId("grid-horizontal-split-bar")).toBeNull();
      expect(within(container).queryByTestId("grid-vertical-split-bar")).toBeNull();
  });

  it("keeps split panes and frozen panes mutually exclusive", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const before = session.snapshot();

    const splitMenu = openAppSubmenu(container, "View", "Split");
    await user.click(within(splitMenu).getByRole("menuitemcheckbox", {
      name: "Split vertically",
    }));
    expect(within(container).getByTestId("grid-vertical-split-bar")).toBeTruthy();

    await user.selectOptions(toolbarTools(container).getByRole("combobox", {name: "Freeze panes"}), "freeze-top-row");

    await waitFor(() => {
      expect(within(container).queryByTestId("grid-horizontal-split-bar")).toBeNull();
      expect(within(container).queryByTestId("grid-vertical-split-bar")).toBeNull();
    });
    expect(getActiveSheet()).toMatchObject({
      frozenRows: 1,
      frozenColumns: 0,
    });
    expect(session.snapshot().selection).toEqual(before.selection);
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
  });

  it("restores cell-editor focus after enabling a split", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const before = session.snapshot();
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
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
    expect(session.snapshot().selection).toEqual(before.selection);
    expect(within(container).getByTestId("grid-horizontal-split-bar")).toBeTruthy();
  });

it("clears selected formatting from the toolbar", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const canvas = getGridCanvas(container);

    await act(async () => {
      await setCellInput(0, 0, "1000.12");
      await formatSelectedCells({
        bold: true,
        bgColor: "#ff00ff",
        displayFormat: "0.00E+00",
      });
      await applyBorderPreset("all");
      await addGreaterThanConditionalFormatRule(500, { textColor: "#0b8043" });
    });

    clickCell(container, 0, 0);
    const clearOptions = toolbarTools(container).getByRole("combobox", {name: "Clear options"});
    expect(within(clearOptions).getByRole("option", {name: "Clear content"})).toBeTruthy();
    expect(within(clearOptions).getByRole("option", {name: "Clear formatting"})).toBeTruthy();
    expect(within(clearOptions).getByRole("option", {name: "Clear all"})).toBeTruthy();
    await user.selectOptions(clearOptions, "formatting");

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(cell(0, 0)?.input).toBe("1000.12");
      expect(cell(0, 0)?.format).toBeUndefined();
      expect(sheet.conditionalFormats ?? []).toEqual([]);
      expect(session.snapshot().workbook.format("sheet-1", {row: 0, col: 0}).format?.textColor)
        .toBeUndefined();
      expect(getCellBorderStyle(sheet.borderEdges, 0, 0, "top")).toBeUndefined();
      expect(findLastCanvasTextOperation(canvas, "1000.12")).toBeDefined();
    });
  });

  it("clears selected content and formatting from the toolbar menu", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "1000.12");
      await formatSelectedCells({
        bold: true,
        bgColor: "#ff00ff",
      });
      await applyBorderPreset("all");
      await addGreaterThanConditionalFormatRule(500, { textColor: "#0b8043" });
    });

    clickCell(container, 0, 0);
    await user.selectOptions(toolbarTools(container).getByRole("combobox", {name: "Clear options"}), "all");

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(cell(0, 0)).toBeUndefined();
      expect(cell(0, 0)?.format).toBeUndefined();
      expect(sheet.conditionalFormats ?? []).toEqual([]);
      expect(getCellBorderStyle(sheet.borderEdges, 0, 0, "top")).toBeUndefined();
    });
  });

  it("renders selection shading separately from baseline grid strokes", async () => {
    const { container } = mount();
    const canvas = getGridCanvas(container);

    await act(async () => {
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
    });

    await waitFor(() => {
      const gridStrokeIndex = findLastCanvasFillRectIndex(canvas, "#e5e7eb");

      expect(getSelectionCanvasFillRects(container).some((operation) =>
        operation.fillStyle === "#e8f0fe"
      )).toBe(true);
      expect(gridStrokeIndex).toBeGreaterThanOrEqual(0);
    });
  });

  it("renders formatted cell fills above baseline grid strokes", async () => {
    const { container } = mount();
    const canvas = getGridCanvas(container);

    await act(async () => {
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
      await formatSelectedCells({ bgColor: "#ff00ff" });
      setSelection({ row: 0, col: 1 }, { row: 0, col: 1 });
    });

    await waitFor(() => {
      const formattedFillIndex = findLastCanvasFillRectIndex(canvas, "#ff00ff");
      const gridStrokeIndex = findLastCanvasFillRectIndex(canvas, "#e5e7eb");

      expect(formattedFillIndex).toBeGreaterThan(gridStrokeIndex);
    });
  });

  it("keeps the active formatted cell background instead of forcing white", async () => {
    const { container } = mount();
    const canvas = getGridCanvas(container);

    await act(async () => {
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
      await formatSelectedCells({ bgColor: "#ff00ff" });
    });

    await waitFor(() => {
      expect(findCanvasFillRect(canvas, {
        x: 0,
        y: 0,
        width: DEFAULT_COL_WIDTH,
        height: DEFAULT_ROW_HEIGHT,
        fillStyle: "#ff00ff",
      })).toBeDefined();
    });
  });

  it("defaults text wrapping to overflow and lets the toolbar switch wrap styles", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const canvas = getGridCanvas(container);

    await act(async () => {
      await setCellInput(0, 0, "hello world");
      await setColumnWidth(0, 72);
    });

    clickCell(container, 0, 0);
    await waitFor(() => {
      expect(findLastCanvasTextOperation(canvas, "hello world")).toBeTruthy();
    });

    const wrapButton = within(container).getByRole("button", {name: "Text wrapping"});
    await user.click(wrapButton);
    expect(within(container).getByRole("menuitemradio", {name: "Overflow"}).getAttribute("aria-checked")).toBe("true");
    await user.click(within(container).getByRole("menuitemradio", {name: "Wrap"}));
    await waitFor(() => {
      const wrappedOps = getCurrentCanvasTextOperations(canvas)
        .filter((operation) => operation.text === "hello " || operation.text === "world");
      expect(wrappedOps).toHaveLength(2);
      expect(findLastCanvasTextOperation(canvas, "hello world")).toBeUndefined();
      expect(cell(0, 0)?.format?.wrapStyle).toBe("wrap");
    });

    await user.click(wrapButton);
    await user.click(within(container).getByRole("menuitemradio", {name: "Clip"}));
    expect(cell(0, 0)?.format?.wrapStyle).toBe("clip");
  });

  it("matches in-cell editor text metrics to the rendered cell text", async () => {
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Hello");
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
      await formatSelectedCells({
        align: "right",
        bold: true,
        italic: true,
        underline: true,
        strikethrough: true,
        fontFamily: "Georgia, serif",
        fontSize: 18,
        textColor: "#123456",
      });
      doubleClickCell({ row: 0, col: 0 });
    });

    const editor = within(getGrid(container)).getByLabelText("Cell editor") as HTMLTextAreaElement;
    expect(editor.style.textAlign).toBe("right");
    expect(editor.style.fontFamily).toBe("Georgia, serif");
    expect(editor.style.fontSize).toBe("18px");
    expect(editor.style.lineHeight).toBe(`${getCellLineHeightForSize(18)}px`);
    expect(editor.style.fontWeight).toBe("700");
    expect(editor.style.fontStyle).toBe("italic");
    expect(editor.style.textDecorationLine).toBe("underline line-through");
    const visibleText = editor.style.color === "transparent"
      ? editor.parentElement!.querySelector<HTMLElement>('[aria-hidden="true"]')! : editor;
    expect(visibleText.textContent || editor.value).toBe("Hello");
    expect(visibleText.style.color).toBe("rgb(18, 52, 86)");
    expect(Number.parseInt(editor.style.paddingLeft, 10) + CELL_EDITOR_BORDER_WIDTH).toBe(CELL_PADDING_X);
    expect(Number.parseInt(editor.style.paddingTop, 10) + CELL_EDITOR_BORDER_WIDTH).toBe(CELL_PADDING_Y);
  });

  it("keeps the in-cell editor unwrapped and expands it horizontally while editing", async () => {
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "hello world again");
      doubleClickCell({ row: 0, col: 0 });
    });

    const editor = within(getGrid(container)).getByLabelText("Cell editor") as HTMLTextAreaElement;
    await waitFor(() => {
      expect(editor.getAttribute("wrap")).toBe("off");
      expect(editor.style.whiteSpace).toBe("pre");
      expect(editor.style.height).toBe(`${DEFAULT_ROW_HEIGHT}px`);
      expect(Number.parseInt(editor.style.width, 10)).toBeGreaterThan(DEFAULT_COL_WIDTH);
    });
  });

  it("positions editor text at the top or bottom of taller rows", async () => {
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "salut");
      await setRowHeight(0, 60);
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
      await formatSelectedCells({ verticalAlign: "top" });
      doubleClickCell({ row: 0, col: 0 });
    });

    let editor = within(getGrid(container)).getByLabelText("Cell editor") as HTMLTextAreaElement;
    await waitFor(() => {
      expect(editor.style.paddingTop).toBe("0px");
      expect(editor.style.paddingBottom).toBe("36px");
    });

    await act(async () => {
      await commitEdit();
      await formatSelectedCells({ verticalAlign: "bottom" });
      doubleClickCell({ row: 0, col: 0 });
    });

    editor = within(getGrid(container)).getByLabelText("Cell editor") as HTMLTextAreaElement;
    await waitFor(() => {
      expect(editor.style.paddingTop).toBe("36px");
      expect(editor.style.paddingBottom).toBe("0px");
    });
  });

  it("vertically centers single-line editor text in taller rows", async () => {
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "salut");
      await setRowHeight(0, 60);
      doubleClickCell({ row: 0, col: 0 });
    });

    const editor = within(getGrid(container)).getByLabelText("Cell editor") as HTMLTextAreaElement;
    await waitFor(() => {
      expect(editor.style.height).toBe("60px");
      expect(editor.style.paddingTop).toBe("18px");
      expect(editor.style.paddingBottom).toBe("18px");
    });
  });

  it("centers single-line canvas text vertically within the cell line box", async () => {
    const { container } = mount();
    const canvas = getGridCanvas(container);

    await act(async () => {
      await setCellInput(0, 0, "Hello");
    });

    await waitFor(() => {
      const op = findLastCanvasTextOperation(canvas, "Hello");
      expect(op).toBeDefined();
      expect(op?.y).toBe(15);
    });
  });

  it("uses a consistent canvas baseline across glyph shapes", async () => {
    const { container } = mount();
    const canvas = getGridCanvas(container);

    await act(async () => {
      await setCellInput(0, 0, "Hello");
      await setCellInput(0, 1, "yyy");
    });

    await waitFor(() => {
      const hello = findLastCanvasTextOperation(canvas, "Hello");
      const yyy = findLastCanvasTextOperation(canvas, "yyy");
      expect(hello).toBeDefined();
      expect(yyy).toBeDefined();
      expect(hello?.y).toBe(yyy?.y);
    });
  });

  it("auto-expands the row immediately when switching a long cell to wrap", async () => {
    mount();

    await act(async () => {
      await setCellInput(0, 0, "hello world");
      await setColumnWidth(0, 72);
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });

    expect(getActiveSheet().rowHeights[0]).toBeUndefined();

    await act(async () => {
      await formatSelectedCells({ wrapStyle: "wrap" });
    });

    await waitFor(() => {
      expect(getActiveSheet().rowHeights[0]).toBe(44);
    });
  });

  it("recomputes wrapped row height when the column width changes", async () => {
    mount();

    await act(async () => {
      await setCellInput(0, 0, "hello world");
      await setColumnWidth(0, 48);
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
      await formatSelectedCells({ wrapStyle: "wrap" });
    });

    await waitFor(() => {
      expect(getActiveSheet().rowHeights[0]).toBe(64);
    });

    await act(async () => {
      await setColumnWidth(0, 72);
    });

    await waitFor(() => {
      expect(getActiveSheet().rowHeights[0]).toBe(44);
    });
  });

  it("recomputes wrapped row height when the font size changes", async () => {
    mount();

    await act(async () => {
      await setCellInput(0, 0, "hello world");
      await setColumnWidth(0, 72);
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
      await formatSelectedCells({ wrapStyle: "wrap" });
    });

    await waitFor(() => {
      expect(getActiveSheet().rowHeights[0]).toBe(44);
    });

    await act(async () => {
      await formatSelectedCells({ fontSize: 18 });
    });

    await waitFor(() => {
      expect(getActiveSheet().rowHeights[0]).toBe(60);
    });
  });

  it("recomputes row height for larger single-line font sizes", async () => {
    mount();

    await act(async () => {
      await setCellInput(0, 0, "Hello");
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });

    expect(getActiveSheet().rowHeights[0]).toBeUndefined();

    await act(async () => {
      await formatSelectedCells({ fontSize: 24 });
    });

    await waitFor(() => {
      expect(getActiveSheet().rowHeights[0]).toBe(41);
    });
  });

  it("expands the row after committing a wrapped long edit", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const grid = getGrid(container);

    await act(async () => {
      await setColumnWidth(0, 72);
      await formatSelectedCells({ wrapStyle: "wrap" });
    });

    (grid as HTMLDivElement).focus();
    await user.keyboard("hello world");
    await user.keyboard("{Enter}");

    await waitFor(() => {
      expect(getActiveSheet().rowHeights[0]).toBe(44);
    });
  });

  it("renders the active selection outline as a centered overlay", () => {
    const { container } = mount();

    clickCell(container, 0, 0);

    expect(container.querySelector('[data-row="0"][data-col="0"]')).toBeNull();
    expect(within(container).queryByTestId("selection-hit-region")).toBeNull();
    expect(getSelectionCanvasFillRects(container)).toEqual(expect.arrayContaining([
      expect.objectContaining({ fillStyle: "#2563eb", x: 50, y: 47, width: 101, height: 2 }),
      expect.objectContaining({ fillStyle: "#2563eb", x: 49, y: 24, width: 2, height: 25 }),
    ]));
  });

  it("omits redundant top and left baseline seams while keeping internal strokes aligned", async () => {
    const { container } = mount();

    await waitFor(() => {
      const gridOps = getCurrentCanvasFillRectOperations(getGridCanvas(container)).filter(
        (operation) => operation.fillStyle === "#e5e7eb",
      );

      expect(gridOps.some((operation) =>
        Object.is(operation.x, -0) &&
        Object.is(operation.y, -0) &&
        operation.width === 101 &&
        operation.height === 1,
      )).toBe(false);
      expect(gridOps.some((operation) =>
        operation.x === 100 &&
        Object.is(operation.y, -0) &&
        operation.width === 1 &&
        operation.height === 25,
      )).toBe(true);
      expect(gridOps.some((operation) =>
        Object.is(operation.x, -0) &&
        operation.y === 24 &&
        operation.width === 101 &&
        operation.height === 1,
      )).toBe(true);
      expect(gridOps.some((operation) =>
        Object.is(operation.x, -0) &&
        Object.is(operation.y, -0) &&
        operation.width === 1 &&
        operation.height === 25,
      )).toBe(false);
    });
  });

  it("renders header chrome and labels on canvas", async () => {
    const { container } = mount();
    const columnCanvas = getColumnHeaderCanvas(container);
    const rowCanvas = getRowHeaderCanvas(container);
    const cornerCanvas = getCornerHeaderCanvas(container);

    await waitFor(() => {
      expect(
        getCurrentCanvasTextOperations(columnCanvas).some((operation) => operation.text === "A"),
      ).toBe(true);
      expect(
        getCurrentCanvasTextOperations(rowCanvas).some((operation) => operation.text === "1"),
      ).toBe(true);
      expect(
        getCurrentCanvasFillRectOperations(cornerCanvas).some(
          (operation) => operation.fillStyle === "#e5e7eb" && operation.width === 1,
        ),
      ).toBe(true);
    });
  });

  it("highlights the selected row and column headers", () => {
    const { container } = mount();

    act(() => {
      setSelection({ row: 1, col: 1 }, { row: 2, col: 3 });
    });

    expect(getCurrentCanvasFillRectOperations(getColumnHeaderCanvas(container)))
      .toEqual(expect.arrayContaining([
        expect.objectContaining({ fillStyle: "#dbeafe", x: 100, y: 0, width: 100, height: 24 }),
        expect.objectContaining({ fillStyle: "#dbeafe", x: 300, y: 0, width: 100, height: 24 }),
      ]));
    expect(getCurrentCanvasFillRectOperations(getRowHeaderCanvas(container)))
      .toEqual(expect.arrayContaining([
        expect.objectContaining({ fillStyle: "#dbeafe", x: 0, y: 24, width: 50, height: 24 }),
        expect.objectContaining({ fillStyle: "#dbeafe", x: 0, y: 48, width: 50, height: 24 }),
      ]));
  });


  it("virtualizes offscreen cells and mounts them after scrolling into view", async () => {
    controller.dispose(); session.dispose();
    session = createWorkbookSession({rows: 100, cols: 40}, onError); controller = new WorkbookInteractionController(session, onError);

    await setCellInput(50, 20, "FarCell");

    const { container } = mount();
    const grid = getGrid(container);
    const canvas = getGridCanvas(container);

    expect(
      getCurrentCanvasTextOperations(canvas).some(
        (operation) => operation.text === "FarCell",
      ),
    ).toBe(false);

    fireEvent.wheel(grid, {
      deltaMode: 0,
      deltaX: 1900,
      deltaY: 1150,
    });

    await waitFor(() => {
      expect(
        getCurrentCanvasTextOperations(canvas).some(
          (operation) => operation.text === "FarCell",
        ),
      ).toBe(true);
    });
  });

  it("virtualizes offscreen headers on the canvas after scrolling into view", async () => {
    controller.dispose(); session.dispose();
    session = createWorkbookSession({rows: 100, cols: 40}, onError); controller = new WorkbookInteractionController(session, onError);
    const { container } = mount();
    const grid = getGrid(container);
    const columnCanvas = getColumnHeaderCanvas(container);
    const rowCanvas = getRowHeaderCanvas(container);

    expect(within(container).queryByTestId("column-header-cell-20")).toBeNull();
    expect(within(container).queryByTestId("row-header-cell-50")).toBeNull();
    expect(getCurrentCanvasTextOperations(columnCanvas).some((operation) => operation.text === "U")).toBe(false);
    expect(getCurrentCanvasTextOperations(rowCanvas).some((operation) => operation.text === "51")).toBe(false);

    fireEvent.wheel(grid, {
      deltaMode: 0,
      deltaX: 1900,
      deltaY: 1150,
    });

    await waitFor(() => {
      expect(within(container).queryByTestId("column-header-cell-0")).toBeNull();
      expect(within(container).queryByTestId("row-header-cell-0")).toBeNull();
      expect(getCurrentCanvasTextOperations(columnCanvas).some((operation) => operation.text === "U")).toBe(true);
      expect(getCurrentCanvasTextOperations(rowCanvas).some((operation) => operation.text === "51")).toBe(true);
    });
  });


  it("applies horizontal alignment from the toolbar", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const canvas = getGridCanvas(container);

    await act(async () => {
      await setCellInput(0, 0, "Hello");
    });

    clickCell(container, 0, 0);
    await user.click(within(container).getByTitle("Align Center"));
    await waitFor(() => {
      expect(findLastCanvasTextOperation(canvas, "Hello")?.textAlign).toBe("center");
    });

    await user.click(within(container).getByTitle("Align Right"));
    await waitFor(() => {
      expect(findLastCanvasTextOperation(canvas, "Hello")?.textAlign).toBe("right");
    });
  });

  it("applies font family presets from the toolbar", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const canvas = getGridCanvas(container);

    await act(async () => {
      await setCellInput(0, 0, "Hello");
    });

    clickCell(container, 0, 0);
    const fontFamilyInput = within(container).getByLabelText("Font family") as HTMLSelectElement;
    const presets = fontFamilyInput;
    expect(presets.querySelector('option[value="Georgia, serif"]')?.textContent).toBe("Georgia");
    await user.selectOptions(fontFamilyInput, "Georgia, serif");
    await waitFor(() => {
      expect(findLastCanvasTextOperation(canvas, "Hello")?.font).toContain("Georgia, serif");
      expect(cell(0, 0)?.format?.fontFamily).toBe("Georgia, serif");
      expect(fontFamilyInput.value).toBe("Georgia, serif");
    });

    await user.selectOptions(fontFamilyInput, "");
    await waitFor(() => {
      expect(cell(0, 0)?.format?.fontFamily).toBeUndefined();
      expect(findLastCanvasTextOperation(canvas, "Hello")?.font).toContain(CELL_FONT_FAMILY);
      expect(fontFamilyInput.value).toBe("");
    });
  });

  it("redraws canvas text when document fonts finish loading", async () => {
    const fontFaceSet = createMockFontFaceSetController();
    const originalFonts = Object.getOwnPropertyDescriptor(document, "fonts");
    Object.defineProperty(document, "fonts", {
      configurable: true,
      value: fontFaceSet.fontFaceSet,
    });

    try {
      const { container } = mount();
      const canvas = getGridCanvas(container);

      await act(async () => {
        await setCellInput(0, 0, "Hello");
        await formatSelectedCells({ fontFamily: "Montserrat, sans-serif" });
      });

      await waitFor(() => {
        expect(findLastCanvasTextOperation(canvas, "Hello")?.font).toContain("Montserrat, sans-serif");
      });

      const clearRectCountBefore = (canvasOperations.get(canvas) ?? []).filter(
        (operation) => operation.type === "clearRect",
      ).length;

      await act(async () => {
        fontFaceSet.dispatch("loadingdone");
        await fontFaceSet.resolveReady();
      });

      await waitFor(() => {
        const clearRectCountAfter = (canvasOperations.get(canvas) ?? []).filter(
          (operation) => operation.type === "clearRect",
        ).length;
        expect(clearRectCountAfter).toBeGreaterThan(clearRectCountBefore);
      });
    } finally {
      if (originalFonts) {
        Object.defineProperty(document, "fonts", originalFonts);
      } else {
        Reflect.deleteProperty(document, "fonts");
      }
    }
  });

  it("applies font size controls from the toolbar", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const canvas = getGridCanvas(container);

    await act(async () => {
      await setCellInput(0, 0, "Hello");
    });

    clickCell(container, 0, 0);
    const fontSizeInput = within(container).getByLabelText("Font size");
    await user.clear(fontSizeInput);
    await user.type(fontSizeInput, "18{enter}");
    await waitFor(() => {
      expect(findLastCanvasTextOperation(canvas, "Hello")?.font).toContain("18px");
      expect(cell(0, 0)?.format?.fontSize).toBe(18);
    });

    await user.click(within(container).getByRole("button", {name: "Decrease font size"}));
    await waitFor(() => {
      expect(findLastCanvasTextOperation(canvas, "Hello")?.font).toContain("17px");
      expect(cell(0, 0)?.format?.fontSize).toBe(17);
    });

    await user.clear(fontSizeInput);
    await user.type(fontSizeInput, "13{enter}");
    await waitFor(() => {
      expect(findLastCanvasTextOperation(canvas, "Hello")?.font).toContain("13px");
      expect(cell(0, 0)?.format?.fontSize).toBe(13);
    });
    // An explicit size is retained; clearing the field restores inherited/default size.
    await user.clear(fontSizeInput);
    await user.type(fontSizeInput, "{enter}");
    await waitFor(() => {
      expect(cell(0, 0)?.format?.fontSize).toBeUndefined();
      expect(findLastCanvasTextOperation(canvas, "Hello")?.font).toContain("13px");
    });
    await act(async () => {await session.undo();});
    expect(cell(0, 0)?.format?.fontSize).toBe(13);
    await act(async () => {await session.redo();});
    expect(cell(0, 0)?.format?.fontSize).toBeUndefined();
  });

  it("keeps document overflow layout independent of the active selection", async () => {
    const { container } = mount();
    const canvas = getGridCanvas(container);

    await act(async () => {
      await setCellInput(0, 1, "95.3846153846154");
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });

    const originalDocument = session.snapshot().workbook.document();
    const undoDepth = session.snapshot().history.undoDepth;
    for (const selected of [{row: 0, col: 0}, {row: 0, col: 1}, {row: 0, col: 2}, {row: 3, col: 3}]) {
      act(() => setSelection(selected, selected));
      await waitFor(() => {
        const op = findLastCanvasTextOperation(canvas, "95.3846153846154");
        expect(op).toBeDefined();
        expect(op?.textAlign).toBe("right");
        expect(op?.x).toBe((2 * DEFAULT_COL_WIDTH) - CELL_PADDING_X);
      });
    }
    expect(session.snapshot().workbook.document()).toEqual(originalDocument);
    expect(session.snapshot().history.undoDepth).toBe(undoDepth);
  });

  it("applies vertical alignment from the toolbar", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const canvas = getGridCanvas(container);

    await act(async () => {
      await setCellInput(0, 0, "Hello");
      await setRowHeight(0, 60);
    });

    clickCell(container, 0, 0);
    await user.click(within(container).getByRole("button", {name: "Alignment"}));
    await user.click(within(container).getByRole("menuitemradio", {name: "Align Top"}));
    await waitFor(() => {
      expect(findLastCanvasTextOperation(canvas, "Hello")?.y).toBe(15);
    });

    await user.click(within(container).getByRole("button", {name: "Alignment"}));
    await user.click(within(container).getByRole("menuitemradio", {name: "Align Bottom"}));
    await waitFor(() => {
      expect(findLastCanvasTextOperation(canvas, "Hello")?.y).toBe(51);
    });
  });

  it("applies underline and strikethrough from the toolbar", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const canvas = getGridCanvas(container);

    await act(async () => {
      await setCellInput(0, 0, "Hello");
    });

    clickCell(container, 0, 0);
    await user.click(within(container).getByTitle("Underline (Ctrl+U)"));
    await waitFor(() => {
      const decorations = getCanvasDecorationOperations(canvas, "Hello");
      expect(decorations).toHaveLength(1);
      expect(cell(0, 0)?.format?.underline).toBe(true);
    });

    await user.click(within(container).getByTitle("Strikethrough"));
    await waitFor(() => {
      const decorations = getCanvasDecorationOperations(canvas, "Hello");
      expect(decorations).toHaveLength(2);
      expect(cell(0, 0)?.format?.strikethrough).toBe(true);
    });
  });
});

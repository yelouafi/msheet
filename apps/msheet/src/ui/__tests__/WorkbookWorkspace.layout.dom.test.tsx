// @vitest-environment jsdom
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
import {CELL_EDITOR_BORDER_WIDTH, CELL_PADDING_X, CELL_PADDING_Y, getCellLineHeightForSize} from "../cell-text-layout";
import {mockGridLayout, getGridCanvas, findCanvasFillRect, findLastCanvasFillRectIndex, findLastCanvasTextOperation,
  getCurrentCanvasTextOperations, getSelectionCanvasFillRects} from "./grid-canvas-dom-test-harness";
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
    const clearOptions = within(container).getByRole("combobox", {name: "Clear options"});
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
    await user.selectOptions(within(container).getByRole("combobox", {name: "Clear options"}), "all");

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

    const wrapButton = within(container).getByRole("combobox", {name: "Text wrapping"});
    const overflowOption = within(wrapButton).getByRole("option", {name: "Overflow"}) as HTMLOptionElement;
    expect(overflowOption.selected).toBe(true);
    await user.selectOptions(wrapButton, "wrap");
    await waitFor(() => {
      const wrappedOps = getCurrentCanvasTextOperations(canvas)
        .filter((operation) => operation.text === "hello " || operation.text === "world");
      expect(wrappedOps).toHaveLength(2);
      expect(findLastCanvasTextOperation(canvas, "hello world")).toBeUndefined();
      expect(cell(0, 0)?.format?.wrapStyle).toBe("wrap");
    });

    await user.selectOptions(wrapButton, "clip");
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
      expect(getActiveSheet().rowHeights[0]).toBe(52);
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
      expect(getActiveSheet().rowHeights[0]).toBe(72);
    });

    await act(async () => {
      await setColumnWidth(0, 72);
    });

    await waitFor(() => {
      expect(getActiveSheet().rowHeights[0]).toBe(52);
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
      expect(getActiveSheet().rowHeights[0]).toBe(52);
    });

    await act(async () => {
      await formatSelectedCells({ fontSize: 18 });
    });

    await waitFor(() => {
      expect(getActiveSheet().rowHeights[0]).toBe(68);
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
      expect(getActiveSheet().rowHeights[0]).toBe(52);
    });
  });

});

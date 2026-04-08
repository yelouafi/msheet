// @vitest-environment jsdom

import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { act, cleanup, fireEvent, render, waitFor, within } from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import { Spreadsheet } from "../Spreadsheet";
import { resetSpreadsheetStore, useSpreadsheetStore } from "../../store/spreadsheet-store";
import { COL_HEADER_HEIGHT, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT, ROW_HEADER_WIDTH } from "../../engine/config";

function mockGridLayout() {
  const rect = {
    x: 0,
    y: 0,
    left: 0,
    top: 0,
    right: 1200,
    bottom: 800,
    width: 1200,
    height: 800,
    toJSON() {
      return this;
    },
  };

  vi.spyOn(HTMLElement.prototype, "getBoundingClientRect").mockImplementation(() => rect);
  vi.spyOn(window, "requestAnimationFrame").mockImplementation((callback: FrameRequestCallback) => {
    callback(0);
    return 0;
  });
}

function getGrid(container: HTMLElement) {
  const grid = container.querySelector('div[tabindex="0"]');
  expect(grid).toBeInstanceOf(HTMLDivElement);
  return grid as HTMLDivElement;
}

function getFormulaBarInput(container: HTMLElement) {
  return within(container).getByLabelText("Formula bar") as HTMLInputElement;
}

function getCell(container: HTMLElement, row: number, col: number) {
  const cell = container.querySelector(`[data-row="${row}"][data-col="${col}"]`);
  expect(cell).toBeInstanceOf(HTMLElement);
  return cell as HTMLElement;
}

function getCellContent(container: HTMLElement, row: number, col: number) {
  const content = getCell(container, row, col).firstElementChild;
  expect(content).toBeInstanceOf(HTMLElement);
  return content as HTMLElement;
}

function clickCell(container: HTMLElement, row: number, col: number) {
  const cell = getCell(container, row, col);
  const clientX = ROW_HEADER_WIDTH + (col * DEFAULT_COL_WIDTH) + 10;
  const clientY = COL_HEADER_HEIGHT + (row * DEFAULT_ROW_HEIGHT) + 6;
  fireEvent.mouseDown(cell, { clientX, clientY });
  fireEvent.mouseUp(cell, { clientX, clientY });
}

describe("Spreadsheet DOM interactions", () => {
  beforeEach(() => {
    localStorage.clear();
    resetSpreadsheetStore({ persistence: null, rows: 20, cols: 10 });
    mockGridLayout();
  });

  afterEach(() => {
    cleanup();
    vi.restoreAllMocks();
  });

  it("keeps the in-cell editor focused after clicking a formula reference", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const grid = getGrid(container);

    act(() => {
      useSpreadsheetStore.getState().setActiveCell({ row: 0, col: 2 });
      useSpreadsheetStore.getState().setCellInput(0, 0, "10");
      useSpreadsheetStore.getState().setCellInput(0, 1, "20");
    });

    (grid as HTMLDivElement).focus();
    await user.keyboard("=");

    let editor = within(grid).getByLabelText("Cell editor") as HTMLInputElement;
    expect(editor.value).toBe("=");
    await waitFor(() => {
      expect(document.activeElement).toBe(editor);
    });

    clickCell(container, 0, 0);

    editor = within(grid).getByLabelText("Cell editor") as HTMLInputElement;
    await waitFor(() => {
      expect(document.activeElement).toBe(editor);
      expect(editor.value).toBe("=A1");
    });

    await user.keyboard("+");

    expect(within(grid).getByLabelText("Cell editor")).toBe(editor);
    expect(editor.value).toBe("=A1+");
    expect(useSpreadsheetStore.getState().editValue).toBe("=A1+");
  });

  it("keeps the formula bar focused after clicking a formula reference", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const formulaBarInput = getFormulaBarInput(container);

    act(() => {
      useSpreadsheetStore.getState().setActiveCell({ row: 0, col: 2 });
      useSpreadsheetStore.getState().setCellInput(0, 0, "10");
      useSpreadsheetStore.getState().setCellInput(0, 1, "20");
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
    expect(useSpreadsheetStore.getState().editValue).toBe("=A1+");
  });

  it("keeps cross-sheet formula editing on the formula bar when the in-cell editor is hidden", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const formulaBarInput = getFormulaBarInput(container);
    let sheet1Id = "";
    let sheet2Id = "";

    act(() => {
      const store = useSpreadsheetStore.getState();
      sheet1Id = store.activeSheetId;
      store.setCellInput(0, 0, "50");
      store.addSheet();
      sheet2Id = useSpreadsheetStore.getState().activeSheetId;
      useSpreadsheetStore.getState().setActiveCell({ row: 0, col: 0 });
    });

    await user.click(formulaBarInput);
    await user.keyboard("=");

    act(() => {
      useSpreadsheetStore.getState().setActiveSheet(sheet1Id);
    });

    await waitFor(() => {
      expect(document.activeElement).toBe(formulaBarInput);
      expect(useSpreadsheetStore.getState().editingSheetId).toBe(sheet2Id);
      expect(within(getGrid(container)).queryByLabelText("Cell editor")).toBeNull();
    });

    clickCell(container, 0, 0);

    await waitFor(() => {
      expect(document.activeElement).toBe(formulaBarInput);
      expect(formulaBarInput.value).toBe("=Sheet1!A1");
    });

    await user.keyboard("+1{Enter}");

    expect(useSpreadsheetStore.getState().editingCell).toBeNull();
    expect(useSpreadsheetStore.getState().getCellData(sheet2Id, 0, 0)?.input).toBe("=Sheet1!A1+1");
    expect(useSpreadsheetStore.getState().getCellData(sheet2Id, 0, 0)?.value).toBe(51);
  });

  it("activates the merge anchor when clicking a covered merged cell", async () => {
    const { container } = render(<Spreadsheet />);

    act(() => {
      const store = useSpreadsheetStore.getState();
      store.setCellInput(0, 0, "Merged");
      store.setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
      store.mergeSelectedCells();
    });

    clickCell(container, 0, 1);

    expect(useSpreadsheetStore.getState().selection.activeCell).toEqual({ row: 0, col: 0 });
    expect(useSpreadsheetStore.getState().selection.ranges[0].end).toEqual({ row: 1, col: 1 });
  });

  it("applies border presets from the toolbar", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    clickCell(container, 0, 0);

    await user.click(within(container).getByRole("button", { name: "Borders" }));
    await user.click(within(container).getByRole("menuitem", { name: "All Borders" }));

    expect(useSpreadsheetStore.getState().getCellData(useSpreadsheetStore.getState().activeSheetId, 0, 0)?.format).toMatchObject({
      borderTop: true,
      borderRight: true,
      borderBottom: true,
      borderLeft: true,
    });
  });

  it("applies horizontal alignment from the toolbar", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      useSpreadsheetStore.getState().setCellInput(0, 0, "Hello");
    });

    clickCell(container, 0, 0);
    await user.click(within(container).getByTitle("Align Center"));

    expect(getCellContent(container, 0, 0).style.justifyContent).toBe("center");

    await user.click(within(container).getByTitle("Align Right"));
    expect(getCellContent(container, 0, 0).style.justifyContent).toBe("flex-end");
  });
});

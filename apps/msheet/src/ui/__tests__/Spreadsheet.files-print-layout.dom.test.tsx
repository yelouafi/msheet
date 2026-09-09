// @vitest-environment jsdom

import { describe, expect, it, vi } from "vitest";
import { act, fireEvent, render, waitFor, within } from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import { Spreadsheet } from "../Spreadsheet";
import { parseNativeWorkbook, parseXlsxWorkbook } from "../spreadsheet-file-formats";
import { getSpreadsheetRuntime } from "../../store/spreadsheet-runtime";
import { getSpreadsheetStoreDebugSnapshot } from "../../../tests/spreadsheet-store-debug";
import { addGreaterThanConditionalFormatRule, commitEdit, doubleClickCell, dispatchToolbarFreezePaneCommand, getActiveSheet, getCellData, setCellInput, setColumnWidth, setRowHeight, setSelection } from "../../test-utils/spreadsheet-test-commands";
import { DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT } from "@msheet/core/spreadsheet-defaults";
import type { PersistedState } from "@msheet/workbook";
import { getEffectiveCellFormat } from "@msheet/conditional-formatting";
import { getCellBorderStyle } from "@msheet/core/borders";
import { setDisplayLanguage } from "../../store/display-language-model";
import { CELL_EDITOR_BORDER_WIDTH, CELL_PADDING_X, CELL_PADDING_Y, getCellLineHeightForSize } from "../cell-text-layout";
import {
  applyBorderPreset,
  clickCell,
  findCanvasFillRect,
  findLastCanvasFillRectIndex,
  findLastCanvasTextOperation,
  formatSelectedCells,
  getCurrentCanvasTextOperations,
  getGrid,
  getGridCanvas,
  getSelectionCanvasFillRects,
  installSpreadsheetDomTestSetup,
  openAppSubmenu,
  openPageSetupSubmenu,
  rightClickCell,
} from "./spreadsheet-dom-test-harness";

describe("Spreadsheet DOM interactions: files print layout", () => {
  installSpreadsheetDomTestSetup();
it("clears selected formatting from the toolbar", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const canvas = getGridCanvas(container);

    act(() => {
      setCellInput(0, 0, "1000.12");
      formatSelectedCells({
        bold: true,
        bgColor: "#ff00ff",
        displayFormat: "0.00E+00",
      });
      applyBorderPreset("all");
      addGreaterThanConditionalFormatRule(500, { textColor: "#0b8043" });
    });

    clickCell(container, 0, 0);
    await user.click(within(container).getByTestId("toolbar-clear-options"));
    const clearOptions = within(container).getByRole("menu", { name: "Clear options" });
    expect(within(clearOptions).getByRole("menuitem", { name: "Clear content" })).toBeTruthy();
    expect(within(clearOptions).getByRole("menuitem", { name: "Clear formatting" })).toBeTruthy();
    expect(within(clearOptions).getByRole("menuitem", { name: "Clear all" })).toBeTruthy();
    await user.keyboard("{Escape}");
    await user.click(within(container).getByTestId("toolbar-clear-formatting"));

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.cells["0,0"]?.input).toBe("1000.12");
      expect(sheet.cells["0,0"]?.format).toBeUndefined();
      expect(sheet.conditionalFormats ?? []).toEqual([]);
      expect(getEffectiveCellFormat(sheet, { row: 0, col: 0 }, sheet.cells["0,0"]?.format)?.textColor)
        .toBeUndefined();
      expect(getCellBorderStyle(sheet.borderEdges, 0, 0, "top")).toBeUndefined();
      expect(findLastCanvasTextOperation(canvas, "1000.12")).toBeDefined();
    });
  });

  it("clears selected content and formatting from the toolbar menu", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "1000.12");
      formatSelectedCells({
        bold: true,
        bgColor: "#ff00ff",
      });
      applyBorderPreset("all");
      addGreaterThanConditionalFormatRule(500, { textColor: "#0b8043" });
    });

    clickCell(container, 0, 0);
    await user.click(within(container).getByTestId("toolbar-clear-options"));
    await user.click(within(container).getByTestId("toolbar-clear-all"));

    await waitFor(() => {
      const sheet = getActiveSheet();
      expect(sheet.cells["0,0"]).toBeUndefined();
      expect(sheet.cells["0,0"]?.format).toBeUndefined();
      expect(sheet.conditionalFormats ?? []).toEqual([]);
      expect(getCellBorderStyle(sheet.borderEdges, 0, 0, "top")).toBeUndefined();
    });
  });

  it("renders selection shading separately from baseline grid strokes", async () => {
    const { container } = render(<Spreadsheet />);
    const canvas = getGridCanvas(container);

    act(() => {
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
    const { container } = render(<Spreadsheet />);
    const canvas = getGridCanvas(container);

    act(() => {
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
      formatSelectedCells({ bgColor: "#ff00ff" });
      setSelection({ row: 0, col: 1 }, { row: 0, col: 1 });
    });

    await waitFor(() => {
      const formattedFillIndex = findLastCanvasFillRectIndex(canvas, "#ff00ff");
      const gridStrokeIndex = findLastCanvasFillRectIndex(canvas, "#e5e7eb");

      expect(formattedFillIndex).toBeGreaterThan(gridStrokeIndex);
    });
  });

  it("keeps the active formatted cell background instead of forcing white", async () => {
    const { container } = render(<Spreadsheet />);
    const canvas = getGridCanvas(container);

    act(() => {
      setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });
      formatSelectedCells({ bgColor: "#ff00ff" });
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
    const { container } = render(<Spreadsheet />);
    const canvas = getGridCanvas(container);

    act(() => {
      setCellInput(0, 0, "hello world");
      setColumnWidth(0, 72);
    });

    clickCell(container, 0, 0);
    await waitFor(() => {
      expect(findLastCanvasTextOperation(canvas, "hello world")).toBeTruthy();
    });

    const wrapButton = within(container).getByTitle("Text wrapping");
    await user.click(wrapButton);

    const overflowOption = within(container).getByRole("menuitemradio", { name: "Overflow" });
    expect(overflowOption.getAttribute("aria-checked")).toBe("true");

    await user.click(within(container).getByRole("menuitemradio", { name: "Wrap" }));
    await waitFor(() => {
      const wrappedOps = getCurrentCanvasTextOperations(canvas)
        .filter((operation) => operation.text === "hello " || operation.text === "world");
      expect(wrappedOps).toHaveLength(2);
      expect(findLastCanvasTextOperation(canvas, "hello world")).toBeUndefined();
      expect(getActiveSheet().cells["0,0"]?.format?.wrapStyle).toBe("wrap");
    });

    await user.click(wrapButton);
    await user.click(within(container).getByRole("menuitemradio", { name: "Clip" }));
    expect(getActiveSheet().cells["0,0"]?.format?.wrapStyle).toBe("clip");
  });

  it("auto-expands the row immediately when switching a long cell to wrap", async () => {
    render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "hello world");
      setColumnWidth(0, 72);
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });

    expect(getActiveSheet().rowHeights[0]).toBeUndefined();

    act(() => {
      formatSelectedCells({ wrapStyle: "wrap" });
    });

    await waitFor(() => {
      expect(getActiveSheet().rowHeights[0]).toBe(52);
    });
  });

  it("recomputes wrapped row height when the column width changes", async () => {
    render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "hello world");
      setColumnWidth(0, 48);
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
      formatSelectedCells({ wrapStyle: "wrap" });
    });

    await waitFor(() => {
      expect(getActiveSheet().rowHeights[0]).toBe(72);
    });

    act(() => {
      setColumnWidth(0, 72);
    });

    await waitFor(() => {
      expect(getActiveSheet().rowHeights[0]).toBe(52);
    });
  });

  it("recomputes wrapped row height when the font size changes", async () => {
    render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "hello world");
      setColumnWidth(0, 72);
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
      formatSelectedCells({ wrapStyle: "wrap" });
    });

    await waitFor(() => {
      expect(getActiveSheet().rowHeights[0]).toBe(52);
    });

    act(() => {
      formatSelectedCells({ fontSize: 18 });
    });

    await waitFor(() => {
      expect(getActiveSheet().rowHeights[0]).toBe(68);
    });
  });

  it("recomputes row height for larger single-line font sizes", async () => {
    render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "Hello");
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    });

    expect(getActiveSheet().rowHeights[0]).toBeUndefined();

    act(() => {
      formatSelectedCells({ fontSize: 24 });
    });

    await waitFor(() => {
      expect(getActiveSheet().rowHeights[0]).toBe(41);
    });
  });

  it("matches in-cell editor text metrics to the rendered cell text", () => {
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "Hello");
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
      formatSelectedCells({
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
    expect(editor.style.color).toBe("rgb(18, 52, 86)");
    expect(Number.parseInt(editor.style.paddingLeft, 10) + CELL_EDITOR_BORDER_WIDTH).toBe(CELL_PADDING_X);
    expect(Number.parseInt(editor.style.paddingTop, 10) + CELL_EDITOR_BORDER_WIDTH).toBe(CELL_PADDING_Y);
  });

  it("keeps the in-cell editor unwrapped and expands it horizontally while editing", async () => {
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "hello world again");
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
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "salut");
      setRowHeight(0, 60);
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
      formatSelectedCells({ verticalAlign: "top" });
      doubleClickCell({ row: 0, col: 0 });
    });

    let editor = within(getGrid(container)).getByLabelText("Cell editor") as HTMLTextAreaElement;
    await waitFor(() => {
      expect(editor.style.paddingTop).toBe("0px");
      expect(editor.style.paddingBottom).toBe("36px");
    });

    act(() => {
      commitEdit();
      formatSelectedCells({ verticalAlign: "bottom" });
      doubleClickCell({ row: 0, col: 0 });
    });

    editor = within(getGrid(container)).getByLabelText("Cell editor") as HTMLTextAreaElement;
    await waitFor(() => {
      expect(editor.style.paddingTop).toBe("36px");
      expect(editor.style.paddingBottom).toBe("0px");
    });
  });

  it("vertically centers single-line editor text in taller rows", async () => {
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "salut");
      setRowHeight(0, 60);
      doubleClickCell({ row: 0, col: 0 });
    });

    const editor = within(getGrid(container)).getByLabelText("Cell editor") as HTMLTextAreaElement;
    await waitFor(() => {
      expect(editor.style.height).toBe("60px");
      expect(editor.style.paddingTop).toBe("18px");
      expect(editor.style.paddingBottom).toBe("18px");
    });
  });

  it("expands the row after committing a wrapped long edit", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const grid = getGrid(container);

    act(() => {
      setColumnWidth(0, 72);
      formatSelectedCells({ wrapStyle: "wrap" });
    });

    (grid as HTMLDivElement).focus();
    await user.keyboard("hello world");
    await user.keyboard("{Enter}");

    await waitFor(() => {
      expect(getActiveSheet().rowHeights[0]).toBe(52);
    });
  });

  it("centers single-line canvas text vertically within the cell line box", async () => {
    const { container } = render(<Spreadsheet />);
    const canvas = getGridCanvas(container);

    act(() => {
      setCellInput(0, 0, "Hello");
    });

    await waitFor(() => {
      const op = findLastCanvasTextOperation(canvas, "Hello");
      expect(op).toBeDefined();
      expect(op?.y).toBe(15);
    });
  });

  it("uses a consistent canvas baseline across glyph shapes", async () => {
    const { container } = render(<Spreadsheet />);
    const canvas = getGridCanvas(container);

    act(() => {
      setCellInput(0, 0, "Hello");
      setCellInput(0, 1, "yyy");
    });

    await waitFor(() => {
      const hello = findLastCanvasTextOperation(canvas, "Hello");
      const yyy = findLastCanvasTextOperation(canvas, "yyy");
      expect(hello).toBeDefined();
      expect(yyy).toBeDefined();
      expect(hello?.y).toBe(yyy?.y);
    });
  });

  it("imports CSV files through the toolbar and reports invalid delimited text", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    const input = within(container).getByTestId("delimited-text-file-input") as HTMLInputElement;
    const extraRows = Array.from({ length: 18 }, (_, rowOffset) =>
      Array.from({ length: 11 }, (_, colOffset) => `R${rowOffset + 4}C${colOffset + 1}`).join(",")
    ).join("\n");
    const csvFile = new File([
      `Name,Note\n\"Ada\",\"hello, \"\"world\"\"\"\nLinus,\"line 1\nline 2\"\n${extraRows}`,
    ], "sales.csv", { type: "text/csv" });

    await user.click(within(container).getByRole("button", { name: "CSV/TSV import/export" }));
    expect(within(container).getByRole("menu", { name: "CSV/TSV options" })).toBeDefined();
    await user.click(within(container).getByRole("menuitem", { name: "Import CSV/TSV" }));
    expect(within(container).queryByTestId("delimited-text-menu")).toBeNull();

    fireEvent.change(input, { target: { files: [csvFile] } });

    await waitFor(() => {
      const state = getSpreadsheetStoreDebugSnapshot();
      expect(state.sheets[state.activeSheetId]?.name).toBe("sales");
      expect(getCellData(state.activeSheetId, 0, 0)?.input).toBe("Name");
      expect(getCellData(state.activeSheetId, 1, 1)?.input).toBe("hello, \"world\"");
      expect(getCellData(state.activeSheetId, 2, 1)?.input).toBe("line 1\nline 2");
      expect(state.config).toEqual({ rows: 21, cols: 11 });
      expect(getCellData(state.activeSheetId, 20, 10)?.input).toBe("R21C11");
    });

    const invalidFile = new File(["\"unterminated"], "broken.csv", { type: "text/csv" });
    fireEvent.change(input, { target: { files: [invalidFile] } });

    await waitFor(() => {
      expect(within(container).getByTestId("delimited-text-import-error").textContent)
        .toBe("Invalid delimited text.");
    });
  });

  it("exports the active sheet as CSV or TSV downloads using displayed values", async () => {
    const objectUrls = new Map<string, Blob>();
    const originalCreateObjectUrl = URL.createObjectURL;
    const originalRevokeObjectUrl = URL.revokeObjectURL;
    const createObjectURL = vi.fn((blob: Blob) => {
      const url = `blob:test-${objectUrls.size}`;
      objectUrls.set(url, blob);
      return url;
    });
    const revokeObjectURL = vi.fn();
    Object.defineProperty(URL, "createObjectURL", {
      configurable: true,
      value: createObjectURL,
    });
    Object.defineProperty(URL, "revokeObjectURL", {
      configurable: true,
      value: revokeObjectURL,
    });
    const clickedDownloads: Array<{ download: string; href: string }> = [];
    vi.spyOn(HTMLAnchorElement.prototype, "click").mockImplementation(function click(
      this: HTMLAnchorElement,
    ) {
      clickedDownloads.push({
        download: this.download,
        href: this.href,
      });
    });

    try {
      const user = userEvent.setup();
      const { container } = render(<Spreadsheet />);

      act(() => {
        setCellInput(0, 0, "10");
        setCellInput(0, 1, "=A1*2");
        setCellInput(1, 0, "hello, \"world\"");
      });

      await user.click(within(container).getByRole("button", { name: "CSV/TSV import/export" }));
      await user.click(within(container).getByRole("menuitem", { name: "Export CSV" }));
      await user.click(within(container).getByRole("button", { name: "CSV/TSV import/export" }));
      await user.click(within(container).getByRole("menuitem", { name: "Export TSV" }));

      expect(clickedDownloads).toEqual([
        { download: "Sheet1.csv", href: "blob:test-0" },
        { download: "Sheet1.tsv", href: "blob:test-1" },
      ]);
      const csvBlob = objectUrls.get("blob:test-0");
      const tsvBlob = objectUrls.get("blob:test-1");
      expect(csvBlob).toBeInstanceOf(Blob);
      expect(tsvBlob).toBeInstanceOf(Blob);
      await expect(csvBlob!.text()).resolves.toBe(
        "10,20\n\"hello, \"\"world\"\"\",",
      );
      await expect(tsvBlob!.text()).resolves.toBe(
        "10\t20\n\"hello, \"\"world\"\"\"\t",
      );
      expect(revokeObjectURL).toHaveBeenCalledWith("blob:test-0");
      expect(revokeObjectURL).toHaveBeenCalledWith("blob:test-1");
    } finally {
      Object.defineProperty(URL, "createObjectURL", {
        configurable: true,
        value: originalCreateObjectUrl,
      });
      Object.defineProperty(URL, "revokeObjectURL", {
        configurable: true,
        value: originalRevokeObjectUrl,
      });
    }
  });

  it("downloads, creates, and reopens native workbooks without persisting display language", async () => {
    const objectUrls = new Map<string, Blob>();
    const originalCreateObjectUrl = URL.createObjectURL;
    const originalRevokeObjectUrl = URL.revokeObjectURL;
    Object.defineProperty(URL, "createObjectURL", {
      configurable: true,
      value: vi.fn((blob: Blob) => {
        const url = `blob:native-${objectUrls.size}`;
        objectUrls.set(url, blob);
        return url;
      }),
    });
    Object.defineProperty(URL, "revokeObjectURL", {
      configurable: true,
      value: vi.fn(),
    });
    const clickedDownloads: Array<{ download: string; href: string }> = [];
    vi.spyOn(HTMLAnchorElement.prototype, "click").mockImplementation(function click(
      this: HTMLAnchorElement,
    ) {
      clickedDownloads.push({ download: this.download, href: this.href });
    });

    try {
      const user = userEvent.setup();
      const { container } = render(<Spreadsheet />);
      const input = within(container).getByTestId("native-workbook-file-input") as HTMLInputElement;

      act(() => {
        setCellInput(0, 0, "Native value");
        setCellInput(0, 1, "=1+2");
      });
      await user.click(within(container).getByRole("menuitem", { name: "File" }));
      await user.click(within(container).getByRole("menuitem", { name: /^Save a Copy/ }));

      expect(clickedDownloads).toEqual([
        { download: "Untitled spreadsheet.msheet", href: "blob:native-0" },
      ]);
      const exportedText = await objectUrls.get("blob:native-0")!.text();
      const exported = parseNativeWorkbook(exportedText);
      const exportedSheetId = exported.state.sheetOrder[0]!;
      expect(exported.state.sheets[exportedSheetId]!.cells["0,0"]?.input).toBe("Native value");

      await user.click(within(container).getByRole("menuitem", { name: "File" }));
      await user.click(within(container).getByRole("menuitem", { name: /^New workbook/ }));
      expect(getCellData(getSpreadsheetStoreDebugSnapshot().activeSheetId, 0, 0)).toBeUndefined();
      expect(within(container).getByTestId("workbook-name").textContent).toBe("Untitled spreadsheet");

      act(() => setDisplayLanguage("fr"));
      fireEvent.change(input, {
        target: {
          files: [new File([exportedText], "Quarterly plan.msheet", {
            type: "application/vnd.msheet+json",
          })],
        },
      });

      await waitFor(() => {
        const snapshot = getSpreadsheetStoreDebugSnapshot();
        expect(getCellData(snapshot.activeSheetId, 0, 0)?.input).toBe("Native value");
        expect(snapshot.displayLanguage).toBe("fr");
        expect(within(container).getByTestId("workbook-name").textContent).toBe("Quarterly plan");
      });
      expect(localStorage.getItem("msheet-workbook-file-name")).toBe("Quarterly plan.msheet");
      const recovery = JSON.parse(localStorage.getItem("msheet-data") ?? "null") as PersistedState;
      expect(recovery.sheets[recovery.sheetOrder[0]!]!.cells["0,0"]?.input).toBe("Native value");
      expect(JSON.stringify(recovery)).not.toContain("displayLanguage");
    } finally {
      Object.defineProperty(URL, "createObjectURL", {
        configurable: true,
        value: originalCreateObjectUrl,
      });
      Object.defineProperty(URL, "revokeObjectURL", {
        configurable: true,
        value: originalRevokeObjectUrl,
      });
    }
  });

  it("keeps the current workbook and identity when a native file is malformed", async () => {
    const { container } = render(<Spreadsheet />);
    const input = within(container).getByTestId("native-workbook-file-input") as HTMLInputElement;
    act(() => setCellInput(0, 0, "Keep me"));
    const runtimeId = getSpreadsheetRuntime().id;

    fireEvent.change(input, {
      target: {
        files: [new File(["{"], "broken.msheet", { type: "application/vnd.msheet+json" })],
      },
    });

    await waitFor(() => {
      expect(within(container).getByText(
        "Could not open workbook: The file is not valid JSON.",
      )).toBeTruthy();
    });
    expect(getSpreadsheetRuntime().id).toBe(runtimeId);
    expect(getCellData(getSpreadsheetStoreDebugSnapshot().activeSheetId, 0, 0)?.input).toBe("Keep me");
    expect(localStorage.getItem("msheet-workbook-file-name")).toBeNull();
  });

  it("downloads and safely reopens the XLSX workbook-semantics baseline", async () => {
    const objectUrls = new Map<string, Blob>();
    const originalCreateObjectUrl = URL.createObjectURL;
    const originalRevokeObjectUrl = URL.revokeObjectURL;
    Object.defineProperty(URL, "createObjectURL", {
      configurable: true,
      value: vi.fn((blob: Blob) => {
        const url = `blob:xlsx-${objectUrls.size}`;
        objectUrls.set(url, blob);
        return url;
      }),
    });
    Object.defineProperty(URL, "revokeObjectURL", {
      configurable: true,
      value: vi.fn(),
    });
    const clickedDownloads: Array<{ download: string; href: string }> = [];
    vi.spyOn(HTMLAnchorElement.prototype, "click").mockImplementation(function click(
      this: HTMLAnchorElement,
    ) {
      clickedDownloads.push({ download: this.download, href: this.href });
    });

    try {
      const user = userEvent.setup();
      const { container } = render(<Spreadsheet />);
      const input = within(container).getByTestId("native-workbook-file-input") as HTMLInputElement;
      act(() => {
        setCellInput(0, 0, "XLSX value");
        setCellInput(0, 1, "=1+2");
        setCellInput(1, 0, "Keep");
        setCellInput(2, 0, "Drop");
        const { engine, session } = getSpreadsheetRuntime();
        const sheetId = session.getState().activeSheetId;
        engine.setSheetTabColor(sheetId, "#7c3aed");
        engine.defineNamedRange("ExportedName", {
          sheetId,
          start: { row: 0, col: 0 },
          end: { row: 0, col: 1 },
        });
        engine.formatCells(
          sheetId,
          [{ row: 0, col: 0 }],
          { wrapStyle: "clip" },
        );
        engine.applyRangeFilter(sheetId, {
          topLeft: { row: 0, col: 0 },
          bottomRight: { row: 2, col: 1 },
        }, { 0: { type: "equals", value: "Keep" } });
        engine.groupRows(sheetId, 3, 2);
        engine.groupColumns(sheetId, 2, 2);
        engine.setOutlineGroupCollapsed(
          sheetId,
          "row",
          engine.getOutlineGroups(sheetId, "row")[0]!.id,
          true,
        );
      });

      const downloadMenu = openAppSubmenu(container, "File", "Download");
      await user.click(within(downloadMenu).getByRole("menuitem", { name: "Download as XLSX" }));
      await waitFor(() => expect(clickedDownloads).toEqual([
        { download: "Untitled spreadsheet.xlsx", href: "blob:xlsx-0" },
      ]));
      await waitFor(() => {
        expect(within(container).getByText(
          "Downloaded Untitled spreadsheet.xlsx (1 compatibility warning(s))",
        )).toBeTruthy();
      });
      const warningDetails = within(container).getByTestId("xlsx-warning-details");
      await user.click(within(warningDetails).getByText("Compatibility details (1)"));
      expect(within(warningDetails).getByText(
        "Sheet1: Clip text behavior is exported as ordinary unwrapped text.",
      )).toBeTruthy();

      const exportedBlob = objectUrls.get("blob:xlsx-0")!;
      expect(exportedBlob.type).toBe(
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
      const parsed = await parseXlsxWorkbook(await exportedBlob.arrayBuffer());
      const exportedSheetId = parsed.state.sheetOrder[0]!;
      expect(parsed.state.sheets[exportedSheetId]!.cells["0,0"]?.input).toBe("XLSX value");
      expect(parsed.state.namedRanges?.EXPORTEDNAME).toMatchObject({
        name: "ExportedName",
        sheetId: exportedSheetId,
      });
      expect(parsed.state.sheets[exportedSheetId]!.filters).toMatchObject({
        criteria: { 0: { type: "equals", value: "Keep" } },
      });
      expect(parsed.state.sheets[exportedSheetId]!.rowGroups).toMatchObject([
        { start: 3, end: 4, collapsed: true },
      ]);
      expect(parsed.state.sheets[exportedSheetId]!.columnGroups).toMatchObject([
        { start: 2, end: 3, collapsed: false },
      ]);
      expect(parsed.state.sheets[exportedSheetId]!.tabColor).toBe("#7c3aed");

      await user.click(within(container).getByRole("menuitem", { name: "File" }));
      await user.click(within(container).getByRole("menuitem", { name: /^New workbook/ }));
      fireEvent.change(input, {
        target: {
          files: [new File([exportedBlob], "Quarterly plan.xlsx", {
            type: exportedBlob.type,
          })],
        },
      });

      await waitFor(() => {
        const snapshot = getSpreadsheetStoreDebugSnapshot();
        expect(getCellData(snapshot.activeSheetId, 0, 0)?.input).toBe("XLSX value");
        expect(getCellData(snapshot.activeSheetId, 0, 1)?.input).toBe("=1+2");
        expect(snapshot.sheets[snapshot.activeSheetId]!.filters).toMatchObject({
          criteria: { 0: { type: "equals", value: "Keep" } },
        });
        expect(snapshot.sheets[snapshot.activeSheetId]!.rowGroups).toMatchObject([
          { start: 3, end: 4, collapsed: true },
        ]);
        expect(snapshot.sheets[snapshot.activeSheetId]!.tabColor).toBe("#7c3aed");
        expect(within(container).getByTestId("workbook-name").textContent).toBe("Quarterly plan");
      });
      expect(localStorage.getItem("msheet-workbook-file-name")).toBe("Quarterly plan.xlsx");
    } finally {
      Object.defineProperty(URL, "createObjectURL", {
        configurable: true,
        value: originalCreateObjectUrl,
      });
      Object.defineProperty(URL, "revokeObjectURL", {
        configurable: true,
        value: originalRevokeObjectUrl,
      });
    }
  });

  it("keeps the current workbook when an XLSX file is malformed", async () => {
    const { container } = render(<Spreadsheet />);
    const input = within(container).getByTestId("native-workbook-file-input") as HTMLInputElement;
    act(() => setCellInput(0, 0, "Keep XLSX state"));
    const runtimeId = getSpreadsheetRuntime().id;

    fireEvent.change(input, {
      target: {
        files: [new File(["not a workbook"], "broken.xlsx", {
          type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        })],
      },
    });

    await waitFor(() => {
      expect(within(container).getByText(
        "Could not open XLSX workbook: The file is not a valid XLSX workbook.",
      )).toBeTruthy();
    });
    expect(getSpreadsheetRuntime().id).toBe(runtimeId);
    expect(getCellData(getSpreadsheetStoreDebugSnapshot().activeSheetId, 0, 0)?.input)
      .toBe("Keep XLSX state");
  });

  it("contains print-preview focus and restores the grid for File > Print and Ctrl+P", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    await user.click(within(container).getByRole("menuitem", { name: "File" }));
    await user.click(within(container).getByRole("menuitem", { name: /^Print/ }));
    const dialog = within(container).getByRole("dialog", { name: "Print preview" });
    const closeButton = within(dialog).getByRole("button", { name: "Close print preview" });
    await waitFor(() => expect(document.activeElement).toBe(closeButton));

    const focusable = Array.from(dialog.querySelectorAll<HTMLElement>([
      "button:not([disabled])",
      "input:not([disabled])",
      "select:not([disabled])",
      "textarea:not([disabled])",
    ].join(",")));
    const lastControl = focusable[focusable.length - 1]!;
    lastControl.focus();
    await user.tab();
    expect(document.activeElement).toBe(closeButton);
    await user.tab({ shift: true });
    expect(document.activeElement).toBe(lastControl);

    await user.keyboard("{Escape}");
    await waitFor(() => {
      expect(within(container).queryByRole("dialog", { name: "Print preview" })).toBeNull();
      expect(document.activeElement).toBe(within(container).getByTestId("grid-root"));
    });

    fireEvent.keyDown(document, { key: "p", ctrlKey: true });
    const reopened = within(container).getByRole("dialog", { name: "Print preview" });
    await waitFor(() => {
      expect(document.activeElement).toBe(
        within(reopened).getByRole("button", { name: "Close print preview" }),
      );
    });
  });

  it("keeps print preview usable without treating frozen panes as repeating titles", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);

    act(() => {
      setCellInput(0, 0, "Frozen header");
      setCellInput(1, 1, "Printable body");
      setSelection({ row: 1, col: 1 }, { row: 1, col: 1 });
      dispatchToolbarFreezePaneCommand({ kind: "freezePanesAtActiveCell" });
    });

    const { engine, session } = getSpreadsheetRuntime();
    expect(engine.getState().sheets[session.getState().activeSheetId]).toMatchObject({
      frozenRows: 1,
      frozenColumns: 1,
    });

    fireEvent.keyDown(document, { key: "p", ctrlKey: true });
    const dialog = within(container).getByRole("dialog", { name: "Print preview" });
    expect(within(dialog).getAllByText("Frozen header")).toHaveLength(1);
    expect(within(dialog).getAllByText("Printable body")).toHaveLength(1);
    expect(within(dialog).getByTestId("repeat-title-rows-reference").textContent).toBe("None");
    expect(within(dialog).getByTestId("repeat-title-columns-reference").textContent).toBe("None");

    await user.keyboard("{Escape}");
    await waitFor(() => {
      expect(within(container).queryByRole("dialog", { name: "Print preview" })).toBeNull();
    });
  });

  it("shares print-area commands between the File menu and session", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    act(() => {
      getSpreadsheetRuntime().session.selection.setRange(
        { row: 1, col: 1 },
        { row: 3, col: 2 },
      );
    });

    let printAreaMenu = openPageSetupSubmenu(container, "Print area");
    const setPrintArea = within(printAreaMenu).getByRole("menuitem", { name: "Set print area" });
    expect(setPrintArea.getAttribute("data-command-id")).toBe("set-print-area-from-selection");
    await user.click(setPrintArea);
    const { engine, session } = getSpreadsheetRuntime();
    expect(engine.getWorksheetPrintSettings(session.getState().activeSheetId)?.printArea).toEqual([
      { start: { row: 1, col: 1 }, end: { row: 3, col: 2 } },
    ]);

    printAreaMenu = openPageSetupSubmenu(container, "Print area");
    await user.click(within(printAreaMenu).getByRole("menuitem", { name: "Clear print area" }));
    expect(engine.getWorksheetPrintSettings(session.getState().activeSheetId)?.printArea).toBeUndefined();
  });

  it("shares manual page-break commands between the File menu and session", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    act(() => {
      getSpreadsheetRuntime().session.selection.setRange(
        { row: 2, col: 2 },
        { row: 2, col: 2 },
      );
    });

    let pageBreakMenu = openPageSetupSubmenu(container, "Page breaks");
    const insertRowBreak = within(pageBreakMenu).getByRole("menuitem", {
      name: "Insert row break",
    });
    expect(insertRowBreak.getAttribute("data-command-id")).toBe("add-row-page-break");
    await user.click(insertRowBreak);

    pageBreakMenu = openPageSetupSubmenu(container, "Page breaks");
    const insertColumnBreak = within(pageBreakMenu).getByRole("menuitem", {
      name: "Insert column break",
    });
    expect(insertColumnBreak.getAttribute("data-command-id")).toBe("add-column-page-break");
    await user.click(insertColumnBreak);
    const { engine, session } = getSpreadsheetRuntime();
    expect(engine.getWorksheetPrintSettings(session.getState().activeSheetId)).toMatchObject({
      manualRowBreaks: [2],
      manualColumnBreaks: [2],
    });

    pageBreakMenu = openPageSetupSubmenu(container, "Page breaks");
    const clearPageBreaks = within(pageBreakMenu).getByRole("menuitem", {
      name: "Clear page breaks",
    });
    expect(clearPageBreaks.getAttribute("data-command-id")).toBe("clear-page-breaks");
    await user.click(clearPageBreaks);
    expect(engine.getWorksheetPrintSettings(session.getState().activeSheetId)?.manualRowBreaks)
      .toBeUndefined();
    expect(engine.getWorksheetPrintSettings(session.getState().activeSheetId)?.manualColumnBreaks)
      .toBeUndefined();
  });

  it("shares repeating-title commands between the File menu and session", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    act(() => {
      getSpreadsheetRuntime().session.selection.setRange(
        { row: 0, col: 0 },
        { row: 1, col: 2 },
      );
    });

    let titlesMenu = openPageSetupSubmenu(container, "Repeating titles");
    const setRows = within(titlesMenu).getByRole("menuitem", {
      name: "Use selected rows",
    });
    expect(setRows.getAttribute("data-command-id")).toBe("set-repeat-title-rows");
    await user.click(setRows);

    titlesMenu = openPageSetupSubmenu(container, "Repeating titles");
    const setColumns = within(titlesMenu).getByRole("menuitem", {
      name: "Use selected columns",
    });
    expect(setColumns.getAttribute("data-command-id")).toBe("set-repeat-title-columns");
    await user.click(setColumns);
    const { engine, session } = getSpreadsheetRuntime();
    expect(engine.getWorksheetPrintSettings(session.getState().activeSheetId)).toMatchObject({
      repeatRows: { start: 0, end: 1 },
      repeatColumns: { start: 0, end: 2 },
    });

    titlesMenu = openPageSetupSubmenu(container, "Repeating titles");
    const clearTitles = within(titlesMenu).getByRole("menuitem", {
      name: "Clear repeating titles",
    });
    expect(clearTitles.getAttribute("data-command-id")).toBe("clear-repeat-titles");
    await user.click(clearTitles);
    expect(engine.getWorksheetPrintSettings(session.getState().activeSheetId)?.repeatRows)
      .toBeUndefined();
    expect(engine.getWorksheetPrintSettings(session.getState().activeSheetId)?.repeatColumns)
      .toBeUndefined();
  });

  it("shares the clear header/footer command between the File menu and session", async () => {
    const user = userEvent.setup();
    const { container } = render(<Spreadsheet />);
    act(() => {
      getSpreadsheetRuntime().session.printing.dispatch({
        kind: "setHeaderFooterField",
        location: "footer",
        alignment: "center",
        field: { kind: "page-number" },
      });
    });

    const headerFooterMenu = openPageSetupSubmenu(container, "Headers and footers");
    const clear = within(headerFooterMenu).getByRole("menuitem", {
      name: "Clear headers and footers",
    });
    expect(clear.getAttribute("data-command-id")).toBe("clear-headers-footers");
    await user.click(clear);
    const { engine, session } = getSpreadsheetRuntime();
    expect(engine.getWorksheetPrintSettings(session.getState().activeSheetId)?.headerFooter)
      .toBeUndefined();
  });

  it("authors, edits, localizes, and safely activates hyperlinks from shared UI entry points", async () => {
    const user = userEvent.setup();
    const openWindow = vi.spyOn(window, "open").mockReturnValue(null);
    const { container } = render(<Spreadsheet />);

    await user.click(within(container).getByRole("menuitem", { name: "Insert" }));
    const insertMenu = within(container).getByRole("menu", { name: "Insert" });
    const insertLink = within(insertMenu).getByRole("menuitem", { name: /^Link/ });
    expect(insertLink.getAttribute("data-command-id")).toBe("insert-hyperlink");
    await user.click(insertLink);
    const dialog = await within(document.body).findByTestId("hyperlink-dialog");
    expect(within(dialog).getByRole("heading", { name: "Insert link" })).toBeTruthy();
    await user.type(within(dialog).getByTestId("hyperlink-display-text"), "Docs");
    await user.type(within(dialog).getByTestId("hyperlink-target"), "example.com/guide");
    await user.type(within(dialog).getByTestId("hyperlink-tooltip"), "Open guide");
    await user.click(within(dialog).getByTestId("hyperlink-save"));

    const { engine, session } = getSpreadsheetRuntime();
    const sheetId = session.getState().activeSheetId;
    expect(engine.getCellData(sheetId, 0, 0)).toMatchObject({
      input: "Docs",
      hyperlink: {
        kind: "external",
        target: "https://example.com/guide",
        display: "Docs",
        tooltip: "Open guide",
      },
    });

    fireEvent.keyDown(document, { key: "k", ctrlKey: true });
    const shortcutDialog = await within(document.body).findByTestId("hyperlink-dialog");
    expect(within(shortcutDialog).getByRole("heading", { name: "Edit link" })).toBeTruthy();
    fireEvent.keyDown(document, { key: "Escape" });

    fireEvent.keyDown(document, { key: "/", altKey: true });
    const finder = within(document.body).getByRole("dialog", { name: "Command finder" });
    await user.type(within(finder).getByTestId("command-finder-input"), "open link");
    const openLinkCommand = within(finder).getByRole("option", { name: /Open link/ });
    expect(openLinkCommand.getAttribute("data-command-id")).toBe("activate-hyperlink");
    fireEvent.keyDown(within(finder).getByTestId("command-finder-input"), { key: "Escape" });

    rightClickCell(container, 0, 0);
    const contextMenu = within(document.body).getByTestId("grid-context-menu");
    await user.click(within(contextMenu).getByTestId("grid-context-menu-activate-hyperlink"));
    expect(openWindow).toHaveBeenCalledWith(
      "https://example.com/guide",
      "_blank",
      "noopener,noreferrer",
    );

    act(() => setDisplayLanguage("fr"));
    fireEvent.keyDown(document, { key: "k", ctrlKey: true });
    const frenchDialog = await within(document.body).findByTestId("hyperlink-dialog");
    expect(within(frenchDialog).getByRole("heading", { name: "Modifier le lien" })).toBeTruthy();
    await user.selectOptions(within(frenchDialog).getByTestId("hyperlink-target-kind"), "email");
    await user.clear(within(frenchDialog).getByTestId("hyperlink-display-text"));
    await user.type(within(frenchDialog).getByTestId("hyperlink-display-text"), "Assistance");
    await user.type(within(frenchDialog).getByTestId("hyperlink-target"), "help@example.com");
    await user.click(within(frenchDialog).getByTestId("hyperlink-save"));
    expect(engine.getCellData(sheetId, 0, 0)).toMatchObject({
      input: "Assistance",
      hyperlink: { kind: "external", target: "mailto:help@example.com" },
    });
  });
});

// @vitest-environment jsdom

import { act, cleanup, fireEvent, render, within } from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { resetSpreadsheetStore } from "../../store/spreadsheet-store";
import { getSpreadsheetRuntime } from "../../store/spreadsheet-runtime";
import { PrintPreview } from "../PrintPreview";

describe("print preview", () => {
  beforeEach(() => {
    resetSpreadsheetStore({ persistence: null, rows: 50, cols: 20, displayLanguage: "en" });
    const { engine, session } = getSpreadsheetRuntime();
    const sheetId = session.getState().activeSheetId;
    engine.setCellInput(sheetId, 0, 0, "Revenue");
    engine.setCellInput(sheetId, 1, 0, "100");
    engine.setCellInput(sheetId, 1, 1, "200");
  });

  afterEach(() => {
    cleanup();
    vi.restoreAllMocks();
  });

  it("renders renderer-owned pages and updates durable page setup", async () => {
    const user = userEvent.setup();
    const { container } = render(<PrintPreview onClose={() => {}} />);

    expect(within(container).getByRole("dialog", { name: "Print preview" })).toBeTruthy();
    expect(within(container).getAllByTestId("print-preview-page")).toHaveLength(1);
    expect(within(container).getByText("Revenue")).toBeTruthy();

    await user.selectOptions(within(container).getByTestId("print-orientation"), "landscape");
    await user.click(within(container).getByTestId("print-gridlines"));
    await user.click(within(container).getByTestId("print-headings"));

    const { engine, session } = getSpreadsheetRuntime();
    expect(engine.getWorksheetPrintSettings(session.getState().activeSheetId)).toMatchObject({
      orientation: "landscape",
      printGridlines: true,
      printHeadings: true,
    });
  });

  it("switches print scope and hands prepared pages to browser printing", async () => {
    const print = vi.spyOn(window, "print").mockImplementation(() => {});
    const user = userEvent.setup();
    const { container } = render(<PrintPreview onClose={() => {}} />);

    act(() => {
      getSpreadsheetRuntime().session.selection.setRange(
        { row: 1, col: 0 },
        { row: 1, col: 1 },
      );
    });
    await user.selectOptions(within(container).getByTestId("print-scope"), "selection");
    expect(getSpreadsheetRuntime().session.getState().printScope).toBe("selection");
    expect(within(container).queryByText("Revenue")).toBeNull();

    fireEvent.click(within(container).getByTestId("print-browser-button"));
    expect(print).toHaveBeenCalledOnce();
  });

  it("sets and clears the active-sheet print area from the current selection", async () => {
    act(() => {
      getSpreadsheetRuntime().session.selection.setRange(
        { row: 1, col: 0 },
        { row: 1, col: 1 },
      );
    });
    const user = userEvent.setup();
    const { container } = render(<PrintPreview onClose={() => {}} />);

    await user.click(within(container).getByTestId("print-area-set"));
    expect(within(container).getByTestId("print-area-reference").textContent).toBe("A2:B2");
    expect(within(container).queryByText("Revenue")).toBeNull();
    expect(getSpreadsheetRuntime().engine.getWorksheetPrintSettings(
      getSpreadsheetRuntime().session.getState().activeSheetId,
    )?.printArea).toEqual([
      { start: { row: 1, col: 0 }, end: { row: 1, col: 1 } },
    ]);

    await user.click(within(container).getByTestId("print-area-clear"));
    expect(within(container).getByTestId("print-area-reference").textContent).toBe(
      "Automatic (used cells)",
    );
    expect(within(container).getByText("Revenue")).toBeTruthy();
  });

  it("inserts, moves, previews, and clears manual page breaks", async () => {
    act(() => {
      getSpreadsheetRuntime().session.selection.setRange(
        { row: 1, col: 1 },
        { row: 1, col: 1 },
      );
    });
    const user = userEvent.setup();
    const { container } = render(<PrintPreview onClose={() => {}} />);

    await user.click(within(container).getByTestId("manual-row-break-insert"));
    await user.click(within(container).getByTestId("manual-column-break-insert"));
    const { engine, session } = getSpreadsheetRuntime();
    expect(engine.getWorksheetPrintSettings(session.getState().activeSheetId)).toMatchObject({
      manualRowBreaks: [1],
      manualColumnBreaks: [1],
    });
    expect(within(container).getAllByTestId("print-preview-page")).toHaveLength(4);
    expect(within(container).getAllByTestId("manual-page-break-indicator")).toHaveLength(4);

    const rowPosition = within(container).getByTestId("manual-row-break-position-1");
    await user.clear(rowPosition);
    await user.type(rowPosition, "3");
    await user.click(within(container).getByTestId("manual-row-break-move-1"));
    expect(engine.getWorksheetPrintSettings(session.getState().activeSheetId)?.manualRowBreaks)
      .toEqual([2]);
    expect(within(container).getByText("Before row 3")).toBeTruthy();

    await user.click(within(container).getByTestId("manual-page-breaks-clear"));
    expect(engine.getWorksheetPrintSettings(session.getState().activeSheetId)?.manualRowBreaks)
      .toBeUndefined();
    expect(engine.getWorksheetPrintSettings(session.getState().activeSheetId)?.manualColumnBreaks)
      .toBeUndefined();
    expect(within(container).getAllByTestId("print-preview-page")).toHaveLength(1);
  });

  it("sets and clears repeating title rows and columns from the current selection", async () => {
    act(() => {
      getSpreadsheetRuntime().session.selection.setRange(
        { row: 0, col: 0 },
        { row: 1, col: 1 },
      );
    });
    const user = userEvent.setup();
    const { container } = render(<PrintPreview onClose={() => {}} />);

    await user.click(within(container).getByTestId("repeat-title-rows-set"));
    await user.click(within(container).getByTestId("repeat-title-columns-set"));
    expect(within(container).getByTestId("repeat-title-rows-reference").textContent).toBe("1:2");
    expect(within(container).getByTestId("repeat-title-columns-reference").textContent).toBe("A:B");
    const { engine, session } = getSpreadsheetRuntime();
    expect(engine.getWorksheetPrintSettings(session.getState().activeSheetId)).toMatchObject({
      repeatRows: { start: 0, end: 1 },
      repeatColumns: { start: 0, end: 1 },
    });

    await user.click(within(container).getByTestId("repeat-titles-clear"));
    expect(engine.getWorksheetPrintSettings(session.getState().activeSheetId)?.repeatRows)
      .toBeUndefined();
    expect(engine.getWorksheetPrintSettings(session.getState().activeSheetId)?.repeatColumns)
      .toBeUndefined();
    expect(within(container).getByTestId("repeat-title-rows-reference").textContent).toBe("None");
    expect(within(container).getByTestId("repeat-title-columns-reference").textContent).toBe("None");
  });

  it("edits, previews, and clears header and footer fields", async () => {
    const user = userEvent.setup();
    const { container } = render(<PrintPreview onClose={() => {}} />);

    await user.selectOptions(
      within(container).getByTestId("header-left-field-kind"),
      "text",
    );
    const customText = within(container).getByTestId("header-left-custom-text");
    await user.type(customText, "Quarterly report");
    await user.tab();
    await user.selectOptions(
      within(container).getByTestId("footer-center-field-kind"),
      "page-number",
    );

    expect(within(container).getByTestId("print-header-left").textContent).toBe(
      "Quarterly report",
    );
    expect(within(container).getByTestId("print-footer-center").textContent).toBe("1");
    const { engine, session } = getSpreadsheetRuntime();
    expect(engine.getWorksheetPrintSettings(session.getState().activeSheetId)?.headerFooter)
      .toEqual({
        header: { left: { kind: "text", text: "Quarterly report" } },
        footer: { center: { kind: "page-number" } },
      });

    await user.click(within(container).getByTestId("header-footer-clear"));
    expect(engine.getWorksheetPrintSettings(session.getState().activeSheetId)?.headerFooter)
      .toBeUndefined();
    expect(within(container).queryByTestId("print-header-left")).toBeNull();
    expect(within(container).queryByTestId("print-footer-center")).toBeNull();
  });
});

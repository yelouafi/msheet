// @vitest-environment jsdom

import { act, cleanup, fireEvent, render, within } from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { createPivotRangeSource } from "@msheet/workbook";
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

  it("renders merged cells, explicit borders, and resolved conditional formatting", () => {
    const { session } = getSpreadsheetRuntime();
    act(() => {
      session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 1 });
      session.toolbar.mergeSelection();
      session.toolbar.applyBorderPreset("outer");
      session.selection.setRange({ row: 1, col: 1 }, { row: 1, col: 1 });
      session.conditionalFormats.addGreaterThanRule(150, {
        bgColor: "#fef3c7",
        textColor: "#92400e",
        bold: true,
      });
    });

    const { container } = render(<PrintPreview onClose={() => {}} />);
    const preview = within(container);
    const mergedCell = preview.getByText("Revenue");
    const conditionallyFormattedCell = preview.getByText("200");
    const mergedCellModel = mergedCell.closest('[data-testid="print-cell"]');
    const conditionallyFormattedCellModel = conditionallyFormattedCell.closest(
      '[data-testid="print-cell"]',
    );
    const conditionallyFormattedText = within(
      conditionallyFormattedCellModel as HTMLElement,
    ).getByTestId("print-cell-text");

    expect(mergedCellModel?.getAttribute("data-merged")).toBe("true");
    expect(preview.getAllByTestId("print-border").length).toBeGreaterThan(0);
    expect(conditionallyFormattedCellModel?.getAttribute("style")).toContain(
      "background-color: rgb(254, 243, 199)",
    );
    expect(conditionallyFormattedText.getAttribute("style")).toContain(
      "color: rgb(146, 64, 14)",
    );
    expect(conditionallyFormattedText.getAttribute("style")).toContain("font-weight: bold");
  });

  it("renders renderer-owned positive and negative data bars with axes", () => {
    const { engine, session } = getSpreadsheetRuntime();
    const sheetId = session.getState().activeSheetId;
    act(() => {
      engine.setCellInput(sheetId, 1, 0, "-100");
      engine.setCellInput(sheetId, 1, 1, "200");
      session.selection.setRange({ row: 1, col: 0 }, { row: 1, col: 1 });
      session.conditionalFormats.addRule({
        type: "dataBar",
        color: "#2563eb",
        negativeColor: "#dc2626",
        axisColor: "#111827",
        showValue: false,
      }, {});
    });

    const { container } = render(<PrintPreview onClose={() => {}} />);
    const preview = within(container);
    const bars = preview.getAllByTestId("print-data-bar");
    const axes = preview.getAllByTestId("print-data-bar-axis");

    expect(bars).toHaveLength(2);
    expect(axes).toHaveLength(2);
    expect(bars.map((bar) => bar.getAttribute("data-direction")).sort()).toEqual([
      "negative",
      "positive",
    ]);
    expect(bars.find((bar) => bar.getAttribute("data-direction") === "positive")?.style
      .backgroundColor).toBe("rgb(37, 99, 235)");
    expect(bars.find((bar) => bar.getAttribute("data-direction") === "negative")?.style
      .backgroundColor).toBe("rgb(220, 38, 38)");
    expect(preview.queryByText("-100")).toBeNull();
    expect(preview.queryByText("200")).toBeNull();
  });

  it("renders renderer-owned conditional-format icons and hides icon-only values", () => {
    const { engine, session } = getSpreadsheetRuntime();
    const sheetId = session.getState().activeSheetId;
    act(() => {
      engine.setCellInput(sheetId, 1, 0, "10");
      engine.setCellInput(sheetId, 1, 1, "90");
      session.selection.setRange({ row: 1, col: 0 }, { row: 1, col: 1 });
      session.conditionalFormats.addRule({
        type: "iconSet",
        iconSet: "3TrafficLights2",
        thresholds: [
          { type: "number", value: 33 },
          { type: "number", value: 67 },
        ],
        showValue: false,
      }, {});
    });

    const { container } = render(<PrintPreview onClose={() => {}} />);
    const preview = within(container);
    const icons = preview.getAllByTestId("print-icon-set");

    expect(icons).toHaveLength(2);
    expect(icons.map((icon) => icon.getAttribute("data-icon-kind")))
      .toEqual(["trafficLight", "trafficLight"]);
    expect(preview.queryByText("10")).toBeNull();
    expect(preview.queryByText("90")).toBeNull();
  });

  it("renders table presentation and explicit overflow, clip, and wrap lanes", () => {
    const { engine, session } = getSpreadsheetRuntime();
    const sheetId = session.getState().activeSheetId;
    act(() => {
      engine.setCellInput(sheetId, 0, 1, "Amount");
      session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 1 });
      session.tables.createFromSelection({ name: "PrintTable" });
      engine.setCellInput(sheetId, 3, 0, "A long value that overflows");
      engine.setCellInput(sheetId, 3, 3, "Blocker");
      engine.setCellInput(sheetId, 4, 0, "A long clipped value");
      engine.setCellInput(sheetId, 5, 0, "A long wrapped value");
      session.selection.setRange({ row: 4, col: 0 }, { row: 4, col: 0 });
      session.toolbar.formatSelectedCells({ wrapStyle: "clip" });
      session.selection.setRange({ row: 5, col: 0 }, { row: 5, col: 0 });
      session.toolbar.formatSelectedCells({ wrapStyle: "wrap" });
    });

    const { container } = render(<PrintPreview onClose={() => {}} />);
    const preview = within(container);
    const tableHeader = preview.getByText("Revenue").closest('[data-testid="print-cell"]');
    const overflowCell = preview.getByText("A long value that overflows")
      .closest('[data-testid="print-cell"]')!;
    const overflowClip = within(overflowCell as HTMLElement).getByTestId("print-cell-text-clip");
    const clippedCell = preview.getByText("A long clipped value")
      .closest('[data-testid="print-cell"]')!;
    const wrappedCell = preview.getByText("A long wrapped value")
      .closest('[data-testid="print-cell"]')!;

    expect(tableHeader?.getAttribute("data-structured-style")).toBe("table");
    expect(tableHeader?.getAttribute("style")).toContain("background-color: rgb(31, 95, 122)");
    expect(Number.parseFloat(overflowClip.style.width)).toBeGreaterThan(
      Number.parseFloat((overflowCell as HTMLElement).style.width),
    );
    expect(clippedCell.getAttribute("data-wrap-style")).toBe("clip");
    expect(wrappedCell.getAttribute("data-wrap-style")).toBe("wrap");
  });

  it("prints generated PivotTable cells with their semantic palette", () => {
    const { engine, session } = getSpreadsheetRuntime();
    const sheetId = session.getState().activeSheetId;
    const sourceRows = [
      ["Region", "Units", "Sales"],
      ["East", "2", "20"],
      ["West", "3", "30"],
    ];
    act(() => {
      sourceRows.forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => {
          engine.setCellInput(sheetId, rowIndex, colIndex, value);
        });
      });
      session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 2 });
      const created = session.pivotTables.dispatchCreateCommand({
        kind: "createPivotTableFromSelection",
        destination: { kind: "newSheet" },
        initialFieldPlacement: "automatic",
      });
      if (!created.ok) throw new Error("Expected PivotTable creation to succeed");
    });

    const { container } = render(<PrintPreview onClose={() => {}} />);
    const pivotHeader = within(container).getByText("Sum of Units")
      .closest('[data-testid="print-cell"]');

    expect(within(container).getByText("East")).toBeTruthy();
    expect(pivotHeader?.getAttribute("data-structured-style")).toBe("pivot-table");
    expect(pivotHeader?.getAttribute("style")).toContain("background-color: rgb(217, 234, 211)");
  });

  it("prints charts and surfaces warning placeholders for unsupported slicers", () => {
    const { engine, session } = getSpreadsheetRuntime();
    const sheetId = session.getState().activeSheetId;
    let chartId = "";
    act(() => {
      [
        ["X", "Y", "Size"],
        ["1", "100", "25"],
        ["2", "200", "100"],
      ].forEach((row, rowIndex) => row.forEach((value, colIndex) => {
        engine.setCellInput(sheetId, rowIndex, colIndex, value);
      }));
      session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 1 });
      const chart = session.sheetObjects.createChartFromSelection({
        cell: { row: 4, col: 0 },
        width: 300,
        height: 180,
      });
      if (!chart) throw new Error("Expected chart creation to succeed");
      chartId = chart.id;
      if (!session.sheetObjects.setChartType(chart.id, "bubble")) {
        throw new Error("Expected Bubble chart type update to succeed");
      }
      if (!session.sheetObjects.setChartSeriesRange(chart.id, 0, "xValues", {
        sheetId,
        range: { start: { row: 1, col: 0 }, end: { row: 2, col: 0 } },
      })) throw new Error("Expected Bubble X range update to succeed");
      if (!session.sheetObjects.setChartSeriesRange(chart.id, 0, "bubbleSizes", {
        sheetId,
        range: { start: { row: 1, col: 2 }, end: { row: 2, col: 2 } },
      })) throw new Error("Expected Bubble size range update to succeed");

      const sourceId = "print-slicer-source";
      engine.addPivotSource(createPivotRangeSource({
        id: sourceId,
        sheetId,
        range: {
          start: { row: 0, col: 0 },
          end: { row: 2, col: 1 },
        },
      }));
      const pivot = engine.createPivotTable({
        sourceId,
        sheetId,
        anchor: { row: 12, col: 0 },
        definition: {
          rowFieldIds: [`${sourceId}:field:1`],
          columnFieldIds: [],
          filters: [],
          measures: [{
            id: "sales-sum",
            sourceFieldId: `${sourceId}:field:2`,
            caption: "Sum of Sales",
            summarizeBy: "sum",
          }],
        },
      });
      if (!pivot.ok) throw new Error("Expected PivotTable creation to succeed");
      const slicer = engine.createPivotSlicerSheetObject(sheetId, {
        anchor: { cell: { row: 8, col: 3 }, width: 180, height: 120 },
        fieldId: `${sourceId}:field:1`,
        pivotTableId: pivot.pivotTable.id,
      });
      if (!slicer) throw new Error("Expected slicer creation to succeed");
    });

    const { container } = render(<PrintPreview onClose={() => {}} />);
    const preview = within(container);
    const chartObject = container.querySelector(
      `[data-testid="print-sheet-object"][data-object-id="${chartId}"]`,
    );

    expect(chartObject?.getAttribute("data-object-kind")).toBe("chart");
    expect(preview.getByTestId(`chart-render-${chartId}`).getAttribute("data-chart-kind"))
      .toBe("bubble");
    expect(preview.getAllByTestId(new RegExp(`chart-bubble-point-${chartId}-0-`)))
      .toHaveLength(2);
    expect(preview.getAllByTestId("print-unsupported-object")).toHaveLength(1);
    expect(preview.getByTestId("print-warnings")).toBeTruthy();
    expect(preview.getAllByTestId("print-warning").some((warning) => (
      warning.getAttribute("data-warning-kind") === "unsupported-sheet-object"
    ))).toBe(true);
  });

  it("renders embedded worksheet images without an unsupported-object warning", () => {
    const state = getSpreadsheetRuntime().engine.createPersistedState();
    const sheetId = state.sheetOrder[0]!;
    state.sheetObjects = {
      "image-1": {
        id: "image-1",
        kind: "image",
        name: "Logo",
        sheetId,
        anchor: {
          cell: { row: 1, col: 1 },
          offsetX: 0,
          offsetY: 0,
          width: 120,
          height: 80,
        },
        zIndex: 1,
        image: {
          contentType: "image/png",
          data: "iVBORw0KGgo=",
          description: "Company logo",
        },
      },
    };
    resetSpreadsheetStore({
      persistence: { load: () => state, save: () => undefined },
      rows: 50,
      cols: 20,
      displayLanguage: "en",
    });

    const { container } = render(<PrintPreview onClose={() => {}} />);
    const imageObject = container.querySelector(
      '[data-testid="print-sheet-object"][data-object-id="image-1"]',
    );
    const image = within(container).getByRole("img", { name: "Company logo" });

    expect(imageObject?.getAttribute("data-object-kind")).toBe("image");
    expect(image.getAttribute("src")).toBe("data:image/png;base64,iVBORw0KGgo=");
    expect(within(container).queryByTestId("print-unsupported-object")).toBeNull();
  });
});

// @vitest-environment jsdom

import { act, cleanup, fireEvent, render, within } from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
vi.mock("../../store/spreadsheet-store", () => {throw Error("Print preview must not load the legacy store.");});
import {createWorkbookSession, createWorkbookPivotInsertion, type WorkbookSession} from "@msheet/session/runtime";
import type {WorkbookCommand} from "@msheet/workbook-runtime";
import {WorkbookPrintPreview} from "../WorkbookPrintPreview";

describe("print preview", () => {
  let session: WorkbookSession;
  const sheetId = "sheet-1";
  const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
  const select = (start: {row: number; col: number}, end: {row: number; col: number}) =>
    session.select(session.snapshot().activeSheetId, {activeCell: start, ranges: [{start, end}]});
  const settings = () => session.snapshot().workbook.sheet(session.snapshot().activeSheetId).printSettings;
  async function execute(command: WorkbookCommand) {
    const result = await session.execute(command);
    expect(result.status).toBe("committed");
  }
  const write = (rows: string[][]) => execute({kind: "cells.write", sheetId,
    writes: rows.flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
  beforeEach(async () => {
    session = createWorkbookSession({rows: 50, cols: 20}, error => {throw error;});
    await execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "Revenue"}, {row: 1, col: 0, input: "100"}, {row: 1, col: 1, input: "200"},
    ]});
  });

  afterEach(() => {
    cleanup();
    session.dispose();
    vi.restoreAllMocks();
  });

  it("renders a right-aligned indent box inset from the right edge", async () => {
    await execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {align: "right", indent: 2, wrapStyle: "wrap"}}]});
    const {container} = render(<WorkbookPrintPreview measureTextWidthPx={(text, font) => text.length * font.sizePt} session={session} displayLanguage="en" onClose={() => {}} />);
    const boxes = container.querySelectorAll<HTMLElement>('[data-testid="print-cell-text-clip"][data-row="0"][data-col="0"] [data-testid="print-cell-text"]');
    expect(boxes).toHaveLength(1);
    expect(boxes[0].style.left).toBe("0mm");
    expect(parseFloat(boxes[0].style.width)).toBeCloseTo(20.108333, 6);
    expect(boxes[0].style.textAlign).toBe("right");
    expect(parseFloat(boxes[0].style.paddingRight)).toBeCloseTo(1.058333, 6);
  });

  it("renders renderer-owned pages and updates durable page setup", async () => {
    const user = userEvent.setup();
    const { container } = render(<WorkbookPrintPreview measureTextWidthPx={(text, font) => text.length * font.sizePt} session={session} displayLanguage="en" onClose={() => {}} />);

    expect(within(container).getByRole("dialog", { name: "Print preview" })).toBeTruthy();
    expect(within(container).getAllByTestId("print-preview-page")).toHaveLength(1);
    expect(within(container).getByText("Revenue")).toBeTruthy();

    await user.selectOptions(within(container).getByTestId("print-orientation"), "landscape");
    await user.click(within(container).getByTestId("print-gridlines"));
    await user.click(within(container).getByTestId("print-headings"));

    expect(settings()).toMatchObject({
      orientation: "landscape",
      printGridlines: true,
      printHeadings: true,
    });
  });

  it("switches print scope and hands prepared pages to browser printing", async () => {
    const print = vi.spyOn(window, "print").mockImplementation(() => {});
    const user = userEvent.setup();
    const { container } = render(<WorkbookPrintPreview measureTextWidthPx={(text, font) => text.length * font.sizePt} session={session} displayLanguage="en" onClose={() => {}} />);

    act(() => {
      select(
        { row: 1, col: 0 },
        { row: 1, col: 1 },
      );
    });
    await user.selectOptions(within(container).getByTestId("print-scope"), "selection");
    expect(session.snapshot().printScope).toBe("selection");
    expect(within(container).queryByText("Revenue")).toBeNull();

    fireEvent.click(within(container).getByTestId("print-browser-button"));
    expect(print).toHaveBeenCalledOnce();
  });

  it("sets and clears the active-sheet print area from the current selection", async () => {
    act(() => {
      select(
        { row: 1, col: 0 },
        { row: 1, col: 1 },
      );
    });
    const user = userEvent.setup();
    const { container } = render(<WorkbookPrintPreview measureTextWidthPx={(text, font) => text.length * font.sizePt} session={session} displayLanguage="en" onClose={() => {}} />);

    await user.click(within(container).getByTestId("print-area-set"));
    expect(within(container).getByTestId("print-area-reference").textContent).toBe("A2:B2");
    expect(within(container).queryByText("Revenue")).toBeNull();
    expect(settings()?.printArea).toEqual([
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
      select(
        { row: 1, col: 1 },
        { row: 1, col: 1 },
      );
    });
    const user = userEvent.setup();
    const { container } = render(<WorkbookPrintPreview measureTextWidthPx={(text, font) => text.length * font.sizePt} session={session} displayLanguage="en" onClose={() => {}} />);

    await user.click(within(container).getByTestId("manual-row-break-insert"));
    await user.click(within(container).getByTestId("manual-column-break-insert"));
    expect(settings()).toMatchObject({
      manualRowBreaks: [1],
      manualColumnBreaks: [1],
    });
    expect(within(container).getAllByTestId("print-preview-page")).toHaveLength(4);
    expect(within(container).getAllByTestId("manual-page-break-indicator")).toHaveLength(4);

    const rowPosition = within(container).getByTestId("manual-row-break-position-1");
    await user.clear(rowPosition);
    await user.type(rowPosition, "3");
    await user.click(within(container).getByTestId("manual-row-break-move-1"));
    expect(settings()?.manualRowBreaks)
      .toEqual([2]);
    expect(within(container).getByText("Before row 3")).toBeTruthy();

    await user.click(within(container).getByTestId("manual-page-breaks-clear"));
    expect(settings()?.manualRowBreaks)
      .toBeUndefined();
    expect(settings()?.manualColumnBreaks)
      .toBeUndefined();
    expect(within(container).getAllByTestId("print-preview-page")).toHaveLength(1);
  });

  it("sets and clears repeating title rows and columns from the current selection", async () => {
    act(() => {
      select(
        { row: 0, col: 0 },
        { row: 1, col: 1 },
      );
    });
    const user = userEvent.setup();
    const { container } = render(<WorkbookPrintPreview measureTextWidthPx={(text, font) => text.length * font.sizePt} session={session} displayLanguage="en" onClose={() => {}} />);

    await user.click(within(container).getByTestId("repeat-title-rows-set"));
    await user.click(within(container).getByTestId("repeat-title-columns-set"));
    expect(within(container).getByTestId("repeat-title-rows-reference").textContent).toBe("1:2");
    expect(within(container).getByTestId("repeat-title-columns-reference").textContent).toBe("A:B");
    expect(settings()).toMatchObject({
      repeatRows: { start: 0, end: 1 },
      repeatColumns: { start: 0, end: 1 },
    });

    await user.click(within(container).getByTestId("repeat-titles-clear"));
    expect(settings()?.repeatRows)
      .toBeUndefined();
    expect(settings()?.repeatColumns)
      .toBeUndefined();
    expect(within(container).getByTestId("repeat-title-rows-reference").textContent).toBe("None");
    expect(within(container).getByTestId("repeat-title-columns-reference").textContent).toBe("None");
  });

  it("edits, previews, and clears header and footer fields", async () => {
    const user = userEvent.setup();
    const { container } = render(<WorkbookPrintPreview measureTextWidthPx={(text, font) => text.length * font.sizePt} session={session} displayLanguage="en" onClose={() => {}} />);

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
    expect(settings()?.headerFooter)
      .toEqual({
        header: { left: { kind: "text", text: "Quarterly report" } },
        footer: { center: { kind: "page-number" } },
      });

    await user.click(within(container).getByTestId("header-footer-clear"));
    expect(settings()?.headerFooter)
      .toBeUndefined();
    expect(within(container).queryByTestId("print-header-left")).toBeNull();
    expect(within(container).queryByTestId("print-footer-center")).toBeNull();
  });

  it("renders merged cells, explicit borders, and resolved conditional formatting", async () => {
    await execute({kind: "cells.merge", sheetId, range: range(0, 0, 0, 1), mode: "all", coveredContent: "discard"});
    await execute({kind: "cells.borders", sheetId, writes: [
      {row: 0, col: 0, side: "left", style: {color: "#000000"}},
      {row: 0, col: 1, side: "right", style: {color: "#000000"}},
      ...[0, 1].flatMap(col => (["top", "bottom"] as const).map(side => ({row: 0, col, side, style: {color: "#000000"}}))),
    ]});
    await execute({kind: "conditionalFormat.create", sheetId, definition: {ranges: [range(1, 1)],
      condition: {type: "cellValue", operator: "greaterThan", value: 150},
      format: {bgColor: "#fef3c7", textColor: "#92400e", bold: true}}});

    const { container } = render(<WorkbookPrintPreview measureTextWidthPx={(text, font) => text.length * font.sizePt} session={session} displayLanguage="en" onClose={() => {}} />);
    const preview = within(container);
    const mergedCell = preview.getByText("Revenue");
    const conditionallyFormattedCell = preview.getByText("200");
    const mergedCellModel = mergedCell.closest('[data-testid="print-cell"]');
    const conditionallyFormattedCellModel = container.querySelector('[data-testid="print-cell"][data-row="1"][data-col="1"]');
    const conditionallyFormattedText = conditionallyFormattedCell.parentElement!;

    expect(mergedCellModel?.getAttribute("data-merged")).toBe("true");
    expect(preview.getAllByTestId("print-border").length).toBeGreaterThan(0);
    expect(conditionallyFormattedCellModel?.getAttribute("style")).toContain(
      "background-color: rgb(254, 243, 199)",
    );
    expect(conditionallyFormattedText.getAttribute("style")).toContain(
      "color: rgb(146, 64, 14)",
    );
    expect(conditionallyFormattedText.style.fontWeight).toBe("bold");
  });

  it("renders renderer-owned positive and negative data bars with axes", async () => {
    await execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "-100"}, {row: 1, col: 1, input: "200"}]});
    await execute({kind: "conditionalFormat.create", sheetId, definition: {ranges: [range(1, 0, 1, 1)],
      condition: {type: "dataBar", color: "#2563eb", negativeColor: "#dc2626", axisColor: "#111827", showValue: false}, format: {}}});

    const { container } = render(<WorkbookPrintPreview measureTextWidthPx={(text, font) => text.length * font.sizePt} session={session} displayLanguage="en" onClose={() => {}} />);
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

  it("renders renderer-owned conditional-format icons and hides icon-only values", async () => {
    await execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "10"}, {row: 1, col: 1, input: "90"}]});
    await execute({kind: "conditionalFormat.create", sheetId, definition: {ranges: [range(1, 0, 1, 1)],
      condition: {type: "iconSet", iconSet: "3TrafficLights2", thresholds: [{type: "number", value: 33}, {type: "number", value: 67}], showValue: false}, format: {}}});

    const { container } = render(<WorkbookPrintPreview measureTextWidthPx={(text, font) => text.length * font.sizePt} session={session} displayLanguage="en" onClose={() => {}} />);
    const preview = within(container);
    const icons = preview.getAllByTestId("print-icon-set");

    expect(icons).toHaveLength(2);
    expect(icons.map((icon) => icon.getAttribute("data-icon-kind")))
      .toEqual(["trafficLight", "trafficLight"]);
    expect(preview.queryByText("10")).toBeNull();
    expect(preview.queryByText("90")).toBeNull();
  });

  it("renders table presentation and explicit overflow, clip, and wrap lanes", async () => {
    await execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "Amount"},
      {row: 3, col: 0, input: "A long value that overflows"}, {row: 3, col: 3, input: "Blocker"},
      {row: 4, col: 0, input: "A long clipped value"}, {row: 5, col: 0, input: "A long wrapped value"}]});
    await execute({kind: "table.create", sheetId, name: "PrintTable", ...range(0, 0, 1, 1)});
    await execute({kind: "cells.format", sheetId, writes: [{row: 4, col: 0, format: {wrapStyle: "clip"}}, {row: 5, col: 0, format: {wrapStyle: "wrap"}}]});

    const { container } = render(<WorkbookPrintPreview measureTextWidthPx={(text, font) => text.length * font.sizePt} session={session} displayLanguage="en" onClose={() => {}} />);
    const preview = within(container);
    const tableHeader = container.querySelector('[data-testid="print-cell"][data-row="0"][data-col="0"]');
    const overflowCell = container.querySelector('[data-testid="print-cell"][data-row="3"][data-col="0"]')!;
    const overflowClip = preview.getByText("A long value that overflows").closest('[data-testid="print-cell-text-clip"]') as HTMLElement;
    const clippedCell = container.querySelector('[data-testid="print-cell"][data-row="4"][data-col="0"]')!;
    const wrappedCell = container.querySelector('[data-testid="print-cell"][data-row="5"][data-col="0"]')!;

    expect(tableHeader?.getAttribute("data-structured-style")).toBe("table");
    expect(tableHeader?.getAttribute("style")).toContain("background-color: rgb(31, 95, 122)");
    expect(Number.parseFloat(overflowClip.style.width)).toBeGreaterThan(
      Number.parseFloat((overflowCell as HTMLElement).style.width),
    );
    expect(clippedCell.getAttribute("data-wrap-style")).toBe("clip");
    expect(wrappedCell.getAttribute("data-wrap-style")).toBe("wrap");
  });

  it("prints generated PivotTable cells with their semantic palette", async () => {
    await write([["Region", "Units", "Sales"], ["East", "2", "20"], ["West", "3", "30"]]);
    select({row: 0, col: 0}, {row: 2, col: 2});
    const insertion = createWorkbookPivotInsertion(session);
    expect((await insertion.submit({name: "Report", destination: {kind: "newSheet", name: "Report"}, initialFieldPlacement: "automatic"})).status).toBe("committed");
    insertion.dispose();

    const { container } = render(<WorkbookPrintPreview measureTextWidthPx={(text, font) => text.length * font.sizePt} session={session} displayLanguage="en" onClose={() => {}} />);
    const pivotText = within(container).getByText("Sum of Units").closest('[data-testid="print-cell-text-clip"]')!;
    const pivotHeader = container.querySelector(`[data-testid="print-cell"][data-row="${pivotText.getAttribute("data-row")}"][data-col="${pivotText.getAttribute("data-col")}"]`);

    expect(within(container).getByText("East")).toBeTruthy();
    expect(pivotHeader?.getAttribute("data-structured-style")).toBe("pivot-table");
    expect(pivotHeader?.getAttribute("style")).toContain("background-color: rgb(217, 234, 211)");
  });

  it("prints charts and surfaces warning placeholders for unsupported slicers", async () => {
    await write([["X", "Y", "Size"], ["1", "100", "25"], ["2", "200", "100"]]);
    await execute({kind: "chart.create", definition: {sheetId, name: "Bubble", zIndex: 1,
      anchor: {cell: {row: 4, col: 0}, offsetX: 0, offsetY: 0, width: 300, height: 180},
      chart: {type: "bubble", source: {kind: "range", sheetId, range: range(0, 0, 2, 1), orientation: "columns"},
        series: [{sourceIndex: 0, valuesSource: {sheetId, range: range(1, 1, 2, 1)},
          xValuesSource: {sheetId, range: range(1, 0, 2, 0)}, bubbleSizeSource: {sheetId, range: range(1, 2, 2, 2)}}]}}});
    const chartId = "object-1";
    await execute({kind: "pivot.create", sheetId, name: "Sales", anchor: {row: 12, col: 0},
      source: {kind: "range", sheetId, range: range(0, 0, 2, 1), fieldIds: ["x", "sales"]},
      definition: {rowFieldIds: ["x"], columnFieldIds: [], filters: [], measures: [{id: "sales-sum", sourceFieldId: "sales", caption: "Sum of Sales", summarizeBy: "sum"}]}});
    await execute({kind: "slicer.create", definition: {sheetId, name: "X", zIndex: 2,
      anchor: {cell: {row: 8, col: 3}, offsetX: 0, offsetY: 0, width: 180, height: 120},
      slicer: {sourceId: "pivot-source-1", fieldId: "x", pivotTableIds: ["pivot-1"], presentation: "list"}}});

    const { container } = render(<WorkbookPrintPreview measureTextWidthPx={(text, font) => text.length * font.sizePt} session={session} displayLanguage="en" onClose={() => {}} />);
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

  it("renders embedded worksheet images without an unsupported-object warning", async () => {
    await execute({kind: "image.create", definition: {sheetId, name: "Logo", zIndex: 1,
      anchor: {cell: {row: 1, col: 1}, offsetX: 0, offsetY: 0, width: 120, height: 80},
      image: {contentType: "image/png", data: "iVBORw0KGgo=", description: "Company logo"}}});

    const { container } = render(<WorkbookPrintPreview measureTextWidthPx={(text, font) => text.length * font.sizePt} session={session} displayLanguage="en" onClose={() => {}} />);
    const imageObject = container.querySelector(
      '[data-testid="print-sheet-object"][data-object-id="object-1"]',
    );
    const image = within(container).getByRole("img", { name: "Company logo" });

    expect(imageObject?.getAttribute("data-object-kind")).toBe("image");
    expect(image.getAttribute("src")).toBe("data:image/png;base64,iVBORw0KGgo=");
    expect(within(container).queryByTestId("print-unsupported-object")).toBeNull();
  });
});

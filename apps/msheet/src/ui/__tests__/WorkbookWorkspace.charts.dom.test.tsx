// @vitest-environment jsdom
import {afterEach, beforeEach, describe, expect, it, vi} from "vitest";
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import {createWorkbookSession, getWorkbookReferenceHighlightsReadModel, type WorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import type {WorkbookCommand} from "@msheet/workbook-runtime";
import type {CellCoord, CellFormat} from "@msheet/core";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {mockGridLayout, getGridCanvas, findLastCanvasFillRectIndex, findLastCanvasTextOperation} from "./grid-canvas-dom-test-harness";
vi.mock("../../store/spreadsheet-store", () => {throw Error("Current chart tests must not load the legacy store.");});
describe("current workspace chart and color interactions", () => {
  let session: WorkbookSession, controller: WorkbookInteractionController, displayLanguage: "en" | "fr";
  const onError = vi.fn();
  beforeEach(() => {
    mockGridLayout(); displayLanguage = "en";
    session = createWorkbookSession({rows: 20, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, onError);
    controller = new WorkbookInteractionController(session, onError);
  });
  afterEach(() => {cleanup(); controller.dispose(); session.dispose(); expect(onError).not.toHaveBeenCalled(); onError.mockClear(); vi.restoreAllMocks(); localStorage.clear();});
  const mount = () => render(<WorkbookWorkspace session={session} controller={controller} displayLanguage={displayLanguage} onError={onError}
    viewport={{width: 1200, height: 800, scrollLeft: 0, scrollTop: 0}} />);
  const documentSnapshot = () => session.snapshot().workbook.document();
  const cell = (row: number, col: number) => session.snapshot().workbook.cell(session.snapshot().activeSheetId, {row, col});
  const execute = async (command: WorkbookCommand) => expect((await session.execute(command)).status).toBe("committed");
  const setCellInput = (row: number, col: number, input: string) => execute({kind: "cells.write", sheetId: session.snapshot().activeSheetId, writes: [{row, col, input}]});
  const setSelection = (start: CellCoord, end: CellCoord) => session.select(session.snapshot().activeSheetId, {activeCell: start, ranges: [{start, end}]});
  const setActiveSheet = (sheetId: string) => session.activateSheet(sheetId);
  const formatSelectedCells = (format: Partial<CellFormat>) => session.formatSelection(format);
  const undo = () => session.undo();
  const getActiveReferenceHighlights = () => {const model = getWorkbookReferenceHighlightsReadModel(session.snapshot()); return model.status === "available" ? model.refs : [];};
  const defineNamedRange = async (name: string) => {const range = session.snapshot().selection.ranges[0]!;
    await execute({kind: "name.setRange", sheetId: session.snapshot().activeSheetId, name, start: range.start, end: range.end});};
  const createTable = () => execute({kind: "table.create", sheetId: session.snapshot().activeSheetId, name: "Table1", start: {row: 0, col: 0}, end: {row: 2, col: 2}});
  const clickCell = (container: HTMLElement, row: number, col: number) => {
    const grid = within(container).getByTestId("workbook-grid");
    fireEvent.pointerDown(grid, {pointerId: 1, pointerType: "mouse", isPrimary: true, button: 0, clientX: 60 + col * 100, clientY: 34 + row * 24});
    fireEvent.pointerUp(grid, {pointerId: 1, pointerType: "mouse", button: 0});
  };
it("applies preset text and background colors from the toolbar and can reset them", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const canvas = getGridCanvas(container);

    await act(async () => {
      await setCellInput(0, 0, "Hello");
    });

    clickCell(container, 0, 0);

    await user.click(within(container).getByRole("button", { name: "Text color" }));
    await user.click(within(container).getByRole("menuitemradio", { name: "Use text color #34a853" }));

    await waitFor(() => {
      expect(cell(0, 0)?.format?.textColor).toBe("#34a853");
      expect(findLastCanvasTextOperation(canvas, "Hello")?.fillStyle).toBe("#34a853");
    });

    await user.click(within(container).getByRole("button", { name: "Background color" }));
    await user.click(within(container).getByRole("menuitemradio", { name: "Use background color #fbbc04" }));

    await waitFor(() => {
      expect(cell(0, 0)?.format?.bgColor).toBe("#fbbc04");
      expect(findLastCanvasFillRectIndex(canvas, "#fbbc04")).toBeGreaterThanOrEqual(0);
    });

    await user.click(within(container).getByRole("button", { name: "Text color" }));
    await user.click(within(container).getByRole("button", { name: "Reset" }));

    await waitFor(() => {
      expect(cell(0, 0)?.format?.textColor).toBeUndefined();
      expect(findLastCanvasTextOperation(canvas, "Hello")?.fillStyle).toBe("#000000");
    });

    await user.click(within(container).getByRole("button", { name: "Background color" }));
    await user.click(within(container).getByRole("button", { name: "Reset" }));

    await waitFor(() => {
      expect(cell(0, 0)?.format?.bgColor).toBeUndefined();
    });
  });

  it("remembers more-colors picks at the document level and shows them as custom colors", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Hello");
    });

    clickCell(container, 0, 0);

    await user.click(within(container).getByRole("button", { name: "Text color" }));
    fireEvent.change(within(container).getByTestId("text-color-more-input"), {
      target: { value: "#123456" },
    });

    await waitFor(() => {
      expect(cell(0, 0)?.format?.textColor).toBe("#123456");
      expect(documentSnapshot().customColors).toEqual(["#123456"]);
    });

    await user.click(within(container).getByRole("button", { name: "Background color" }));
    expect(within(container).getByText("Custom colors")).toBeTruthy();
    await user.click(within(container).getByRole("menuitemradio", { name: "Use background color #123456" }));

    await waitFor(() => {
      expect(cell(0, 0)?.format?.bgColor).toBe("#123456");
    });
  });

  it("applies chart series colors from the chart editor", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Month");
      await setCellInput(0, 1, "Revenue");
      await setCellInput(0, 2, "Cost");
      await setCellInput(1, 0, "Jan");
      await setCellInput(1, 1, "10");
      await setCellInput(1, 2, "4");
      await setCellInput(2, 0, "Feb");
      await setCellInput(2, 1, "15");
      await setCellInput(2, 2, "6");
      setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
    });

    await user.click(within(container).getByRole("button", { name: "Insert chart" }));

    const panel = await within(container).findByTestId("chart-editor-panel");
    expect(within(panel).getByTestId("chart-editor-series-row-0").textContent).toContain("Revenue");
    expect(within(panel).getByTestId("chart-editor-series-row-1").textContent).toContain("Cost");

    await user.click(within(panel).getByRole("button", { name: "Cost color" }));
    await user.click(within(panel).getByRole("menuitemradio", { name: "Use Cost color #ea4335" }));

    await waitFor(() => {
      const chart = documentSnapshot().sheetObjects["object-1"]?.chart;
      expect(chart?.series).toEqual([
        { sourceLine: {sheetId: "sheet-1", range: {start: {row: 1, col: 1}, end: {row: 2, col: 1}}} },
        { color: "#ea4335", sourceLine: {sheetId: "sheet-1", range: {start: {row: 1, col: 2}, end: {row: 2, col: 2}}} },
      ]);
      expect(within(container).getByTestId("chart-bar-object-1-1-0").style.backgroundColor)
        .toBe("rgb(234, 67, 53)");
    });

    await user.click(within(panel).getByRole("button", { name: "Cost color" }));
    await user.click(within(panel).getByRole("button", { name: "Reset" }));

    await waitFor(() => {
      const chart = documentSnapshot().sheetObjects["object-1"]?.chart;
      expect(chart?.seriesStyles).toBeUndefined();
      expect(chart?.series).toEqual([
        { sourceLine: {sheetId: "sheet-1", range: {start: {row: 1, col: 1}, end: {row: 2, col: 1}}} },
        { sourceLine: {sheetId: "sheet-1", range: {start: {row: 1, col: 2}, end: {row: 2, col: 2}}} },
      ]);
      expect(within(container).getByTestId("chart-bar-object-1-1-0").style.backgroundColor)
        .toBe("rgb(52, 168, 83)");
    });
  });

  it("edits and renders per-series fill, line, and marker styles", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Month");
      await setCellInput(0, 1, "Sales");
      await setCellInput(1, 0, "Jan");
      await setCellInput(1, 1, "10");
      await setCellInput(2, 0, "Feb");
      await setCellInput(2, 1, "15");
      setSelection({ row: 0, col: 0 }, { row: 2, col: 1 });
    });

    await user.click(within(container).getByRole("button", { name: "Insert chart" }));
    const panel = await within(container).findByTestId("chart-editor-panel");
    await user.click(within(panel).getByTestId("chart-editor-series-toggle-0"));

    await user.click(within(panel).getByRole("button", { name: "Sales fill color" }));
    fireEvent.change(within(container).getByTestId("chart-series-fill-color-more-input-0"), {
      target: { value: "#ff8800" },
    });
    const fillTransparency = within(panel)
      .getByTestId("chart-editor-series-fill-transparency-0") as HTMLInputElement;
    expect(fillTransparency.type).toBe("range");
    expect(
      within(panel).getByTestId("chart-editor-series-fill-transparency-0-value"),
    ).toHaveProperty("textContent", "0%");
    fireEvent.change(fillTransparency, {
      target: { value: "35" },
    });
    // Sliders commit once on release; numeric style fields on blur or Enter.
    fireEvent.pointerUp(fillTransparency);
    await user.click(within(panel).getByRole("button", { name: "Sales line color" }));
    fireEvent.change(within(container).getByTestId("chart-series-line-color-more-input-0"), {
      target: { value: "#7c3aed" },
    });
    fireEvent.change(within(panel).getByTestId("chart-editor-series-line-width-0"), {
      target: { value: "4" },
    });
    fireEvent.blur(within(panel).getByTestId("chart-editor-series-line-width-0"));
    await user.selectOptions(
      within(panel).getByTestId("chart-editor-series-line-dash-0"),
      "dashDot",
    );
    const lineTransparency = within(panel)
      .getByTestId("chart-editor-series-line-transparency-0") as HTMLInputElement;
    expect(lineTransparency.type).toBe("range");
    fireEvent.change(lineTransparency, {
      target: { value: "25" },
    });
    fireEvent.pointerUp(lineTransparency);
    await user.selectOptions(
      within(panel).getByTestId("chart-editor-series-marker-shape-0"),
      "diamond",
    );
    fireEvent.change(within(panel).getByTestId("chart-editor-series-marker-size-0"), {
      target: { value: "14" },
    });
    fireEvent.blur(within(panel).getByTestId("chart-editor-series-marker-size-0"));
    await user.click(within(panel).getByRole("button", { name: "Sales marker fill color" }));
    fireEvent.change(within(container).getByTestId("chart-series-marker-fill-color-more-input-0"), {
      target: { value: "#fbbc04" },
    });
    await user.click(within(panel).getByRole("button", { name: "Sales marker outline color" }));
    fireEvent.change(within(container).getByTestId("chart-series-marker-line-color-more-input-0"), {
      target: { value: "#111827" },
    });

    await waitFor(() => {
      expect(
        documentSnapshot()
          .sheetObjects["object-1"]?.chart?.series?.[0]?.style,
      ).toEqual({
        fill: { color: "#ff8800", transparency: 0.35 },
        line: {
          color: "#7c3aed",
          dash: "dashDot",
          transparency: 0.25,
          width: 4,
        },
        marker: {
          fill: { color: "#fbbc04" },
          line: { color: "#111827" },
          shape: "diamond",
          size: 14,
        },
      });
      const bar = within(container).getByTestId("chart-bar-object-1-0-0");
      expect(bar.style.backgroundColor).toBe("rgba(255, 136, 0, 0.65)");
      expect(bar.style.opacity).toBe("");
      expect(bar.style.borderColor).toBe("rgba(124, 58, 237, 0.75)");
      expect(
        within(panel).getByTestId("chart-editor-series-fill-transparency-0-value"),
      ).toHaveProperty("textContent", "35%");
      expect(
        within(panel).getByTestId("chart-editor-series-line-transparency-0-value"),
      ).toHaveProperty("textContent", "25%");
    });

    await user.selectOptions(
      within(panel).getByTestId("chart-editor-type-select"),
      "line",
    );

    await waitFor(() => {
      const line = within(container)
        .getByTestId("chart-line-object-1-0")
        .querySelector("path");
      expect(line?.getAttribute("stroke")).toBe("#7c3aed");
      expect(line?.getAttribute("stroke-width")).toBe("4");
      expect(line?.getAttribute("stroke-dasharray")).toBe("16 8 4 8");
      expect(line?.getAttribute("stroke-opacity")).toBe("0.75");
      const marker = within(container).getByTestId("chart-point-object-1-0-0");
      expect(marker.getAttribute("data-marker-shape")).toBe("diamond");
      expect(marker.getAttribute("data-marker-size")).toBe("14");
      expect(marker.getAttribute("data-marker-fill")).toBe("#fbbc04");
      expect(marker.getAttribute("data-marker-line")).toBe("#111827");
    });

    await user.click(within(panel).getByTestId("chart-editor-series-style-reset-0"));
    await waitFor(() => {
      expect(
        documentSnapshot()
          .sheetObjects["object-1"]?.chart?.series?.[0]?.style,
      ).toBeUndefined();
      const line = within(container)
        .getByTestId("chart-line-object-1-0")
        .querySelector("path");
      expect(line?.getAttribute("stroke")).toBe("#4285f4");
      const marker = within(container).getByTestId("chart-point-object-1-0-0");
      expect(marker.getAttribute("data-marker-shape")).toBe("circle");
      expect(marker.getAttribute("data-marker-size")).toBe("8");
    });
  });

  it("renders scatter series on independent primary and secondary numeric axes", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Month");
      await setCellInput(0, 1, "Revenue");
      await setCellInput(0, 2, "Rate");
      await setCellInput(0, 3, "Secondary X");
      await setCellInput(1, 0, "Jan");
      await setCellInput(1, 1, "20");
      await setCellInput(1, 2, "0.2");
      await setCellInput(1, 3, "100");
      await setCellInput(2, 0, "Feb");
      await setCellInput(2, 1, "80");
      await setCellInput(2, 2, "0.8");
      await setCellInput(2, 3, "300");
      setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
    });

    await user.click(within(container).getByRole("button", { name: "Insert chart" }));
    const panel = await within(container).findByTestId("chart-editor-panel");
    await user.selectOptions(
      within(panel).getByTestId("chart-editor-type-select"),
      "scatter",
    );
    await user.click(within(panel).getByTestId("chart-editor-series-toggle-1"));

    const seriesType = within(panel)
      .getByTestId("chart-editor-series-type-1") as HTMLSelectElement;
    const axisGroup = within(panel)
      .getByTestId("chart-editor-series-axis-1") as HTMLSelectElement;
    expect(seriesType.disabled).toBe(true);
    expect(axisGroup.disabled).toBe(false);

    const xValuesInput = within(panel).getByTestId("chart-editor-series-x-values-1");
    await user.type(xValuesInput, "D2:D3{Enter}");
    await user.selectOptions(axisGroup, "secondary");
    fireEvent.change(
      within(panel).getByTestId("chart-editor-series-line-width-1"),
      { target: { value: "3" } },
    );
    fireEvent.keyDown(within(panel).getByTestId("chart-editor-series-line-width-1"), {key: "Enter"});

    await waitFor(() => {
      expect(
        documentSnapshot()
          .sheetObjects["object-1"]?.chart?.series?.[1],
      ).toMatchObject({
        axisGroup: "secondary",
        style: { line: { width: 3 } },
        xValuesSource: {
          range: { start: { row: 1, col: 3 }, end: { row: 2, col: 3 } },
        },
      });
      const render = within(container).getByTestId("chart-render-object-1");
      expect(render.getAttribute("data-chart-kind")).toBe("combo");
      expect(render.getAttribute("data-chart-base-kind")).toBe("scatter");
      expect(render.getAttribute("data-has-primary-x-axis")).toBe("true");
      expect(render.getAttribute("data-has-secondary-x-axis")).toBe("true");
      expect(
        within(container)
          .getByTestId("chart-scatter-object-1-0")
          .getAttribute("data-axis-group"),
      ).toBe("primary");
      expect(
        within(container)
          .getByTestId("chart-scatter-object-1-1")
          .getAttribute("data-axis-group"),
      ).toBe("secondary");
      expect(
        within(container)
          .getByTestId("chart-point-object-1-1-1")
          .getAttribute("data-x-value"),
      ).toBe("300");
      expect(
        within(container)
          .getByTestId("chart-secondary-x-value-label-object-1-3")
          .getAttribute("data-value"),
      ).toBe("300");
      const scatterLine = within(container)
        .getByTestId("chart-scatter-line-object-1-1")
        .querySelector("path");
      expect(scatterLine?.getAttribute("stroke-width")).toBe("3");
    });
  });

  it("switches a live chart through area, pie, doughnut, and scatter renderers", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Month");
      await setCellInput(0, 1, "Revenue");
      await setCellInput(0, 2, "Cost");
      await setCellInput(1, 0, "Jan");
      await setCellInput(1, 1, "10");
      await setCellInput(1, 2, "4");
      await setCellInput(2, 0, "Feb");
      await setCellInput(2, 1, "15");
      await setCellInput(2, 2, "6");
      setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
    });

    await user.click(within(container).getByRole("button", { name: "Insert chart" }));
    const panel = await within(container).findByTestId("chart-editor-panel");
    const typeSelect = within(panel).getByTestId("chart-editor-type-select") as HTMLSelectElement;
    expect(Array.from(typeSelect.options, (option) => option.text)).toEqual([
      "Column",
      "Bar",
      "Line",
      "Area",
      "Pie",
      "Doughnut",
      "Scatter",
      "Bubble",
    ]);

    await user.selectOptions(typeSelect, "area");
    await waitFor(() => {
      expect(documentSnapshot().sheetObjects["object-1"]?.chart?.type)
        .toBe("area");
      expect(within(container).getByTestId("chart-render-object-1").getAttribute("data-chart-kind"))
        .toBe("area");
      expect(within(container).getByTestId("chart-area-object-1-0")).toBeTruthy();
    });

    await user.selectOptions(typeSelect, "pie");
    await waitFor(() => {
      expect(within(container).getByTestId("chart-render-object-1").getAttribute("data-chart-kind"))
        .toBe("pie");
      expect(within(container).getByTestId("chart-slice-object-1-0").getAttribute("data-value"))
        .toBe("10");
    });

    await user.selectOptions(typeSelect, "doughnut");
    await waitFor(() => {
      expect(within(container).getByTestId("chart-render-object-1").getAttribute("data-chart-kind"))
        .toBe("doughnut");
      const firstCategoryRings = within(container).getAllByTestId("chart-slice-object-1-0");
      expect(firstCategoryRings).toHaveLength(2);
      expect(firstCategoryRings[0]?.getAttribute("d"))
        .toContain("A 0.58 0.58");
      expect(firstCategoryRings[1]?.getAttribute("d"))
        .toContain("A 0.79 0.79");
    });

    await user.selectOptions(typeSelect, "scatter");
    await waitFor(() => {
      expect(within(container).getByTestId("chart-render-object-1").getAttribute("data-chart-kind"))
        .toBe("scatter");
      expect(within(container).getByTestId("chart-point-object-1-0-1").getAttribute("data-x-value"))
        .toBe("2");
    });
  });

  it("creates and live-updates a bubble chart from independent X, Y, and size ranges", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "X");
      await setCellInput(0, 1, "Y");
      await setCellInput(0, 2, "Size");
      await setCellInput(1, 0, "1");
      await setCellInput(1, 1, "10");
      await setCellInput(1, 2, "100");
      await setCellInput(2, 0, "2");
      await setCellInput(2, 1, "20");
      await setCellInput(2, 2, "25");
      await setCellInput(3, 0, "3");
      await setCellInput(3, 1, "30");
      await setCellInput(3, 2, "0");
      setSelection({ row: 0, col: 0 }, { row: 3, col: 1 });
    });

    await user.click(within(container).getByRole("button", { name: "Insert chart" }));
    const panel = await within(container).findByTestId("chart-editor-panel");
    await user.click(within(panel).getByTestId("chart-editor-series-toggle-0"));
    expect(within(panel).queryByTestId("chart-editor-series-bubble-sizes-0")).toBeNull();

    await user.selectOptions(within(panel).getByTestId("chart-editor-type-select"), "bubble");
    await waitFor(() => {
      expect(within(container).getByTestId("chart-empty-state").textContent)
        .toContain("Choose X values, Y values, and bubble sizes");
    });
    expect(
      (within(panel).getByTestId("chart-editor-series-axis-0") as HTMLSelectElement).disabled,
    ).toBe(true);
    await user.type(
      within(panel).getByTestId("chart-editor-series-x-values-0"),
      "A2:A4{Enter}",
    );
    await user.type(
      within(panel).getByTestId("chart-editor-series-bubble-sizes-0"),
      "C2:C4{Enter}",
    );

    await waitFor(() => {
      const render = within(container).getByTestId("chart-render-object-1");
      expect(render.getAttribute("data-chart-kind")).toBe("bubble");
      expect(within(container).getByTestId("chart-bubble-point-object-1-0-0")
        .getAttribute("data-radius-ratio")).toBe("1");
      expect(within(container).getByTestId("chart-bubble-point-object-1-0-1")
        .getAttribute("data-radius-ratio")).toBe("0.5");
      expect(within(container).queryByTestId("chart-bubble-point-object-1-0-2"))
        .toBeNull();
      expect(documentSnapshot().sheetObjects["object-1"]?.chart)
        .toMatchObject({
          type: "bubble",
          series: [{
            bubbleSizeSource: {
              range: { start: { row: 1, col: 2 }, end: { row: 3, col: 2 } },
            },
            xValuesSource: {
              range: { start: { row: 1, col: 0 }, end: { row: 3, col: 0 } },
            },
          }],
        });
    });

    await act(async () => {await setCellInput(2, 2, "400");});
    await waitFor(() => {
      expect(within(container).getByTestId("chart-bubble-point-object-1-0-0")
        .getAttribute("data-radius-ratio")).toBe("0.5");
      expect(within(container).getByTestId("chart-bubble-point-object-1-0-1")
        .getAttribute("data-radius-ratio")).toBe("1");
    });
  });

  it("infers Bubble roles from label, X, Y, and size columns", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Bank");
      await setCellInput(0, 1, "Balance");
      await setCellInput(0, 2, "Cost");
      await setCellInput(0, 3, "Unique");
      await setCellInput(1, 0, "BP");
      await setCellInput(1, 1, "200000");
      await setCellInput(1, 2, "167000");
      await setCellInput(1, 3, "200");
      await setCellInput(2, 0, "AWB");
      await setCellInput(2, 1, "300000");
      await setCellInput(2, 2, "267000");
      await setCellInput(2, 3, "400");
      await setCellInput(3, 0, "Deel");
      await setCellInput(3, 1, "262500");
      await setCellInput(3, 2, "229500");
      await setCellInput(3, 3, "556");
      setSelection({ row: 0, col: 0 }, { row: 3, col: 3 });
    });

    await user.click(within(container).getByRole("button", { name: "Insert chart" }));
    const panel = await within(container).findByTestId("chart-editor-panel");
    await user.selectOptions(within(panel).getByTestId("chart-editor-type-select"), "bubble");

    await waitFor(() => {
      expect(within(container).getByTestId("chart-render-object-1")
        .getAttribute("data-chart-kind")).toBe("bubble");
      expect(within(container).getByTestId("chart-bubble-point-object-1-0-0"))
        .not.toBeNull();
      expect(within(container).getByTestId("chart-bubble-point-object-1-0-1"))
        .not.toBeNull();
      expect(within(container).getByTestId("chart-bubble-point-object-1-0-2"))
        .not.toBeNull();
      expect(within(panel).queryByTestId("chart-editor-series-row-1")).toBeNull();
    });

    await user.click(within(panel).getByTestId("chart-editor-series-toggle-0"));
    expect((within(panel).getByTestId("chart-editor-series-values-0") as HTMLInputElement).value)
      .toBe("C2:C4");
    expect((within(panel).getByTestId("chart-editor-series-x-values-0") as HTMLInputElement).value)
      .toBe("B2:B4");
    expect((within(panel).getByTestId("chart-editor-series-bubble-sizes-0") as HTMLInputElement).value)
      .toBe("D2:D4");
    expect(documentSnapshot().sheetObjects["object-1"]?.chart?.series)
      .toBeUndefined();
  });

  it("applies pie slice colors from the chart editor", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Month");
      await setCellInput(0, 1, "Revenue");
      await setCellInput(1, 0, "Jan");
      await setCellInput(1, 1, "10");
      await setCellInput(2, 0, "Feb");
      await setCellInput(2, 1, "15");
      setSelection({ row: 0, col: 0 }, { row: 2, col: 1 });
    });

    await user.click(within(container).getByRole("button", { name: "Insert chart" }));
    const panel = await within(container).findByTestId("chart-editor-panel");

    expect(within(panel).queryByTestId("chart-editor-category-color-row-0")).toBeNull();

    await user.selectOptions(
      within(panel).getByTestId("chart-editor-type-select"),
      "pie",
    );
    await waitFor(() => {
      expect(within(panel).getByTestId("chart-editor-category-color-row-0").textContent)
        .toContain("Jan");
      expect(within(panel).getByTestId("chart-editor-category-color-row-1").textContent)
        .toContain("Feb");
    });

    await user.click(within(panel).getByRole("button", { name: "Feb slice color" }));
    await user.click(within(panel).getByRole("menuitemradio", { name: "Use Feb slice color #ea4335" }));

    await waitFor(() => {
      const chart = documentSnapshot().sheetObjects["object-1"]?.chart;
      expect(chart?.categoryStyles).toEqual([
        {},
        { color: "#ea4335" },
      ]);
      expect(within(container).getByTestId("chart-slice-object-1-1").getAttribute("fill"))
        .toBe("#ea4335");
    });

    await user.click(within(panel).getByRole("button", { name: "Feb slice color" }));
    await user.click(within(panel).getByRole("button", { name: "Reset" }));

    await waitFor(() => {
      const chart = documentSnapshot().sheetObjects["object-1"]?.chart;
      expect(chart?.categoryStyles).toBeUndefined();
      expect(within(container).getByTestId("chart-slice-object-1-1").getAttribute("fill"))
        .toBe("#34a853");
    });
  });

  it("edits chart series and category labels live from the panel", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Month");
      await setCellInput(0, 1, "Revenue");
      await setCellInput(0, 2, "Cost");
      await setCellInput(1, 0, "Jan");
      await setCellInput(1, 1, "10");
      await setCellInput(1, 2, "4");
      await setCellInput(2, 0, "Feb");
      await setCellInput(2, 1, "15");
      await setCellInput(2, 2, "6");
      await setCellInput(1, 3, "North");
      await setCellInput(2, 3, "South");
      setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
    });

    await user.click(within(container).getByRole("button", { name: "Insert chart" }));
    const panel = await within(container).findByTestId("chart-editor-panel");

    // Renaming a series applies immediately on Enter.
    await user.click(within(panel).getByTestId("chart-editor-series-toggle-1"));
    const nameInput = within(panel).getByTestId("chart-editor-series-name-1");
    await user.clear(nameInput);
    await user.type(nameInput, "Expenses{Enter}");

    await waitFor(() => {
      expect(documentSnapshot().sheetObjects["object-1"]?.chart?.series)
        .toEqual([
          { color: "#4285f4", sourceLine: {sheetId: "sheet-1", range: {start: {row: 1, col: 1}, end: {row: 2, col: 1}}} },
          { color: "#34a853", name: "Expenses", sourceLine: {sheetId: "sheet-1", range: {start: {row: 1, col: 2}, end: {row: 2, col: 2}}} },
        ]);
      expect(within(panel).getByTestId("chart-editor-series-row-1").textContent)
        .toContain("Expenses");
    });

    // Reordering applies immediately.
    await user.click(within(panel).getByTestId("chart-editor-series-up-1"));
    await waitFor(() => {
      expect(documentSnapshot().sheetObjects["object-1"]?.chart?.series)
        .toEqual([
          { color: "#34a853", name: "Expenses", sourceLine: {sheetId: "sheet-1", range: {start: {row: 1, col: 2}, end: {row: 2, col: 2}}} },
          { color: "#4285f4", sourceLine: {sheetId: "sheet-1", range: {start: {row: 1, col: 1}, end: {row: 2, col: 1}}} },
        ]);
      expect(within(panel).getByTestId("chart-editor-series-row-0").textContent)
        .toContain("Expenses");
    });

    // Picking X-axis labels from the grid applies only after Done.
    await user.click(within(panel).getByTestId("chart-editor-category-pick"));
    await act(async () => {
      setSelection({ row: 1, col: 3 }, { row: 2, col: 3 });
    });
    await waitFor(() => {
      expect((within(panel).getByTestId("chart-editor-category-range-input") as HTMLInputElement).value)
        .toBe("D2:D3");
    });
    expect(within(container).getByTestId("chart-category-object-1-0").textContent).toBe("Jan");
    fireEvent.mouseUp(document.body);
    expect(within(panel).getByTestId("chart-editor-category-range-input").getAttribute("data-picking"))
      .toBe("true");
    await user.click(within(panel).getByTestId("chart-editor-category-range-input-done"));

    await waitFor(() => {
      const chart = documentSnapshot().sheetObjects["object-1"]?.chart;
      expect(chart?.categorySource).toMatchObject({
        range: { start: { row: 1, col: 3 }, end: { row: 2, col: 3 } },
      });
      expect(within(container).getByTestId("chart-category-object-1-0").textContent)
        .toBe("North");
    });

    // Reset X-axis labels back to automatic.
    await user.click(within(panel).getByTestId("chart-editor-category-automatic"));
    await waitFor(() => {
      expect(documentSnapshot().sheetObjects["object-1"]?.chart?.categorySource)
        .toBeUndefined();
      expect(within(container).getByTestId("chart-category-object-1-0").textContent)
        .toBe("Jan");
    });

    // Removing a series applies immediately.
    await user.click(within(panel).getByTestId("chart-editor-series-toggle-1"));
    await user.click(within(panel).getByTestId("chart-editor-series-remove-1"));
    await waitFor(() => {
      expect(documentSnapshot().sheetObjects["object-1"]?.chart?.series)
        .toEqual([{ color: "#34a853", name: "Expenses", sourceLine: {sheetId: "sheet-1", range: {start: {row: 1, col: 2}, end: {row: 2, col: 2}}} }]);
      expect(within(panel).queryByTestId("chart-editor-series-row-1")).toBeNull();
    });
  });

  it("edits the chart data range by typing or picking from the grid", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const chartSheetId = session.snapshot().activeSheetId;
    let sourceSheetId = "";

    await act(async () => {
      await setCellInput(0, 0, "Month");
      await setCellInput(0, 1, "Revenue");
      await setCellInput(0, 2, "Cost");
      await setCellInput(1, 0, "Jan");
      await setCellInput(1, 1, "10");
      await setCellInput(1, 2, "4");
      await setCellInput(2, 0, "Feb");
      await setCellInput(2, 1, "15");
      await setCellInput(2, 2, "6");
      setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
      await execute({kind: "sheet.create", name: "Sheet2"});
      sourceSheetId = "sheet-2";
      await execute({kind: "cells.write", sheetId: sourceSheetId, writes: [
        ["Month", "Revenue", "Cost"], ["Jan", "10", "4"],
      ].flatMap((row, rowIndex) => row.map((input, col) => ({row: rowIndex, col, input})))});
      session.activateSheet(chartSheetId);
      setSelection({row: 0, col: 0}, {row: 2, col: 2});
    });

    await user.click(within(container).getByRole("button", { name: "Insert chart" }));
    const panel = await within(container).findByTestId("chart-editor-panel");
    const sourceInput = within(panel).getByTestId("chart-editor-source-range-input") as HTMLInputElement;
    expect(sourceInput.value).toBe("A1:C3");

    // Typing a new range applies on Enter.
    await user.clear(sourceInput);
    await user.type(sourceInput, "A1:B3{Enter}");
    await waitFor(() => {
      const source = documentSnapshot()
        .sheetObjects["object-1"]?.chart?.source;
      expect(source?.kind === "range" ? source.range : null)
        .toEqual({ start: { row: 0, col: 0 }, end: { row: 2, col: 1 } });
    });

    // Invalid text shows an inline error and Escape reverts to the applied range.
    await user.clear(sourceInput);
    await user.type(sourceInput, "A1;{Enter}");
    expect(sourceInput.getAttribute("aria-invalid")).toBe("true");
    expect(within(panel).getByTestId("chart-editor-source-range-input-error")).toBeTruthy();
    fireEvent.keyDown(sourceInput, { key: "Escape" });
    await waitFor(() => {
      expect((within(panel).getByTestId("chart-editor-source-range-input") as HTMLInputElement).value)
        .toBe("A1:B3");
    });

    // Picking from the grid stays a draft until Done.
    await user.click(within(panel).getByTestId("chart-editor-source-pick"));
    await act(async () => {
      setActiveSheet(sourceSheetId);
      setSelection({ row: 0, col: 0 }, { row: 1, col: 2 });
    });
    await waitFor(() => {
      expect((within(panel).getByTestId("chart-editor-source-range-input") as HTMLInputElement).value)
        .toBe("Sheet2!A1:C2"); // Picked off the chart's sheet: sheet-qualified.
    });
    fireEvent.mouseUp(document.body);
    expect(within(panel).getByTestId("chart-editor-source-range-input").getAttribute("data-picking"))
      .toBe("true");
    expect(session.snapshot().activeSheetId).toBe(sourceSheetId);
    expect(documentSnapshot().sheetObjects["object-1"]?.chart?.source)
      .toMatchObject({
        sheetId: chartSheetId,
        range: { start: { row: 0, col: 0 }, end: { row: 2, col: 1 } },
      });
    await user.click(within(panel).getByTestId("chart-editor-source-range-input-done"));
    await waitFor(() => {
      const source = documentSnapshot()
        .sheetObjects["object-1"]?.chart?.source;
      expect(source?.kind === "range" ? source.range : null)
        .toEqual({ start: { row: 0, col: 0 }, end: { row: 1, col: 2 } });
      expect(source?.kind === "range" ? source.sheetId : null).toBe(sourceSheetId);
      expect(session.snapshot().activeSheetId).toBe(chartSheetId);
      expect(session.snapshot().selection.activeCell)
        .toEqual({ row: 0, col: 0 });
      expect(within(container).getByTestId("chart-category-object-1-0").textContent)
        .toBe("Jan");
      expect(within(container).queryByTestId("chart-category-object-1-1")).toBeNull();
    });
  });

  it("highlights chart ranges in their series colors while the panel is open", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Month");
      await setCellInput(0, 1, "Revenue");
      await setCellInput(0, 2, "Cost");
      await setCellInput(1, 0, "Jan");
      await setCellInput(1, 1, "10");
      await setCellInput(1, 2, "4");
      await setCellInput(2, 0, "Feb");
      await setCellInput(2, 1, "15");
      await setCellInput(2, 2, "6");
      setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
    });

    await user.click(within(container).getByRole("button", { name: "Insert chart" }));
    const panel = await within(container).findByTestId("chart-editor-panel");

    // Idle: category labels grey, each series' header and values in its color.
    await waitFor(() => {
      expect(getActiveReferenceHighlights().map((highlight) => ({
        color: highlight.color,
        label: highlight.label,
        lineStyle: "lineStyle" in highlight ? highlight.lineStyle : "solid",
      }))).toEqual([
        { color: "#9aa0a6", label: "A2:A3", lineStyle: "solid" },
        { color: "#4285f4", label: "B1", lineStyle: "solid" },
        { color: "#4285f4", label: "B2:B3", lineStyle: "solid" },
        { color: "#34a853", label: "C1", lineStyle: "solid" },
        { color: "#34a853", label: "C2:C3", lineStyle: "solid" },
      ]);
    });

    // Picking a series' values shows only that range, dashed, in its color.
    await user.click(within(panel).getByTestId("chart-editor-series-toggle-1"));
    await user.click(within(panel).getByTestId("chart-editor-series-values-pick-1"));
    await waitFor(() => {
      const highlights = getActiveReferenceHighlights();
      expect(highlights).toHaveLength(1);
      expect(highlights[0]).toMatchObject({
        color: "#34a853",
        label: "C2:C3",
        lineStyle: "dashed",
      });
    });

    // Escape belongs to the picker while the grid has keyboard focus.
    const beforeCancel = documentSnapshot(), grid = within(container).getByTestId("workbook-grid");
    act(() => grid.focus());
    fireEvent.keyDown(grid, { key: "Escape" });
    // Focus returns to the field (Excel's RefEdit), which keeps its own range highlighted until it is left.
    const valuesField = within(panel).getByTestId("chart-editor-series-values-1");
    await waitFor(() => {
      expect(document.activeElement).toBe(valuesField);
      expect(getActiveReferenceHighlights().map(highlight => highlight.label)).toEqual(["C2:C3"]);
      expect(documentSnapshot()).toEqual(beforeCancel);
    });
    fireEvent.blur(valuesField);
    await waitFor(() => expect(getActiveReferenceHighlights()).toHaveLength(5));
  });

  it("arms data-range picking when inserting a chart with no data around the selection", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Month");
      await setCellInput(0, 1, "Revenue");
      await setCellInput(1, 0, "Jan");
      await setCellInput(1, 1, "10");
      await setCellInput(2, 0, "Feb");
      await setCellInput(2, 1, "15");
      setSelection({ row: 9, col: 6 }, { row: 9, col: 6 });
    });

    await user.click(within(container).getByRole("button", { name: "Insert chart" }));
    const panel = await within(container).findByTestId("chart-editor-panel");

    // The chart starts without a source and the panel opens ready to pick one.
    expect(documentSnapshot().sheetObjects["object-1"]?.chart?.source)
      .toBeUndefined();
    const sourceInput = within(panel).getByTestId("chart-editor-source-range-input");
    expect(sourceInput.getAttribute("data-picking")).toBe("true");

    await act(async () => {
      setSelection({ row: 0, col: 0 }, { row: 2, col: 1 });
    });
    fireEvent.mouseUp(document.body);
    expect(sourceInput.getAttribute("data-picking")).toBe("true");
    await user.click(within(panel).getByTestId("chart-editor-source-range-input-done"));

    await waitFor(() => {
      expect(documentSnapshot().sheetObjects["object-1"]?.chart?.source)
        .toMatchObject({
          orientation: "columns",
          range: { start: { row: 0, col: 0 }, end: { row: 2, col: 1 } },
        });
      expect(within(container).getByTestId("chart-bar-object-1-0-1").getAttribute("data-value"))
        .toBe("15");
    });
  });

  it("toggles chart display options live from the panel", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Month");
      await setCellInput(0, 1, "Revenue");
      await setCellInput(1, 0, "Jan");
      await setCellInput(1, 1, "10");
      await setCellInput(2, 0, "Feb");
      await setCellInput(2, 1, "15");
      setSelection({ row: 1, col: 1 }, { row: 2, col: 1 });
      await formatSelectedCells({ displayFormat: "#,##0.00" });
      setSelection({ row: 0, col: 0 }, { row: 2, col: 1 });
    });

    await user.click(within(container).getByRole("button", { name: "Insert chart" }));
    const panel = await within(container).findByTestId("chart-editor-panel");

    // Defaults: gridlines, category labels, and value-axis labels are visible;
    // data labels are not. Labels inherit the source cells' number format.
    expect(within(container).getByTestId("chart-axis-tick-object-1-1")).toBeTruthy();
    expect(within(container).getByTestId("chart-category-object-1-0")).toBeTruthy();
    expect(within(container).getByTestId("chart-value-label-object-1-0").textContent)
      .toBe("0.00");
    expect(within(container).queryByTestId("chart-data-label-object-1-0-0")).toBeNull();

    await user.click(within(panel).getByTestId("chart-editor-data-labels-toggle"));
    await waitFor(() => {
      expect(documentSnapshot().sheetObjects["object-1"]?.chart?.dataLabels)
        .toBe(true);
      expect(within(container).getByTestId("chart-data-label-object-1-0-0").textContent)
        .toBe("10.00");
    });

    await user.click(within(panel).getByTestId("chart-editor-gridlines-toggle"));
    await waitFor(() => {
      expect(documentSnapshot().sheetObjects["object-1"]?.chart?.showGridlines)
        .toBe(false);
      // The zero baseline stays; the dashed gridlines go away.
      expect(within(container).getByTestId("chart-axis-tick-object-1-0")).toBeTruthy();
      expect(within(container).queryByTestId("chart-axis-tick-object-1-1")).toBeNull();
    });

    await user.click(within(panel).getByTestId("chart-editor-category-axis-toggle"));
    await waitFor(() => {
      expect(within(container).queryByTestId("chart-category-object-1-0")).toBeNull();
    });

    await user.click(within(panel).getByTestId("chart-editor-value-axis-toggle"));
    await waitFor(() => {
      expect(within(container).queryByTestId("chart-value-label-object-1-0")).toBeNull();
    });

    // Undo restores the last toggle.
    await act(async () => {
      await undo();
    });
    await waitFor(() => {
      expect(within(container).getByTestId("chart-value-label-object-1-0")).toBeTruthy();
    });
  });

  it("positions chart legends and overlays them without reserving plot space", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Month");
      await setCellInput(0, 1, "A single unusually long revenue series");
      await setCellInput(0, 2, "Cost");
      await setCellInput(1, 0, "Jan");
      await setCellInput(1, 1, "10");
      await setCellInput(1, 2, "4");
      await setCellInput(2, 0, "Feb");
      await setCellInput(2, 1, "15");
      await setCellInput(2, 2, "6");
      setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
    });

    await user.click(within(container).getByRole("button", { name: "Insert chart" }));
    const panel = await within(container).findByTestId("chart-editor-panel");
    const layout = within(container).getByTestId("chart-legend-layout-object-1");
    const plot = within(container).getByTestId("chart-plot-layout-object-1");
    const legend = within(container).getByTestId("chart-legend-object-1");

    expect(layout.getAttribute("data-legend-position")).toBe("right");
    expect(layout.getAttribute("data-legend-overlay")).toBe("false");
    expect(Array.from(layout.children)).toEqual([plot, legend]);

    await user.click(within(panel).getByText("Legend & labels"));
    await user.selectOptions(
      within(panel).getByTestId("chart-editor-legend-position"),
      "top",
    );

    await waitFor(() => {
      expect(documentSnapshot().sheetObjects["object-1"]?.chart?.legend)
        .toMatchObject({ position: "top" });
      expect(layout.getAttribute("data-legend-position")).toBe("top");
      expect(Array.from(layout.children)).toEqual([
        within(container).getByTestId("chart-legend-object-1"),
        within(container).getByTestId("chart-plot-layout-object-1"),
      ]);
    });

    await user.click(within(panel).getByTestId("chart-editor-legend-overlay"));
    await waitFor(() => {
      expect(documentSnapshot().sheetObjects["object-1"]?.chart?.legend)
        .toMatchObject({ overlay: true, position: "top" });
      expect(layout.getAttribute("data-legend-overlay")).toBe("true");
      expect(
        within(container)
          .getByTestId("chart-legend-object-1")
          .getAttribute("data-overlay"),
      ).toBe("true");
      expect(Array.from(layout.children)).toEqual([
        within(container).getByTestId("chart-plot-layout-object-1"),
        within(container).getByTestId("chart-legend-object-1"),
      ]);
    });

    await user.selectOptions(
      within(panel).getByTestId("chart-editor-legend-position"),
      "left",
    );
    await waitFor(() => {
      expect(
        within(container)
          .getByTestId("chart-legend-object-1")
          .getAttribute("data-position"),
      ).toBe("left");
    });

    const typeSelect = within(panel).getByTestId("chart-editor-type-select");
    for (const type of ["bar", "line", "area", "pie", "doughnut", "scatter"]) {
      await user.selectOptions(typeSelect, type);
      await waitFor(() => {
        expect(
          within(container)
            .getByTestId("chart-render-object-1")
            .getAttribute("data-chart-kind"),
        ).toBe(type);
        expect(
          within(container)
            .getByTestId("chart-legend-object-1")
            .getAttribute("data-position"),
        ).toBe("left");
      });
    }
  });

  it("composes, formats, and positions chart data labels from the editor", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Month");
      await setCellInput(0, 1, "Sales");
      await setCellInput(0, 2, "Cost");
      await setCellInput(1, 0, "Jan");
      await setCellInput(1, 1, "10");
      await setCellInput(1, 2, "4");
      await setCellInput(2, 0, "Feb");
      await setCellInput(2, 1, "15");
      await setCellInput(2, 2, "6");
      setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
    });

    await user.click(within(container).getByRole("button", { name: "Insert chart" }));
    const panel = await within(container).findByTestId("chart-editor-panel");
    await user.click(within(panel).getByTestId("chart-editor-data-labels-toggle"));
    await user.click(within(panel).getByText("Legend & labels"));
    await user.click(within(panel).getByTestId("chart-editor-label-category"));
    await user.click(within(panel).getByTestId("chart-editor-label-series"));
    await user.click(within(panel).getByTestId("chart-editor-label-legend-key"));
    await user.selectOptions(
      within(panel).getByTestId("chart-editor-label-position"),
      "insideEnd",
    );
    const separator = within(panel).getByTestId("chart-editor-label-separator");
    await user.clear(separator);
    await user.type(separator, "\\n");
    fireEvent.blur(separator);
    // Number format is the shared picker; "Custom format" opens the code entry.
    expect(within(panel).queryByTestId("chart-editor-label-number-format")).toBeNull();
    await user.click(within(panel).getByTestId("chart-editor-label-number-format-picker"));
    await user.click(within(document.body).getByRole("menuitem", { name: /^Custom format/ }));
    const numberFormat = within(panel).getByTestId("chart-editor-label-number-format");
    await user.type(numberFormat, "$0.0");
    fireEvent.blur(numberFormat);

    await waitFor(() => {
      expect(documentSnapshot().sheetObjects["object-1"]?.chart)
        .toMatchObject({
          dataLabelOptions: {
            numberFormat: "$0.0",
            position: "insideEnd",
            separator: "\n",
            showCategoryName: true,
            showLegendKey: true,
            showSeriesName: true,
          },
          dataLabels: true,
        });
      const label = within(container).getByTestId("chart-data-label-object-1-0-0");
      expect(label.getAttribute("data-label-text")).toBe("Sales\nJan\n$10.0");
      expect(label.getAttribute("data-position")).toBe("insideEnd");
      expect(label.style.transform).toBe("translate(-50%, 0)");
      expect(within(label).getByTestId("chart-data-label-object-1-0-0-legend-key"))
        .toBeTruthy();
    });

    await user.selectOptions(
      within(panel).getByTestId("chart-editor-type-select"),
      "pie",
    );
    await user.click(within(panel).getByTestId("chart-editor-label-value"));
    await user.click(within(panel).getByTestId("chart-editor-label-series"));
    await user.click(within(panel).getByTestId("chart-editor-label-percentage"));
    await user.selectOptions(
      within(panel).getByTestId("chart-editor-label-position"),
      "callout",
    );
    const pieSeparator = within(panel).getByTestId("chart-editor-label-separator");
    await user.clear(pieSeparator);
    await user.type(pieSeparator, " · ");
    fireEvent.blur(pieSeparator);
    const percentageFormat = within(panel).getByTestId("chart-editor-label-number-format");
    await user.clear(percentageFormat);
    await user.type(percentageFormat, "0.0%");
    fireEvent.blur(percentageFormat);

    await waitFor(() => {
      const label = within(container).getByTestId("chart-data-label-object-1-0-0");
      expect(label.getAttribute("data-label-text")).toBe("Jan · 40.0%");
      expect(label.getAttribute("data-position")).toBe("callout");
      expect(within(container).getByTestId("chart-data-label-leader-object-1-0-0"))
        .toBeTruthy();
      expect(
        documentSnapshot()
          .sheetObjects["object-1"]?.chart?.dataLabelOptions,
      ).toMatchObject({
        numberFormat: "0.0%",
        position: "callout",
        separator: " · ",
        showCategoryName: true,
        showLegendKey: true,
        showPercentage: true,
        showSeriesName: false,
        showValue: false,
      });
    });
  });

  it("edits durable chart sources and advanced chart options", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Month");
      await setCellInput(0, 1, "Cost");
      await setCellInput(0, 2, "Revenue");
      await setCellInput(1, 0, "Jan");
      await setCellInput(1, 1, "4");
      await setCellInput(1, 2, "10");
      await setCellInput(2, 0, "Feb");
      await setCellInput(2, 1, "6");
      await setCellInput(2, 2, "15");
      await setCellInput(1, 3, "100");
      await setCellInput(2, 3, "250");
      await setCellInput(1, 4, "5");
      await setCellInput(2, 4, "8");
      setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
      await defineNamedRange("ChartData");
      await createTable();
      setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
    });

    await user.click(within(container).getByRole("button", { name: "Insert chart" }));
    const panel = await within(container).findByTestId("chart-editor-panel");
    const sourceKind = within(panel).getByTestId("chart-editor-source-kind-select");
    const table = Object.values(documentSnapshot().tables)[0]!;

    await user.selectOptions(sourceKind, "table");
    await waitFor(() => {
      expect(documentSnapshot().sheetObjects["object-1"]?.chart?.source)
        .toMatchObject({ kind: "table", tableId: table.id });
      expect(within(panel).getByTestId("chart-editor-source-table-select")).toBeTruthy();
    });

    await user.click(
      within(panel).getByTestId(`chart-editor-source-table-column-${table.columns[1]!.id}`),
    );
    await waitFor(() => {
      expect(documentSnapshot().sheetObjects["object-1"]?.chart?.source)
        .toMatchObject({
          columnIds: [table.columns[0]!.id, table.columns[2]!.id],
          kind: "table",
        });
    });

    await user.selectOptions(sourceKind, "namedRange");
    await waitFor(() => {
      expect(documentSnapshot().sheetObjects["object-1"]?.chart?.source)
        .toMatchObject({
          kind: "namedRange",
          name: "ChartData",
        });
    });

    await user.click(within(panel).getByTestId("chart-editor-series-toggle-0"));
    await user.selectOptions(within(panel).getByTestId("chart-editor-series-type-0"), "line");
    await user.selectOptions(within(panel).getByTestId("chart-editor-series-axis-0"), "secondary");
    const xValuesInput = within(panel).getByTestId("chart-editor-series-x-values-0");
    await user.type(xValuesInput, "D2:D3{Enter}");

    await waitFor(() => {
      expect(documentSnapshot().sheetObjects["object-1"]?.chart?.series?.[0])
        .toMatchObject({
          axisGroup: "secondary",
          chartType: "line",
          xValuesSource: {
            range: { start: { row: 1, col: 3 }, end: { row: 2, col: 3 } },
          },
        });
      expect(within(container).getByTestId("chart-render-object-1").getAttribute("data-chart-kind"))
        .toBe("combo");
      expect(within(container).getByTestId("chart-line-object-1-0").getAttribute("data-axis-group"))
        .toBe("secondary");
      expect(within(container).getByTestId("chart-bar-object-1-1-0").getAttribute("data-axis-group"))
        .toBe("primary");
      expect(within(container).getByTestId("chart-secondary-value-axis-object-1"))
        .toBeTruthy();
    });

    await user.click(within(panel).getByText("Axis options"));
    const minimumInput = within(panel).getByTestId("chart-editor-axis-minimum");
    await user.type(minimumInput, "0");
    fireEvent.blur(minimumInput);
    const maximumInput = within(panel).getByTestId("chart-editor-axis-maximum");
    await user.type(maximumInput, "20");
    fireEvent.blur(maximumInput);
    const secondaryMaximumInput = within(panel)
      .getByTestId("chart-editor-secondary-axis-maximum");
    await user.type(secondaryMaximumInput, "10");
    fireEvent.blur(secondaryMaximumInput);
    const secondaryMajorUnitInput = within(panel)
      .getByTestId("chart-editor-secondary-axis-major-unit");
    await user.type(secondaryMajorUnitInput, "5");
    fireEvent.blur(secondaryMajorUnitInput);
    const secondaryNumberFormat = within(panel)
      .getByTestId("chart-editor-secondary-axis-number-format");
    await user.type(secondaryNumberFormat, "0.0");
    fireEvent.blur(secondaryNumberFormat);
    await user.selectOptions(
      within(panel).getByTestId("chart-editor-secondary-axis-crossing-mode"),
      "maximum",
    );
    await user.click(
      within(panel).getByTestId("chart-editor-secondary-category-axis-toggle"),
    );
    const secondaryCategoryRotation = within(panel)
      .getByTestId("chart-editor-secondary-category-label-rotation");
    await user.type(secondaryCategoryRotation, "-45");
    fireEvent.blur(secondaryCategoryRotation);
    await user.click(
      within(panel).getByTestId("chart-editor-secondary-category-axis-reverse"),
    );

    await user.click(within(panel).getByText("Data & style"));
    await user.selectOptions(within(panel).getByTestId("chart-editor-blank-cell-mode"), "connect");
    await user.click(within(panel).getByTestId("chart-editor-include-hidden-rows"));
    await user.selectOptions(within(panel).getByTestId("chart-editor-palette"), "office");

    await waitFor(() => {
      expect(documentSnapshot().sheetObjects["object-1"]?.chart)
        .toMatchObject({
          axes: {
            primaryValue: { maximum: 20, minimum: 0 },
            secondaryCategory: {
              labelRotation: -45,
              position: "top",
              reverse: true,
            },
            secondaryValue: {
              crossesAt: "maximum",
              majorUnit: 5,
              maximum: 10,
              numberFormat: "0.0",
            },
          },
          dataOptions: {
            blankCellMode: "connect",
            includeHiddenRows: false,
          },
          style: {
            palette: ["#4472c4", "#ed7d31", "#a5a5a5", "#ffc000", "#5b9bd5", "#70ad47"],
          },
        });
      expect(
        within(container)
          .getByTestId("chart-secondary-value-label-object-1-2")
          .getAttribute("data-value"),
      ).toBe("10");
      expect(
        within(container)
          .getByTestId("chart-secondary-value-label-object-1-2")
          .textContent,
      ).toBe("10.0");
      expect(
        within(container)
          .getByTestId("chart-secondary-axis-crossing-object-1")
          .getAttribute("data-crossing-value"),
      ).toBe("10");
      expect(
        within(container)
          .getByTestId("chart-secondary-category-axis-object-1")
          .getAttribute("data-axis-position"),
      ).toBe("top");
      expect(
        within(container)
          .getByTestId("chart-secondary-category-object-1-0")
          .getAttribute("data-x-ratio"),
      ).toBe("0.75");
      expect(
        within(container).getByTestId("chart-point-object-1-0-0").style.left,
      ).toBe("75%");
    });

    await user.selectOptions(
      within(panel).getByTestId("chart-editor-series-type-0"),
      "scatter",
    );
    const secondaryXMinimum = await within(panel)
      .findByTestId("chart-editor-secondary-x-axis-minimum");
    await user.type(secondaryXMinimum, "100");
    fireEvent.blur(secondaryXMinimum);
    const secondaryXMaximum = within(panel)
      .getByTestId("chart-editor-secondary-x-axis-maximum");
    await user.type(secondaryXMaximum, "300");
    fireEvent.blur(secondaryXMaximum);
    const secondaryXMajorUnit = within(panel)
      .getByTestId("chart-editor-secondary-x-axis-major-unit");
    await user.type(secondaryXMajorUnit, "100");
    fireEvent.blur(secondaryXMajorUnit);

    await waitFor(() => {
      const scatterComboChart =
        documentSnapshot().sheetObjects["object-1"]?.chart;
      expect(scatterComboChart?.axes).toMatchObject({
        secondaryCategory: {
          majorUnit: 100,
          maximum: 300,
          minimum: 100,
        },
      });
      expect(scatterComboChart?.series?.[0]).toMatchObject({
        axisGroup: "secondary",
        chartType: "scatter",
      });
      expect(
        within(container)
          .getByTestId("chart-render-object-1")
          .getAttribute("data-has-secondary-x-axis"),
      ).toBe("true");
      expect(
        within(container)
          .getByTestId("chart-scatter-object-1-0")
          .getAttribute("data-axis-group"),
      ).toBe("secondary");
      expect(
        within(container)
          .getByTestId("chart-point-object-1-0-1")
          .getAttribute("data-x-value"),
      ).toBe("250");
      expect(
        within(container)
          .getByTestId("chart-secondary-x-value-label-object-1-2")
          .getAttribute("data-value"),
      ).toBe("300");
      expect(
        within(container).queryByTestId("chart-secondary-category-axis-object-1"),
      ).toBeNull();
    });

    await user.selectOptions(
      within(panel).getByTestId("chart-editor-series-type-0"),
      "line",
    );
    await user.selectOptions(
      within(panel).getByTestId("chart-editor-type-select"),
      "bar",
    );

    await waitFor(() => {
      const horizontalComboChart =
        documentSnapshot().sheetObjects["object-1"]?.chart;
      expect(horizontalComboChart?.type).toBe("bar");
      expect(horizontalComboChart?.series?.[0]).toMatchObject({
        axisGroup: "secondary",
        chartType: "line",
      });
      const horizontalCombo = within(container).getByTestId("chart-render-object-1");
      expect(horizontalCombo.getAttribute("data-chart-kind")).toBe("combo");
      expect(horizontalCombo.getAttribute("data-chart-base-kind")).toBe("bar");
      expect(horizontalCombo.getAttribute("data-combo-orientation")).toBe("horizontal");
      expect(
        within(container)
          .getByTestId("chart-line-object-1-0")
          .getAttribute("data-axis-group"),
      ).toBe("secondary");
      expect(
        within(container)
          .getByTestId("chart-bar-object-1-1-0")
          .getAttribute("data-axis-group"),
      ).toBe("primary");
      expect(
        within(container)
          .getByTestId("chart-category-axis-object-1")
          .getAttribute("data-axis-position"),
      ).toBe("left");
      expect(
        within(container)
          .getByTestId("chart-secondary-category-axis-object-1")
          .getAttribute("data-axis-position"),
      ).toBe("right");
      expect(
        within(container)
          .getByTestId("chart-secondary-value-axis-object-1")
          .getAttribute("data-axis-position"),
      ).toBe("top");
      expect(
        within(container).getByTestId("chart-point-object-1-0-0").style.left,
      ).toBe("40%");
      expect(
        within(container).getByTestId("chart-point-object-1-0-0").style.top,
      ).toBe("75%");
      expect(
        within(panel)
          .getByTestId("chart-editor-series-type-0")
          .querySelector('option[value="scatter"]'),
      ).toBeNull();
    });
  }, 10_000);

  it("renders formatted logarithmic axes and explicit crossing values", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "X");
      await setCellInput(0, 1, "Y");
      await setCellInput(1, 0, "1");
      await setCellInput(1, 1, "2");
      await setCellInput(2, 0, "10");
      await setCellInput(2, 1, "5");
      await setCellInput(3, 0, "1000");
      await setCellInput(3, 1, "8");
      setSelection({ row: 0, col: 0 }, { row: 3, col: 1 });
    });

    await user.click(within(container).getByRole("button", { name: "Insert chart" }));
    const panel = await within(container).findByTestId("chart-editor-panel");
    await user.click(within(panel).getByText("Axis options"));

    const minimum = within(panel).getByTestId("chart-editor-axis-minimum");
    await user.type(minimum, "1");
    fireEvent.blur(minimum);
    const maximum = within(panel).getByTestId("chart-editor-axis-maximum");
    await user.type(maximum, "1000");
    fireEvent.blur(maximum);
    const numberFormat = within(panel).getByTestId("chart-editor-axis-number-format");
    await user.type(numberFormat, "$0.0");
    fireEvent.blur(numberFormat);
    await user.click(within(panel).getByTestId("chart-editor-axis-logarithmic"));
    const logBase = await within(panel).findByTestId("chart-editor-axis-log-base");
    await user.type(logBase, "10");
    fireEvent.blur(logBase);
    await user.selectOptions(
      within(panel).getByTestId("chart-editor-axis-crossing-mode"),
      "custom",
    );
    const crossingValue = await within(panel)
      .findByTestId("chart-editor-axis-crossing-value");
    await user.clear(crossingValue);
    await user.type(crossingValue, "10");
    fireEvent.blur(crossingValue);

    await waitFor(() => {
      expect(documentSnapshot().sheetObjects["object-1"]?.chart?.axes)
        .toMatchObject({
          primaryValue: {
            crossesAt: 10,
            logarithmic: true,
            logBase: 10,
            maximum: 1000,
            minimum: 1,
            numberFormat: "$0.0",
          },
        });
      expect(
        within(container).getByTestId("chart-value-label-object-1-0").textContent,
      ).toBe("$1.0");
      const crossing = within(container).getByTestId("chart-axis-crossing-object-1");
      expect(crossing.getAttribute("data-axis-scale")).toBe("logarithmic");
      expect(crossing.getAttribute("data-crossing-value")).toBe("10");
      expect(
        within(container)
          .getByTestId("chart-bar-object-1-0-0")
          .getAttribute("data-direction"),
      ).toBe("negative");
    });

    await user.selectOptions(
      within(panel).getByTestId("chart-editor-type-select"),
      "scatter",
    );
    const xMinimum = await within(panel).findByTestId("chart-editor-primary-x-axis-minimum");
    await user.type(xMinimum, "1");
    fireEvent.blur(xMinimum);
    const xMaximum = within(panel).getByTestId("chart-editor-primary-x-axis-maximum");
    await user.type(xMaximum, "1000");
    fireEvent.blur(xMaximum);
    const xNumberFormat = within(panel)
      .getByTestId("chart-editor-primary-x-axis-number-format");
    await user.type(xNumberFormat, "0.0");
    fireEvent.blur(xNumberFormat);
    await user.click(
      within(panel).getByTestId("chart-editor-primary-x-axis-logarithmic"),
    );
    await user.selectOptions(
      within(panel).getByTestId("chart-editor-primary-x-axis-crossing-mode"),
      "custom",
    );
    const xCrossingValue = await within(panel)
      .findByTestId("chart-editor-primary-x-axis-crossing-value");
    await user.clear(xCrossingValue);
    await user.type(xCrossingValue, "10");
    fireEvent.blur(xCrossingValue);

    await waitFor(() => {
      expect(documentSnapshot().sheetObjects["object-1"]?.chart?.axes)
        .toMatchObject({
          primaryCategory: {
            crossesAt: 10,
            logarithmic: true,
            maximum: 1000,
            minimum: 1,
            numberFormat: "0.0",
          },
        });
      expect(
        within(container).getByTestId("chart-category-label-object-1-0").textContent,
      ).toBe("1.0");
      const xCrossing = within(container)
        .getByTestId("chart-x-axis-crossing-object-1");
      expect(xCrossing.getAttribute("data-axis-scale")).toBe("logarithmic");
      expect(xCrossing.getAttribute("data-crossing-value")).toBe("10");
      expect(
        within(container)
          .getByTestId("chart-point-object-1-0-1")
          .getAttribute("data-x-value"),
      ).toBe("10");
      expect(
        Number.parseFloat(
          within(container)
            .getByTestId("chart-point-object-1-0-1")
            .style.left,
        ) / 100,
      ).toBeCloseTo(1 / 3);
    });
  });

  it("accepts series value ranges longer than the category count and hints about the mismatch", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Month");
      await setCellInput(0, 1, "Revenue");
      await setCellInput(1, 0, "Jan");
      await setCellInput(1, 1, "10");
      await setCellInput(2, 0, "Feb");
      await setCellInput(2, 1, "15");
      await setCellInput(1, 4, "12");
      await setCellInput(2, 4, "18");
      await setCellInput(3, 4, "25");
      setSelection({ row: 0, col: 0 }, { row: 2, col: 1 });
    });

    await user.click(within(container).getByRole("button", { name: "Insert chart" }));
    const panel = await within(container).findByTestId("chart-editor-panel");

    await user.click(within(panel).getByTestId("chart-editor-series-add"));
    const valuesInput = within(panel).getByTestId("chart-editor-series-values-new");
    await user.click(valuesInput);
    await user.type(valuesInput, "E2:E4{Enter}");

    await waitFor(() => {
      const chart = documentSnapshot().sheetObjects["object-1"]?.chart;
      expect(chart?.series?.[1]).toMatchObject({
        valuesSource: {
          range: { start: { row: 1, col: 4 }, end: { row: 3, col: 4 } },
          sheetId: "sheet-1",
        },
      });
      // Extra values remain visible with generated category labels.
      expect(within(container).getByTestId("chart-bar-object-1-1-1").getAttribute("data-value"))
        .toBe("18");
      expect(within(container).getByTestId("chart-bar-object-1-1-2").getAttribute("data-value")).toBe("25");
      // The expanded series row explains the count mismatch without blocking.
      expect(within(panel).getByText("This range has 3 cells; the category source has 2 labels."))
        .toBeTruthy();
    });
  });

  it("adds an independent chart series with a live name-cell reference", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Month");
      await setCellInput(0, 1, "Revenue");
      await setCellInput(0, 2, "Cost");
      await setCellInput(1, 0, "Jan");
      await setCellInput(1, 1, "10");
      await setCellInput(1, 2, "4");
      await setCellInput(2, 0, "Feb");
      await setCellInput(2, 1, "15");
      await setCellInput(2, 2, "6");
      await setCellInput(0, 4, "Forecast");
      await setCellInput(1, 4, "12");
      await setCellInput(2, 4, "18");
      setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
    });

    await user.click(within(container).getByRole("button", { name: "Insert chart" }));
    const panel = await within(container).findByTestId("chart-editor-panel");

    // Adding a series immediately arms values picking for the pending series.
    await user.click(within(panel).getByTestId("chart-editor-series-add"));
    expect(within(panel).getByTestId("chart-editor-series-row-new")).toBeTruthy();
    await act(async () => {
      setSelection({ row: 1, col: 4 }, { row: 2, col: 4 });
    });
    await waitFor(() => {
      expect((within(panel).getByTestId("chart-editor-series-values-new") as HTMLInputElement).value)
        .toBe("E2:E3");
    });
    fireEvent.mouseUp(document.body);
    await user.click(within(panel).getByTestId("chart-editor-series-values-new-done"));

    await waitFor(() => {
      const chart = documentSnapshot().sheetObjects["object-1"]?.chart;
      expect(chart?.series).toEqual([
        { color: "#4285f4", sourceLine: {sheetId: "sheet-1", range: {start: {row: 1, col: 1}, end: {row: 2, col: 1}}} },
        { color: "#34a853", sourceLine: {sheetId: "sheet-1", range: {start: {row: 1, col: 2}, end: {row: 2, col: 2}}} },
        {
          color: "#fbbc04",
          name: "Series 3",
          valuesSource: {
            range: { start: { row: 1, col: 4 }, end: { row: 2, col: 4 } },
            sheetId: "sheet-1",
          },
        },
      ]);
      expect(within(panel).queryByTestId("chart-editor-series-row-new")).toBeNull();
      expect(within(container).getByTestId("chart-bar-object-1-2-1").getAttribute("data-value"))
        .toBe("18");
    });

    // Linking the series name to a cell replaces the typed name.
    await user.click(within(panel).getByTestId("chart-editor-series-name-pick-2"));
    await act(async () => {
      setSelection({ row: 0, col: 4 }, { row: 0, col: 4 });
    });
    fireEvent.mouseUp(document.body);
    await user.click(within(panel).getByTestId("chart-editor-series-name-2-done"));

    await waitFor(() => {
      const chart = documentSnapshot().sheetObjects["object-1"]?.chart;
      expect(chart?.series?.[2]).toEqual({
        color: "#fbbc04",
        nameSource: { cell: { row: 0, col: 4 }, sheetId: "sheet-1" },
        valuesSource: {
          range: { start: { row: 1, col: 4 }, end: { row: 2, col: 4 } },
          sheetId: "sheet-1",
        },
      });
      expect(within(panel).getByTestId("chart-editor-series-row-2").textContent)
        .toContain("Forecast");
    });

    await act(async () => {
      await setCellInput(0, 4, "Plan");
      await setCellInput(2, 4, "20");
    });
    await waitFor(() => {
      expect(within(panel).getByTestId("chart-editor-series-row-2").textContent)
        .toContain("Plan");
      expect(within(container).getByTestId("chart-bar-object-1-2-1").getAttribute("data-value"))
        .toBe("20");
    });
  });

  it("localizes color picker content with the display language", async () => {
    displayLanguage = "fr";
    const user = userEvent.setup();
    const { container } = mount();

    await act(async () => {
      await setCellInput(0, 0, "Bonjour");
    });

    clickCell(container, 0, 0);

    await user.click(within(container).getByRole("button", { name: "Couleur du texte" }));
    expect(within(container).getByRole("menu", { name: "Options de couleur du texte" })).toBeTruthy();
    expect(within(container).getByRole("menuitemradio", { name: "Utiliser la couleur du texte #34a853" })).toBeTruthy();
    expect(within(container).getByRole("button", { name: "Autres couleurs" })).toBeTruthy();
    expect(within(container).getByRole("button", { name: "Réinitialiser" })).toBeTruthy();

    fireEvent.change(within(container).getByTestId("text-color-more-input"), {
      target: { value: "#123456" },
    });

    await waitFor(() => {
      expect(documentSnapshot().customColors).toEqual(["#123456"]);
    });

    await user.click(within(container).getByRole("button", { name: "Couleur d'arrière-plan" }));
    expect(within(container).getByRole("menu", { name: "Options de couleur d'arrière-plan" })).toBeTruthy();
    expect(within(container).getByText("Couleurs personnalisées")).toBeTruthy();
    expect(
      within(container).getByRole("menuitemradio", { name: "Utiliser la couleur d'arrière-plan #123456" }),
    ).toBeTruthy();
  });
});

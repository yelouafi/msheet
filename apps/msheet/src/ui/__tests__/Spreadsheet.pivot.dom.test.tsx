// @vitest-environment jsdom

import { describe, expect, it, vi } from "vitest";
import { act, fireEvent, render, waitFor, within } from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import { useState } from "react";
import { Spreadsheet } from "../Spreadsheet";
import { PivotTableGridFieldMenu } from "../PivotTableGridFieldMenu";
import { type SpreadsheetPivotTableAxisFieldReadModel } from "../spreadsheet-ui-session";
import { resetSpreadsheetStore } from "../../store/spreadsheet-store";
import { getSpreadsheetRuntime } from "../../store/spreadsheet-runtime";
import { getSpreadsheetSessionRuntimeBinding } from "../../store/spreadsheet-session-runtime-binding";
import { getSpreadsheetStoreDebugSnapshot } from "../../../tests/spreadsheet-store-debug";
import { getActiveSheet, getCellData, redo, undo, setActiveCell, setCellInput, setSelection } from "../../test-utils/spreadsheet-test-commands";
import { DISPLAY_FORMAT_PERCENT_VALUE } from "@msheet/session";
import { buildDateSerial } from "@msheet/core/temporal";
import { unwrapCellValue } from "../../test-utils/cell-values";
import {
  createAutomaticPivot,
  defineNamedRange,
  dragPivotField,
  expectTabFocusContained,
  installMockBrowserClipboard,
  installSpreadsheetDomTestSetup,
  mockGridLayout,
  openPivotFieldActions,
  populateActivePivotWithAutomaticFields,
  rightClickCell,
} from "./spreadsheet-dom-test-harness";

describe("Spreadsheet DOM interactions: pivot", () => {
  installSpreadsheetDomTestSetup();
it("creates durable named-range and chart consumers from a PivotTable result", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({
      persistence: null,
      rows: 20,
      cols: 10,
      displayLanguage: "en",
    });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);

    act(() => {
      [
        ["Region", "Units", "Sales"],
        ["East", "2", "20"],
        ["West", "3", "30"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => {
          setCellInput(rowIndex, colIndex, value);
        });
      });
      setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
    });

    await user.click(within(container).getByRole("button", { name: "Insert PivotTable" }));
    const dialog = within(document.body).getByRole("dialog", {
      name: "Create PivotTable",
    });
    await user.click(within(dialog).getByTestId("create-pivot-table-submit"));
    await waitFor(() => {
      expect(getSpreadsheetRuntime().engine.getPivotTableResultState("pivot-table-1")?.region)
        .toBeDefined();
    });
    act(() => populateActivePivotWithAutomaticFields());

    const region = getSpreadsheetRuntime().engine
      .getPivotTableResultState("pivot-table-1")!.region!;
    act(() => {
      setSelection(region.range.start, region.range.end);
      expect(defineNamedRange("PivotReport")).toBe(true);
    });
    expect(getSpreadsheetStoreDebugSnapshot().namedRanges.PIVOTREPORT).toMatchObject({
      source: {
        kind: "pivotTableResult",
        pivotTableId: "pivot-table-1",
      },
    });

    await user.click(within(container).getByRole("button", { name: "Insert chart" }));
    const panel = await within(container).findByTestId("chart-editor-panel");
    expect(getSpreadsheetStoreDebugSnapshot().sheetObjects["sheet-object-1"]?.chart?.source)
      .toEqual({
        kind: "pivotTableResult",
        pivotTableId: "pivot-table-1",
        orientation: "columns",
      });
    expect(
      (within(panel).getByTestId("chart-editor-source-kind-select") as HTMLSelectElement).value,
    ).toBe("pivotTableResult");
    expect(
      (within(panel).getByTestId("chart-editor-source-pivot-table-select") as HTMLSelectElement)
        .value,
    ).toBe("pivot-table-1");
  });

  it("inserts a synchronized PivotChart with live field buttons", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({
      persistence: null,
      rows: 30,
      cols: 14,
      displayLanguage: "en",
    });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);

    act(() => {
      [
        ["Region", "Product", "Sales"],
        ["East", "Apples", "10"],
        ["East", "Pears", "20"],
        ["West", "Apples", "5"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => {
          setCellInput(rowIndex, colIndex, value);
        });
      });
      setSelection({ row: 0, col: 0 }, { row: 3, col: 2 });
    });

    await user.click(
      within(container).getByRole("button", { name: "Insert PivotTable" }),
    );
    await user.click(
      within(document.body).getByTestId("create-pivot-table-submit"),
    );
    await waitFor(() => {
      expect(within(container).getByTestId("pivot-table-field-list")).toBeTruthy();
    });
    act(() => populateActivePivotWithAutomaticFields());
    act(() => {
      const runtime = getSpreadsheetRuntime();
      const pivotTable = runtime.engine.getPivotTable("pivot-table-1");
      if (!pivotTable) throw new Error("Expected PivotTable.");
      const updated = runtime.engine.updatePivotTableDefinition(pivotTable.id, {
        ...pivotTable.definition,
        rowFieldIds: ["pivot-source-1:field:1"],
        columnFieldIds: [],
      });
      if (!updated.ok) throw new Error("Expected PivotTable field update.");
    });
    await user.click(
      within(container).getByRole("button", { name: "Insert PivotChart" }),
    );

    const pivotChart = await within(container).findByTestId(
      "pivot-chart-sheet-object-1",
    );
    expect(
      within(container).getByRole("complementary", { name: "PivotChart" }),
    ).toBeTruthy();
    expect(within(container).getByTestId("pivot-chart-managed-data")).toBeTruthy();
    expect(within(container).getByRole("button", { name: "Convert to regular chart" }))
      .toBeTruthy();
    expect(within(container).queryByTestId("chart-editor-source-kind-select"))
      .toBeNull();
    expect(within(container).queryByTestId("chart-editor-series-add"))
      .toBeNull();
    expect(getSpreadsheetRuntime().engine.getSheetObject("sheet-object-1")?.chart)
      .toMatchObject({
        pivotChart: true,
        source: { kind: "pivotTableResult", pivotTableId: "pivot-table-1" },
      });
    expect(getSpreadsheetRuntime().engine.getResolvedChartData("sheet-object-1"))
      .toMatchObject({
        categories: ["East", "West"],
        series: [{ name: "Sum of Sales", values: [30, 5] }],
      });
    expect(
      within(pivotChart).getByRole("button", {
        name: "Open Region in PivotTable1",
      }),
    ).toBeTruthy();
    expect(
      within(pivotChart).getByRole("button", {
        name: "Open Sum of Sales in PivotTable1",
      }),
    ).toBeTruthy();

    act(() => {
      const runtime = getSpreadsheetRuntime();
      const pivotTable = runtime.engine.getPivotTable("pivot-table-1");
      if (!pivotTable) throw new Error("Expected PivotTable.");
      const updated = runtime.engine.updatePivotTableDefinition(pivotTable.id, {
        ...pivotTable.definition,
        columnFieldIds: ["pivot-source-1:field:2"],
      });
      if (!updated.ok) throw new Error("Expected PivotTable field update.");
    });
    await waitFor(() => {
      expect(
        within(pivotChart).getByRole("button", {
          name: "Open Product in PivotTable1",
        }),
      ).toBeTruthy();
      expect(getSpreadsheetRuntime().engine.getResolvedChartData("sheet-object-1"))
        .toMatchObject({
          categories: ["East", "West"],
          series: [
            { name: "Apples", values: [10, 5] },
            { name: "Pears", values: [20, null] },
          ],
        });
    });

    fireEvent.click(
      within(pivotChart).getByRole("button", {
        name: "Open Region in PivotTable1",
      }),
    );
    await waitFor(() => {
      expect(getSpreadsheetRuntime().session.getState()).toMatchObject({
        selectedSheetObjectId: null,
        selection: { activeCell: { row: 0, col: 0 } },
      });
      expect(within(container).getByTestId("pivot-table-field-list")).toBeTruthy();
    });
  });

  it("inserts and operates a visible Pivot slicer with report connections", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({
      persistence: null,
      rows: 30,
      cols: 12,
      displayLanguage: "en",
    });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);

    act(() => {
      [
        ["Region", "Product", "Sales"],
        ["East", "Apples", "10"],
        ["East", "Pears", "20"],
        ["West", "Apples", "5"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => {
          setCellInput(rowIndex, colIndex, value);
        });
      });
      setSelection({ row: 0, col: 0 }, { row: 3, col: 2 });
    });

    await user.click(
      within(container).getByRole("button", { name: "Insert PivotTable" }),
    );
    await user.click(
      within(document.body).getByTestId("create-pivot-table-submit"),
    );
    await waitFor(() => {
      expect(within(container).getByTestId("pivot-table-field-list")).toBeTruthy();
    });

    const runtime = getSpreadsheetRuntime();
    const first = runtime.engine.getPivotTable("pivot-table-1");
    if (!first) throw new Error("Expected the first PivotTable.");
    const second = runtime.engine.createPivotTable({
      anchor: { row: 10, col: 0 },
      definition: first.definition,
      sheetId: first.sheetId,
      sourceId: first.sourceId,
    });
    expect(second.ok).toBe(true);

    await user.click(
      within(container).getByRole("button", { name: "Insert slicer" }),
    );
    const insertMenu = within(container).getByRole("menu", {
      name: "Insert slicer for PivotTable1",
    });
    await user.click(
      within(insertMenu).getByRole("menuitem", { name: "Region" }),
    );

    const slicer = await within(container).findByTestId(
      "pivot-slicer-sheet-object-1",
    );
    expect(
      within(slicer).getByRole("option", { name: "East, 2 items" })
        .getAttribute("aria-selected"),
    ).toBe("true");
    expect(
      within(slicer).getByRole("option", { name: "West, 1 item" })
        .getAttribute("aria-selected"),
    ).toBe("true");
    expect(
      within(container).getByTestId("sheet-object-sheet-object-1")
        .getAttribute("role"),
    ).toBe("group");
    fireEvent.keyDown(
      within(slicer).getByRole("option", { name: "East, 2 items" }),
      { key: "Delete" },
    );
    expect(runtime.engine.getSheetObject("sheet-object-1")).toBeDefined();

    fireEvent.click(
      within(slicer).getByRole("button", { name: "Report connections" }),
    );
    const connections = within(slicer).getByRole("menu", {
      name: "Report connections",
    });
    expect(
      within(connections)
        .getByRole("menuitemcheckbox", { name: "PivotTable1" })
        .getAttribute("aria-checked"),
    ).toBe("true");
    fireEvent.click(
      within(connections).getByRole("menuitemcheckbox", { name: "PivotTable2" }),
    );
    await waitFor(() => {
      expect(
        runtime.session.sheetObjects.getPivotSlicerReadModel()?.connections,
      ).toHaveLength(2);
    });

    fireEvent.click(
      within(slicer).getByRole("option", { name: "East, 2 items" }),
    );
    await waitFor(() => {
      expect(runtime.engine.getPivotTable("pivot-table-1")?.definition.filters)
        .toEqual([expect.objectContaining({ kind: "slicerItems", items: ["West"] })]);
      expect(runtime.engine.getPivotTable("pivot-table-2")?.definition.filters)
        .toEqual([expect.objectContaining({ kind: "slicerItems", items: ["West"] })]);
    });
    expect(within(slicer).getByText("1 of 2 selected")).toBeTruthy();

    fireEvent.click(
      within(slicer).getByRole("button", { name: "Clear slicer filter" }),
    );
    await waitFor(() => {
      expect(runtime.engine.getPivotTable("pivot-table-1")?.definition.filters)
        .toEqual([]);
      expect(runtime.engine.getPivotTable("pivot-table-2")?.definition.filters)
        .toEqual([]);
    });
  });

  it("inserts a Pivot timeline and filters a contiguous date interval", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({
      persistence: null,
      rows: 30,
      cols: 12,
      displayLanguage: "en",
    });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);

    act(() => {
      [
        ["Date", "Product", "Sales"],
        [String(buildDateSerial(2024, 1, 5)), "Apples", "10"],
        [String(buildDateSerial(2024, 2, 10)), "Pears", "20"],
        [String(buildDateSerial(2024, 4, 2)), "Apples", "30"],
        [String(buildDateSerial(2025, 1, 10)), "Pears", "40"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => {
          setCellInput(rowIndex, colIndex, value);
        });
      });
      getSpreadsheetRuntime().engine.formatCells(
        getActiveSheet().id,
        [1, 2, 3, 4].map((row) => ({ row, col: 0 })),
        { displayFormat: "yyyy-mm-dd" },
      );
      setSelection({ row: 0, col: 0 }, { row: 4, col: 2 });
    });

    await user.click(
      within(container).getByRole("button", { name: "Insert PivotTable" }),
    );
    await user.click(
      within(document.body).getByTestId("create-pivot-table-submit"),
    );
    await waitFor(() => {
      expect(within(container).getByTestId("pivot-table-field-list")).toBeTruthy();
    });

    await user.click(
      within(container).getByRole("button", { name: "Insert timeline" }),
    );
    const insertMenu = within(container).getByRole("menu", {
      name: "Insert timeline for PivotTable1",
    });
    expect(within(insertMenu).queryByRole("menuitem", { name: "Product" }))
      .toBeNull();
    await user.click(within(insertMenu).getByRole("menuitem", { name: "Date" }));

    const timeline = await within(container).findByTestId(
      "pivot-slicer-sheet-object-1",
    );
    const level = within(timeline).getByRole("combobox", {
      name: "Timeline interval",
    }) as HTMLSelectElement;
    expect(level.value).toBe("month");
    expect(within(timeline).getAllByRole("option")).toHaveLength(8);

    fireEvent.click(
      within(timeline).getByTestId(
        "pivot-timeline-bucket-sheet-object-1-month:2024-04",
      ),
    );
    await waitFor(() => {
      const readModel = getSpreadsheetRuntime()
        .session.sheetObjects.getPivotSlicerReadModel();
      expect(readModel?.timeline?.selectedStartBucketKey).toBe("month:2024-04");
      expect(readModel?.selectedMemberKeys).toHaveLength(1);
      expect(
        getSpreadsheetRuntime().engine.getPivotTable("pivot-table-1")
          ?.definition.filters,
      ).toEqual([expect.objectContaining({ kind: "slicerItems" })]);
    });

    fireEvent.click(
      within(timeline).getByTestId(
        "pivot-timeline-bucket-sheet-object-1-month:2025-01",
      ),
      { shiftKey: true },
    );
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime().session.sheetObjects
          .getPivotSlicerReadModel()?.selectedMemberKeys,
      ).toHaveLength(2);
    });

    fireEvent.change(level, { target: { value: "year" } });
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime().session.sheetObjects
          .getPivotSlicerReadModel()?.timeline?.level,
      ).toBe("year");
    });

    fireEvent.click(
      within(timeline).getByRole("button", { name: "Clear slicer filter" }),
    );
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime().engine.getPivotTable("pivot-table-1")
          ?.definition.filters,
      ).toEqual([]);
    });
  });

  it("creates a PivotTable and contains secondary filter-dialog keyboard focus", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({
      persistence: null,
      rows: 20,
      cols: 10,
      displayLanguage: "en",
    });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);
    const sourceSheet = getActiveSheet();

    act(() => {
      [
        ["Region", "Units", "Sales"],
        ["East", "2", "20"],
        ["West", "3", "30"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => {
          setCellInput(rowIndex, colIndex, value);
        });
      });
      [
        ["Sales", "Region", "Units"],
        ["70", "East", "7"],
        ["80", "West", "8"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => {
          setCellInput(rowIndex, colIndex + 4, value);
        });
      });
      setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
    });

    await user.click(
      within(container).getByRole("button", { name: "Insert PivotTable" }),
    );
    const dialog = within(document.body).getByRole("dialog", {
      name: "Create PivotTable",
    });
    expect(within(dialog).getByTestId("pivot-table-source").textContent)
      .toBe("=Sheet1!$A$1:$C$3");
    expect(within(dialog).queryByText("Initial field layout")).toBeNull();
    expect(within(dialog).queryByText("Region")).toBeNull();
    expect(within(dialog).queryByText("Units")).toBeNull();
    expect(within(dialog).queryByText("Sales")).toBeNull();
    expect(within(dialog).queryByText("Rows")).toBeNull();
    expect(within(dialog).queryByText("Values")).toBeNull();

    await user.click(
      within(dialog).getByTestId("create-pivot-table-submit"),
    );

    await waitFor(() => {
      expect(within(container).getAllByTestId("sheet-tab")).toHaveLength(2);
      expect(
        within(container).getByTestId("pivot-table-field-list"),
      ).toBeTruthy();
    });
    act(() => populateActivePivotWithAutomaticFields());

    const destinationSheet = getActiveSheet();
    expect(
      unwrapCellValue(getCellData(destinationSheet.id, 0, 0)?.value ?? null),
    ).toBe("Region");
    expect(
      unwrapCellValue(getCellData(destinationSheet.id, 1, 2)?.value ?? null),
    ).toBe(20);
    expect(
      (within(container).getByTestId("active-cell-label") as HTMLInputElement).value,
    ).toBe("A1");
    expect(
      within(container).getByTestId("pivot-table-grid-overlay"),
    ).toBeTruthy();
    expect(
      within(container).getAllByTestId("pivot-table-outline-frame"),
    ).not.toHaveLength(0);
    const getGridRegionHeader = () => within(container).getByTestId(
      "pivot-table-field-header-anchor-0-0",
    );
    act(() => {
      setActiveCell({ row: 1, col: 2 });
    });
    await waitFor(() => {
      expect(
        (within(container).getByTestId("active-cell-label") as HTMLInputElement).value,
      ).toBe("C2");
    });
    expect(getGridRegionHeader().getAttribute("aria-haspopup")).toBe("dialog");

    const fieldList = within(container).getByRole("complementary", {
      name: "PivotTable fields",
    });
    expect(within(fieldList).getAllByText("Region")).toHaveLength(2);
    expect(within(fieldList).getByText("Sum of Units")).toBeTruthy();
    expect(within(fieldList).getByText("Sum of Sales")).toBeTruthy();
    expect(
      within(fieldList).getByRole("heading", { name: "Filters" }),
    ).toBeTruthy();
    expect(
      within(fieldList).getByRole("heading", { name: "Columns" }),
    ).toBeTruthy();

    act(() => {
      getSpreadsheetRuntime().engine.setCellInput(sourceSheet.id, 1, 2, "25");
    });
    expect(
      unwrapCellValue(getCellData(destinationSheet.id, 1, 2)?.value ?? null),
    ).toBe(20);
    await user.click(
      within(fieldList).getByRole("button", { name: "PivotTable actions" }),
    );
    await user.click(
      within(document.body).getByRole("menuitem", { name: "Refresh" }),
    );
    await waitFor(() => {
      expect(
        unwrapCellValue(getCellData(destinationSheet.id, 1, 2)?.value ?? null),
      ).toBe(25);
      expect(
        within(document.body).queryByTestId("pivot-table-command-menu"),
      ).toBeNull();
    });

    await user.click(
      within(fieldList).getByRole("button", { name: "PivotTable actions" }),
    );
    const automaticRefresh = within(document.body).getByRole(
      "menuitemcheckbox",
      { name: "Refresh automatically when source changes" },
    );
    expect(automaticRefresh.getAttribute("aria-checked")).toBe("false");
    await user.click(automaticRefresh);
    await waitFor(() => {
      expect(
        Object.values(getSpreadsheetRuntime().engine.getPivotSources())[0]
          ?.refreshPolicy,
      ).toBe("onSourceChange");
    });

    act(() => {
      getSpreadsheetRuntime().engine.setCellInput(sourceSheet.id, 1, 2, "27");
    });
    await waitFor(() => {
      expect(
        unwrapCellValue(getCellData(destinationSheet.id, 1, 2)?.value ?? null),
      ).toBe(27);
    });

    await user.click(
      within(fieldList).getByRole("button", { name: "PivotTable actions" }),
    );
    const enabledAutomaticRefresh = within(document.body).getByRole(
      "menuitemcheckbox",
      { name: "Refresh automatically when source changes" },
    );
    expect(enabledAutomaticRefresh.getAttribute("aria-checked")).toBe("true");
    await user.click(enabledAutomaticRefresh);
    await waitFor(() => {
      expect(
        Object.values(getSpreadsheetRuntime().engine.getPivotSources())[0]
          ?.refreshPolicy,
      ).toBe("manual");
    });
    act(() => {
      getSpreadsheetRuntime().engine.setCellInput(sourceSheet.id, 1, 2, "25");
    });
    expect(
      unwrapCellValue(getCellData(destinationSheet.id, 1, 2)?.value ?? null),
    ).toBe(27);

    await user.click(
      within(fieldList).getByRole("button", { name: "PivotTable actions" }),
    );
    await user.click(
      within(document.body).getByRole("menuitem", { name: "Refresh All" }),
    );
    await waitFor(() => {
      expect(
        unwrapCellValue(getCellData(destinationSheet.id, 1, 2)?.value ?? null),
      ).toBe(25);
    });

    fireEvent.click(getGridRegionHeader());
    let gridFieldMenu = within(document.body).getByRole("dialog", {
      name: "Pivot field menu for Region",
    });
    expect(
      (within(container).getByTestId("active-cell-label") as HTMLInputElement).value,
    ).toBe("C2");
    await user.click(
      within(gridFieldMenu).getByTestId(
        "pivot-table-grid-sort-descending",
      ),
    );
    await waitFor(() => {
      expect(
        unwrapCellValue(getCellData(destinationSheet.id, 1, 0)?.value ?? null),
      ).toBe("West");
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable("pivot-table-1")
          ?.definition.sort,
      ).toEqual([{
        fieldId: "pivot-source-1:field:1",
        direction: "descending",
        by: { kind: "label" },
      }]);
      expect(getGridRegionHeader().dataset.sortDirection).toBe("descending");
      expect(
        within(document.body).queryByTestId("pivot-table-grid-field-menu"),
      ).toBeNull();
    });

    expect(getGridRegionHeader().dataset.filterActive).toBe("false");
    fireEvent.click(getGridRegionHeader());
    gridFieldMenu = within(document.body).getByRole("dialog", {
      name: "Pivot field menu for Region",
    });
    await user.selectOptions(
      within(gridFieldMenu).getByRole("combobox", {
        name: "Label Filters…",
      }),
      "beginsWith",
    );
    await waitFor(() => {
      expect(
        within(document.body).queryByTestId("pivot-table-grid-field-menu"),
      ).toBeNull();
    });
    const labelFilterDialog = within(document.body).getByRole("dialog", {
      name: "Label filter for Region",
    });
    expect(
      (within(labelFilterDialog).getByRole("combobox", {
        name: "Condition",
      }) as HTMLSelectElement).value,
    ).toBe("beginsWith");
    const labelFilterValue = within(labelFilterDialog).getByRole("textbox", {
      name: "Value",
    });
    await waitFor(() => {
      expect(document.activeElement).toBe(labelFilterValue);
    });
    await expectTabFocusContained(
      user,
      within(labelFilterDialog).getByRole("combobox", {
        name: "Condition",
      }),
      within(labelFilterDialog).getByRole("button", { name: "Cancel" }),
    );
    await user.type(
      labelFilterValue,
      "E",
    );
    await user.click(
      within(labelFilterDialog).getByTestId("pivot-table-label-filter-apply"),
    );
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable("pivot-table-1")
          ?.definition.filters,
      ).toEqual([expect.objectContaining({
        kind: "label",
        fieldId: "pivot-source-1:field:1",
        operator: "beginsWith",
        value: "E",
      })]);
      expect(
        unwrapCellValue(getCellData(destinationSheet.id, 1, 0)?.value ?? null),
      ).toBe("East");
      expect(getGridRegionHeader().dataset.filterActive).toBe("true");
      expect(
        within(document.body).queryByTestId(
          "pivot-table-label-filter-dialog",
        ),
      ).toBeNull();
    });

    fireEvent.click(getGridRegionHeader());
    gridFieldMenu = within(document.body).getByRole("dialog", {
      name: "Pivot field menu for Region",
    });
    await user.click(
      within(gridFieldMenu).getByTestId(
        "pivot-table-grid-clear-field-filter",
      ),
    );
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable("pivot-table-1")
          ?.definition.filters,
      ).toEqual([]);
      expect(
        unwrapCellValue(getCellData(destinationSheet.id, 1, 0)?.value ?? null),
      ).toBe("West");
      expect(getGridRegionHeader().dataset.filterActive).toBe("false");
      expect(
        within(document.body).queryByTestId("pivot-table-grid-field-menu"),
      ).toBeNull();
    });

    fireEvent.click(getGridRegionHeader());
    gridFieldMenu = within(document.body).getByRole("dialog", {
      name: "Pivot field menu for Region",
    });
    await user.selectOptions(
      within(gridFieldMenu).getByRole("combobox", {
        name: "Value Filters…",
      }),
      "value:greaterThan",
    );
    const valueFilterDialog = within(document.body).getByRole("dialog", {
      name: "Value filter for Region",
    });
    const valueFilterValue = within(valueFilterDialog).getByRole("textbox", {
      name: "Value",
    });
    await waitFor(() => {
      expect(document.activeElement).toBe(valueFilterValue);
    });
    await expectTabFocusContained(
      user,
      within(valueFilterDialog).getByRole("combobox", {
        name: "Value field",
      }),
      within(valueFilterDialog).getByRole("button", { name: "Cancel" }),
    );
    await user.selectOptions(
      within(valueFilterDialog).getByRole("combobox", {
        name: "Value field",
      }),
      "pivot-source-1:measure:2",
    );
    expect(
      (within(valueFilterDialog).getByRole("combobox", {
        name: "Condition",
      }) as HTMLSelectElement).value,
    ).toBe("greaterThan");
    await user.type(
      valueFilterValue,
      "25",
    );
    await user.click(
      within(valueFilterDialog).getByTestId("pivot-table-value-filter-apply"),
    );
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable("pivot-table-1")
          ?.definition.filters,
      ).toEqual([expect.objectContaining({
        kind: "value",
        fieldId: "pivot-source-1:field:1",
        measureId: "pivot-source-1:measure:2",
        operator: "greaterThan",
      })]);
      expect(
        unwrapCellValue(getCellData(destinationSheet.id, 1, 0)?.value ?? null),
      ).toBe("West");
      expect(
        unwrapCellValue(getCellData(destinationSheet.id, 2, 0)?.value ?? null),
      ).toBe("Grand Total");
      expect(getGridRegionHeader().dataset.filterActive).toBe("true");
      expect(
        within(document.body).queryByTestId(
          "pivot-table-value-filter-dialog",
        ),
      ).toBeNull();
    });

    fireEvent.click(getGridRegionHeader());
    gridFieldMenu = within(document.body).getByRole("dialog", {
      name: "Pivot field menu for Region",
    });
    await user.click(
      within(gridFieldMenu).getByTestId(
        "pivot-table-grid-clear-field-filter",
      ),
    );
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable("pivot-table-1")
          ?.definition.filters,
      ).toEqual([]);
      expect(
        unwrapCellValue(getCellData(destinationSheet.id, 1, 0)?.value ?? null),
      ).toBe("West");
      expect(getGridRegionHeader().dataset.filterActive).toBe("false");
    });

    fireEvent.click(getGridRegionHeader());
    gridFieldMenu = within(document.body).getByRole("dialog", {
      name: "Pivot field menu for Region",
    });
    await user.selectOptions(
      within(gridFieldMenu).getByRole("combobox", {
        name: "Value Filters…",
      }),
      "rank:bottom",
    );
    const rankFilterDialog = within(document.body).getByRole("dialog", {
      name: "Top 10 filter for Region",
    });
    expect(
      (within(rankFilterDialog).getByRole("combobox", {
        name: "Top or bottom",
      }) as HTMLSelectElement).value,
    ).toBe("bottom");
    const rankCount = within(rankFilterDialog).getByRole("spinbutton", {
      name: "Number of items",
    });
    await waitFor(() => {
      expect(document.activeElement).toBe(rankCount);
    });
    await expectTabFocusContained(
      user,
      within(rankFilterDialog).getByRole("combobox", {
        name: "Top or bottom",
      }),
      within(rankFilterDialog).getByTestId("pivot-table-rank-filter-apply"),
    );
    await user.clear(rankCount);
    await user.type(rankCount, "1");
    await user.selectOptions(
      within(rankFilterDialog).getByRole("combobox", {
        name: "Value field",
      }),
      "pivot-source-1:measure:2",
    );
    await user.click(
      within(rankFilterDialog).getByTestId("pivot-table-rank-filter-apply"),
    );
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable("pivot-table-1")
          ?.definition.filters,
      ).toEqual([expect.objectContaining({
        kind: "rank",
        fieldId: "pivot-source-1:field:1",
        measureId: "pivot-source-1:measure:2",
        direction: "bottom",
        count: 1,
      })]);
      expect(
        unwrapCellValue(getCellData(destinationSheet.id, 1, 0)?.value ?? null),
      ).toBe("East");
      expect(
        unwrapCellValue(getCellData(destinationSheet.id, 2, 0)?.value ?? null),
      ).toBe("Grand Total");
      expect(
        unwrapCellValue(getCellData(destinationSheet.id, 2, 2)?.value ?? null),
      ).toBe(25);
      expect(getGridRegionHeader().dataset.filterActive).toBe("true");
      expect(
        within(document.body).queryByTestId("pivot-table-rank-filter-dialog"),
      ).toBeNull();
    });

    fireEvent.click(getGridRegionHeader());
    gridFieldMenu = within(document.body).getByRole("dialog", {
      name: "Pivot field menu for Region",
    });
    await user.click(
      within(gridFieldMenu).getByTestId(
        "pivot-table-grid-clear-field-filter",
      ),
    );
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable("pivot-table-1")
          ?.definition.filters,
      ).toEqual([]);
      expect(
        unwrapCellValue(getCellData(destinationSheet.id, 1, 0)?.value ?? null),
      ).toBe("West");
      expect(getGridRegionHeader().dataset.filterActive).toBe("false");
    });

    fireEvent.click(getGridRegionHeader());
    gridFieldMenu = within(document.body).getByRole("dialog", {
      name: "Pivot field menu for Region",
    });
    expect(
      within(gridFieldMenu).getByPlaceholderText("Search values"),
    ).toBeTruthy();
    const eastMember = within(gridFieldMenu).getByTestId(
      "pivot-table-grid-filter-member-0",
    );
    await user.click(within(eastMember).getByRole("checkbox"));
    await user.click(
      within(gridFieldMenu).getByTestId("pivot-table-grid-filter-apply"),
    );
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable("pivot-table-1")
          ?.definition.filters,
      ).toEqual([expect.objectContaining({
        kind: "axisItems",
        fieldId: "pivot-source-1:field:1",
        mode: "include",
        items: ["West"],
      })]);
      expect(
        unwrapCellValue(getCellData(destinationSheet.id, 1, 0)?.value ?? null),
      ).toBe("West");
      expect(
        unwrapCellValue(getCellData(destinationSheet.id, 2, 0)?.value ?? null),
      ).toBe("Grand Total");
      expect(getGridRegionHeader().dataset.filterActive).toBe("true");
      const filtersArea = within(fieldList).getByRole("heading", {
        name: "Filters",
      }).closest("section")!;
      expect(
        within(filtersArea).queryByTestId(/pivot-area-item-/),
      ).toBeNull();
    });

    fireEvent.click(getGridRegionHeader());
    gridFieldMenu = within(document.body).getByRole("dialog", {
      name: "Pivot field menu for Region",
    });
    await user.click(
      within(gridFieldMenu).getByTestId(
        "pivot-table-grid-clear-field-filter",
      ),
    );
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable("pivot-table-1")
          ?.definition.filters,
      ).toEqual([]);
      expect(getGridRegionHeader().dataset.filterActive).toBe("false");
    });

    dragPivotField(
      within(fieldList).getByTestId(
        "pivot-drag-item-pivot-source-1:field:1",
      ),
      within(fieldList).getByTestId("pivot-area-columns"),
    );
    await waitFor(() => {
      const columnsArea = within(fieldList).getByRole("heading", {
        name: "Columns",
      })
        .closest("section")!;
      const rowsArea = within(fieldList).getByRole("heading", { name: "Rows" })
        .closest("section")!;
      expect(within(columnsArea).getByText("Region")).toBeTruthy();
      expect(within(rowsArea).queryByText("Region")).toBeNull();
    });

    dragPivotField(
      within(fieldList).getByTestId(
        "pivot-drag-item-pivot-source-1:measure:2",
      ),
      within(fieldList).getByTestId(
        "pivot-area-item-pivot-source-1:measure:1",
      ),
    );
    const valuesArea = within(fieldList).getByRole("heading", { name: "Values" })
      .closest("section")!;
    await waitFor(() => {
      expect(valuesArea.textContent!.indexOf("Sum of Sales"))
        .toBeLessThan(valuesArea.textContent!.indexOf("Sum of Units"));
    });

    let fieldActionsMenu = await openPivotFieldActions(
      user,
      fieldList,
      "pivot-source-1:measure:2",
    );
    await user.click(
      within(fieldActionsMenu).getByRole("menuitem", {
        name: "Value Field Settings for Sum of Sales",
      }),
    );
    const valueFieldSettings = within(document.body).getByRole("dialog", {
      name: "Value Field Settings",
    });
    const customName = within(valueFieldSettings).getByRole("textbox", {
      name: "Custom name",
    });
    const saveValueSettings = within(valueFieldSettings).getByRole("button", {
      name: "Save",
    });
    await waitFor(() => {
      expect(document.activeElement).toBe(customName);
    });
    await user.tab({ shift: true });
    expect(document.activeElement).toBe(saveValueSettings);
    await user.tab();
    expect(document.activeElement).toBe(customName);
    expect((customName as HTMLInputElement).value).toBe("Sum of Sales");
    await user.clear(customName);
    await user.click(
      within(valueFieldSettings).getByTestId(
        "pivot-table-measure-caption-submit",
      ),
    );
    expect(within(valueFieldSettings).getByRole("alert").textContent).toBe(
      "Enter a value-field name between 1 and 255 characters.",
    );
    await user.type(customName, "Net Sales");
    await user.click(
      within(valueFieldSettings).getByTestId(
        "pivot-table-measure-display-format-button",
      ),
    );
    const numberFormatMenu = within(document.body).getByRole("menu", {
      name: "Number format options",
    });
    await user.click(
      within(numberFormatMenu).getByRole("menuitemradio", {
        name: /^Currency\$/,
      }),
    );
    await user.click(
      within(valueFieldSettings).getByTestId(
        "pivot-table-measure-caption-submit",
      ),
    );
    await waitFor(() => {
      expect(within(fieldList).getByText("Net Sales")).toBeTruthy();
      expect(
        within(document.body).queryByTestId(
          "pivot-table-value-field-settings-dialog",
        ),
      ).toBeNull();
    });
    expect(
      getSpreadsheetRuntime()
        .engine.getPivotTable("pivot-table-1")
        ?.definition.measures.find((measure) => measure.caption === "Net Sales")
        ?.displayFormat,
    ).toBe("$#,##0.00");

    fieldActionsMenu = await openPivotFieldActions(
      user,
      fieldList,
      "pivot-source-1:measure:2",
    );
    await user.click(
      within(fieldActionsMenu).getByRole("menuitem", {
        name: "Value Field Settings for Net Sales",
      }),
    );
    const customFormatSettings = within(document.body).getByRole("dialog", {
      name: "Value Field Settings",
    });
    await user.click(
      within(customFormatSettings).getByTestId(
        "pivot-table-measure-display-format-button",
      ),
    );
    await user.click(
      within(document.body).getByRole("menuitem", {
        name: "Custom format ...",
      }),
    );
    const customFormatInput = within(customFormatSettings).getByRole(
      "textbox",
      { name: "Format pattern" },
    );
    await user.clear(customFormatInput);
    await user.type(customFormatInput, "#,##0.000");
    await user.click(
      within(customFormatSettings).getByTestId(
        "pivot-table-measure-caption-submit",
      ),
    );
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable("pivot-table-1")
          ?.definition.measures.find(
            (measure) => measure.caption === "Net Sales",
          )
          ?.displayFormat,
      ).toBe("#,##0.000");
    });

    expect(
      within(fieldList).queryByRole("combobox", {
        name: "Summarize Net Sales by",
      }),
    ).toBeNull();
    const configureNetSales = within(fieldList).getByTestId(
      "pivot-configure-pivot-source-1:measure:2",
    );
    expect(configureNetSales.getAttribute("aria-expanded")).toBe("false");
    await user.click(configureNetSales);
    expect(configureNetSales.getAttribute("aria-expanded")).toBe("true");
    await user.selectOptions(
      within(fieldList).getByRole("combobox", {
        name: "Summarize Net Sales by",
      }),
      "average",
    );
    await waitFor(() => {
      expect(within(fieldList).getByText("Net Sales")).toBeTruthy();
      expect(within(fieldList).queryByText("Average of Sales")).toBeNull();
    });

    dragPivotField(
      within(fieldList).getByTestId(
        "pivot-drag-field-pivot-source-1:field:1",
      ),
      within(fieldList).getByTestId("pivot-area-filters"),
    );
    await waitFor(() => {
      const filtersArea = within(fieldList).getByRole("heading", {
        name: "Filters",
      })
        .closest("section")!;
      expect(within(filtersArea).getByText("Region")).toBeTruthy();
    });

    const filtersArea = within(fieldList).getByRole("heading", {
      name: "Filters",
    })
      .closest("section")!;
    const regionActionsButton = within(filtersArea).getByTestId(
      "pivot-actions-pivot-table-1:filter:1",
    );
    const gridFilterButton = within(container).getByTestId(
      "pivot-table-filter-anchor-pivot-table-1:filter:1",
    );
    await user.click(gridFilterButton);
    expect(
      getSpreadsheetRuntime()
        .session.pivotTables.getActiveGridFilterMenuTarget(),
    ).toEqual({
      fieldId: "pivot-source-1:field:1",
      filterId: "pivot-table-1:filter:1",
      pivotTableId: "pivot-table-1",
    });
    let filterDialog = within(document.body).getByRole("dialog", {
      name: "Filter Region",
    });
    const filterSearch = within(filterDialog).getByRole("searchbox", {
      name: "Search Region values",
    });
    await user.type(filterSearch, "West");
    expect(within(filterDialog).getByLabelText("West")).toBeTruthy();
    expect(within(filterDialog).queryByLabelText("East")).toBeNull();
    await user.clear(filterSearch);
    await user.click(within(filterDialog).getByLabelText("West"));
    await user.click(
      within(filterDialog).getByTestId("pivot-table-filter-apply"),
    );
    await waitFor(() => {
      expect(
        within(document.body).queryByTestId("pivot-table-filter-menu"),
      ).toBeNull();
      expect(regionActionsButton.dataset.filterActive).toBe("true");
      expect(gridFilterButton.dataset.filterActive).toBe("true");
      expect(
        getSpreadsheetRuntime()
          .session.pivotTables.getActiveGridFilterMenuTarget(),
      ).toBeNull();
    });

    act(() => {
      getSpreadsheetRuntime().engine.setCellInput(
        destinationSheet.id,
        0,
        5,
        "BLOCK",
      );
    });
    await user.click(gridFilterButton);
    filterDialog = within(document.body).getByRole("dialog", {
      name: "Filter Region",
    });
    await user.click(
      within(filterDialog).getByRole("button", { name: "Clear filter" }),
    );
    expect(within(filterDialog).getByRole("alert").textContent).toBe(
      "The PivotTable field layout could not be updated.",
    );
    expect(
      within(document.body).getByTestId("pivot-table-filter-menu"),
    ).toBeTruthy();
    act(() => {
      getSpreadsheetRuntime().engine.setCellInput(
        destinationSheet.id,
        0,
        5,
        "",
      );
    });
    await user.click(
      within(filterDialog).getByRole("button", { name: "Cancel" }),
    );
    expect(
      getSpreadsheetRuntime()
        .session.pivotTables.getActiveGridFilterMenuTarget(),
    ).toBeNull();

    fieldActionsMenu = await openPivotFieldActions(
      user,
      filtersArea,
      "pivot-table-1:filter:1",
    );
    await user.click(
      within(fieldActionsMenu).getByRole("menuitem", {
        name: "Filter Region",
      }),
    );
    filterDialog = within(document.body).getByRole("dialog", {
      name: "Filter Region",
    });
    expect(
      (within(filterDialog).getByLabelText("East") as HTMLInputElement).checked,
    ).toBe(true);
    expect(
      (within(filterDialog).getByLabelText("West") as HTMLInputElement).checked,
    ).toBe(false);
    await user.click(
      within(filterDialog).getByRole("button", { name: "Clear filter" }),
    );
    await waitFor(() => {
      expect(regionActionsButton.dataset.filterActive).toBe("false");
    });

    fieldActionsMenu = await openPivotFieldActions(
      user,
      filtersArea,
      "pivot-table-1:filter:1",
    );
    await user.click(
      within(fieldActionsMenu).getByRole("menuitem", {
        name: "Remove Region",
      }),
    );
    await waitFor(() => {
      expect(within(filtersArea).queryByText("Region")).toBeNull();
    });

    fieldActionsMenu = await openPivotFieldActions(
      user,
      fieldList,
      "pivot-source-1:measure:1",
    );
    await user.click(
      within(fieldActionsMenu).getByRole("menuitem", {
        name: "Remove Sum of Units",
      }),
    );
    await waitFor(() => {
      expect(within(fieldList).queryByText("Sum of Units")).toBeNull();
    });
    fieldActionsMenu = await openPivotFieldActions(
      user,
      fieldList,
      "pivot-source-1:measure:2",
    );
    expect(
      (within(fieldActionsMenu).getByRole("menuitem", {
        name: "Remove Net Sales",
      }) as HTMLButtonElement).disabled,
    ).toBe(false);

    await user.click(
      within(fieldList).getByRole("button", { name: "PivotTable actions" }),
    );
    await user.click(
      within(document.body).getByRole("menuitem", {
        name: "Change Data Source…",
      }),
    );
    const changeSourceDialog = within(document.body).getByRole("dialog", {
      name: "Change PivotTable Data Source",
    });
    expect(
      (within(changeSourceDialog).getByRole("combobox", {
        name: "Source worksheet",
      }) as HTMLSelectElement).value,
    ).toBe(sourceSheet.id);
    const sourceRange = within(changeSourceDialog).getByRole("textbox", {
      name: "Source range",
    });
    expect((sourceRange as HTMLInputElement).value).toBe("A1:C3");
    await user.clear(sourceRange);
    await user.click(
      within(changeSourceDialog).getByTestId(
        "change-pivot-table-source-submit",
      ),
    );
    expect(within(changeSourceDialog).getByRole("alert").textContent).toBe(
      "Choose a worksheet range with valid, unique headers and at least one data row.",
    );
    expect(
      Object.values(
        getSpreadsheetRuntime().engine.getPivotSources(),
      )[0],
    ).toMatchObject({
      kind: "range",
      range: {
        start: { row: 0, col: 0 },
        end: { row: 2, col: 2 },
      },
    });
    await user.type(sourceRange, "E1:G3");
    await user.click(
      within(changeSourceDialog).getByTestId(
        "change-pivot-table-source-submit",
      ),
    );
    await waitFor(() => {
      expect(
        within(document.body).queryByTestId(
          "change-pivot-table-source-dialog",
        ),
      ).toBeNull();
      expect(
        within(fieldList).getByText("=Sheet1!$E$1:$G$3"),
      ).toBeTruthy();
    });
    expect(
      Object.values(
        getSpreadsheetRuntime().engine.getPivotSources(),
      )[0],
    ).toMatchObject({
      kind: "range",
      sheetId: sourceSheet.id,
      range: {
        start: { row: 0, col: 4 },
        end: { row: 2, col: 6 },
      },
      fieldIds: [
        "pivot-source-1:field:3",
        "pivot-source-1:field:1",
        "pivot-source-1:field:2",
      ],
    });

    const confirmDelete = vi.spyOn(window, "confirm").mockReturnValue(true);
    await user.click(
      within(fieldList).getByRole("button", { name: "PivotTable actions" }),
    );
    await user.click(
      within(document.body).getByRole("menuitem", {
        name: "Delete PivotTable",
      }),
    );
    expect(confirmDelete).toHaveBeenCalledWith(
      "Delete \"PivotTable1\"? You can undo this action.",
    );
    await waitFor(() => {
      expect(
        within(container).queryByTestId("pivot-table-field-list"),
      ).toBeNull();
      expect(getCellData(destinationSheet.id, 0, 0)).toBeUndefined();
    });

    act(() => undo());
    await waitFor(() => {
      expect(
        within(container).getByTestId("pivot-table-field-list"),
      ).toBeTruthy();
      expect(
        Object.values(
          getSpreadsheetRuntime().engine.getPivotSources(),
        )[0],
      ).toMatchObject({
        kind: "range",
        range: {
          start: { row: 0, col: 4 },
          end: { row: 2, col: 6 },
        },
      });
    });

    act(() => redo());
    await waitFor(() => {
      expect(
        within(container).queryByTestId("pivot-table-field-list"),
      ).toBeNull();
      expect(getCellData(destinationSheet.id, 0, 0)).toBeUndefined();
    });
  }, 10_000);

  it("contains PivotTable field-menu focus, restores its trigger, and explains active conditions", async () => {
    const user = userEvent.setup();
    const pivotTableId = "pivot-table-focus-test";
    const fieldId = "field-region";
    const measureId = "measure-sales";
    const axisField: SpreadsheetPivotTableAxisFieldReadModel = {
      clearFiltersCommand: {
        kind: "clearPivotTableFieldFilters",
        pivotTableId,
        fieldId,
      },
      isFiltered: true,
      sortOptionId: "none",
      sortOptions: [{
        id: "none",
        kind: "none",
        command: {
          kind: "clearPivotTableFieldSort",
          pivotTableId,
          fieldId,
        },
      }, {
        id: "label:ascending",
        kind: "label",
        direction: "ascending",
        command: {
          kind: "setPivotTableFieldSort",
          pivotTableId,
          fieldId,
          direction: "ascending",
          by: { kind: "label" },
        },
      }, {
        id: "label:descending",
        kind: "label",
        direction: "descending",
        command: {
          kind: "setPivotTableFieldSort",
          pivotTableId,
          fieldId,
          direction: "descending",
          by: { kind: "label" },
        },
      }],
      labelFilter: {
        isActive: true,
        operator: "beginsWith",
        value: "E",
        applyCommand: {
          kind: "setPivotTableFieldLabelFilter",
          pivotTableId,
          fieldId,
          operator: "beginsWith",
          value: "E",
        },
        clearCommand: {
          kind: "clearPivotTableFieldLabelFilter",
          pivotTableId,
          fieldId,
        },
      },
      valueFilter: {
        isActive: true,
        measureId,
        measures: [{ id: measureId, label: "Sum of Sales" }],
        operator: "between",
        value: "20",
        secondValue: "40",
        applyCommand: {
          kind: "setPivotTableFieldValueFilter",
          pivotTableId,
          fieldId,
          measureId,
          operator: "between",
          value: "20",
          secondValue: "40",
        },
        clearCommand: {
          kind: "clearPivotTableFieldValueFilter",
          pivotTableId,
          fieldId,
        },
      },
      rankFilter: {
        isActive: true,
        measureId,
        measures: [{ id: measureId, label: "Sum of Sales" }],
        direction: "bottom",
        count: 3,
        applyCommand: {
          kind: "setPivotTableFieldRankFilter",
          pivotTableId,
          fieldId,
          measureId,
          direction: "bottom",
          count: "3",
        },
        clearCommand: {
          kind: "clearPivotTableFieldRankFilter",
          pivotTableId,
          fieldId,
        },
      },
    };

    function FieldMenuFocusHarness() {
      const [open, setOpen] = useState(false);
      return (
        <>
          <button
            type="button"
            data-testid="pivot-field-menu-focus-trigger"
            onClick={() => setOpen(true)}
          >
            Region menu
          </button>
          {open ? (
            <PivotTableGridFieldMenu
              anchorRect={new DOMRect(40, 40, 20, 20)}
              axisField={axisField}
              fieldLabel="Region"
              onClose={() => setOpen(false)}
              onCommand={() => {
                throw new Error("No command expected in focus test");
              }}
              onOpenLabelFilter={() => {}}
              onOpenRankFilter={() => {}}
              onOpenValueFilter={() => {}}
            />
          ) : null}
        </>
      );
    }

    const { container } = render(<FieldMenuFocusHarness />);
    const trigger = within(container).getByTestId(
      "pivot-field-menu-focus-trigger",
    );
    await user.click(trigger);
    const menu = within(document.body).getByRole("dialog", {
      name: "Pivot field menu for Region",
    });
    const firstControl = within(menu).getByTestId(
      "pivot-table-grid-sort-ascending",
    );
    const lastControl = within(menu).getByTestId(
      "pivot-table-grid-filter-cancel",
    );

    await waitFor(() => {
      expect(document.activeElement).toBe(firstControl);
    });
    expect(menu.getAttribute("aria-modal")).toBe("true");
    expect(
      within(menu).getByTestId("pivot-table-grid-label-filter-summary")
        .textContent,
    ).toBe("Label: Begins with “E”");
    expect(
      within(menu).getByTestId("pivot-table-grid-value-filter-summary")
        .textContent,
    ).toBe("Value: Sum of Sales · Between 20 and 40");
    expect(
      within(menu).getByTestId("pivot-table-grid-rank-filter-summary")
        .textContent,
    ).toBe("Rank: Bottom 3 items · Sum of Sales");

    lastControl.focus();
    await user.tab();
    expect(document.activeElement).toBe(firstControl);
    await user.tab({ shift: true });
    expect(document.activeElement).toBe(lastControl);

    await user.keyboard("{Escape}");
    await waitFor(() => {
      expect(
        within(document.body).queryByTestId(
          "pivot-table-grid-field-menu",
        ),
      ).toBeNull();
      expect(document.activeElement).toBe(trigger);
    });
  });

  it("adds and configures another instance of a field in PivotTable Values", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({
      persistence: null,
      rows: 20,
      cols: 10,
      displayLanguage: "en",
    });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);
    let pivotTableId = "";
    let destinationSheetId = "";

    act(() => {
      [
        ["Region", "Units", "Sales"],
        ["East", "2", "20"],
        ["West", "3", "30"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => {
          setCellInput(rowIndex, colIndex, value);
        });
      });
      setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
      const created = createAutomaticPivot();
      if (!created.ok) throw new Error("Expected PivotTable creation");
      pivotTableId = created.pivotTable.id;
      destinationSheetId = created.pivotTable.sheetId;
    });

    const fieldList = await within(container).findByRole("complementary", {
      name: "PivotTable fields",
    });
    const addSales = within(fieldList).getByTestId(
      "pivot-add-pivot-source-1:field:3",
    );
    expect(
      within(addSales).getByRole("option", {
        name: "Values (add another)",
      }),
    ).toBeTruthy();

    await user.selectOptions(addSales, "values");
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable(pivotTableId)
          ?.definition.measures,
      ).toMatchObject([
        { id: "pivot-source-1:measure:1", caption: "Sum of Units" },
        { id: "pivot-source-1:measure:2", caption: "Sum of Sales" },
        { id: "pivot-source-1:measure:3", caption: "Sum of Sales2" },
      ]);
      expect(
        unwrapCellValue(
          getCellData(destinationSheetId, 0, 3)?.value ?? null,
        ),
      ).toBe("Sum of Sales2");
      expect(
        unwrapCellValue(
          getCellData(destinationSheetId, 1, 3)?.value ?? null,
        ),
      ).toBe(20);
    });

    const fieldActionsMenu = await openPivotFieldActions(
      user,
      fieldList,
      "pivot-source-1:measure:3",
    );
    await user.click(
      within(fieldActionsMenu).getByRole("menuitem", {
        name: "Value Field Settings for Sum of Sales2",
      }),
    );
    const settings = within(document.body).getByRole("dialog", {
      name: "Value Field Settings",
    });
    const customName = within(settings).getByRole("textbox", {
      name: "Custom name",
    });
    await user.clear(customName);
    await user.type(customName, "Sum of Sales");
    await user.click(
      within(settings).getByTestId("pivot-table-measure-caption-submit"),
    );
    expect((await within(settings).findByRole("alert")).textContent).toBe(
      "Use a unique value-field name.",
    );

    const showValuesAs = within(settings).getByRole("combobox", {
      name: "Show values as",
    }) as HTMLSelectElement;
    expect(showValuesAs.value).toBe("normal");
    expect(within(showValuesAs).getByRole("option", {
      name: "% of Grand Total",
    })).toBeTruthy();
    expect(within(showValuesAs).getByRole("option", {
      name: "% of Row Total",
    })).toBeTruthy();
    expect(within(showValuesAs).getByRole("option", {
      name: "% of Column Total",
    })).toBeTruthy();
    expect(within(showValuesAs).getByRole("option", {
      name: "% of Parent Row Total",
    })).toBeTruthy();
    expect(within(showValuesAs).getByRole("option", {
      name: "% of Parent Column Total",
    })).toBeTruthy();
    expect(within(showValuesAs).getByRole("option", {
      name: "Difference From",
    })).toBeTruthy();
    expect(within(showValuesAs).getByRole("option", {
      name: "% Difference From",
    })).toBeTruthy();
    expect(within(showValuesAs).getByRole("option", {
      name: "Running Total",
    })).toBeTruthy();
    expect(within(showValuesAs).getByRole("option", {
      name: "% Running Total",
    })).toBeTruthy();
    expect(within(showValuesAs).getByRole("option", {
      name: "Rank Smallest to Largest",
    })).toBeTruthy();
    expect(within(showValuesAs).getByRole("option", {
      name: "Rank Largest to Smallest",
    })).toBeTruthy();
    await user.selectOptions(showValuesAs, "percentOfRowTotal");
    expect(
      within(settings).getByTestId(
        "pivot-table-measure-display-format-button",
      ).textContent,
    ).toContain("Percent");
    await user.selectOptions(showValuesAs, "normal");
    expect(
      within(settings).getByTestId(
        "pivot-table-measure-display-format-button",
      ).textContent,
    ).toContain("Percent");
    await user.selectOptions(showValuesAs, "differenceFrom");
    const baseField = within(settings).getByRole("combobox", {
      name: "Base field",
    }) as HTMLSelectElement;
    expect(baseField.value).toBe("pivot-source-1:field:1");
    expect(within(baseField).getByRole("option", {
      name: "Region",
    })).toBeTruthy();
    const baseItem = within(settings).getByRole("combobox", {
      name: "Base item",
    }) as HTMLSelectElement;
    expect(baseItem.value).toBe("previous");
    expect(within(baseItem).getByRole("option", {
      name: "(previous)",
    })).toBeTruthy();
    expect(within(baseItem).getByRole("option", {
      name: "(next)",
    })).toBeTruthy();
    expect(within(baseItem).getByRole("option", {
      name: "East",
    })).toBeTruthy();
    expect(within(baseItem).getByRole("option", {
      name: "West",
    })).toBeTruthy();
    await user.selectOptions(showValuesAs, "percentDifferenceFrom");
    expect(showValuesAs.value).toBe("percentDifferenceFrom");
    expect(within(settings).getByRole("combobox", {
      name: "Base field",
    })).toBeTruthy();
    expect(
      within(settings).getByTestId(
        "pivot-table-measure-display-format-button",
      ).textContent,
    ).toContain("Percent");
    await user.selectOptions(showValuesAs, "runningTotal");
    expect(showValuesAs.value).toBe("runningTotal");
    expect(within(settings).getByRole("combobox", {
      name: "Base field",
    })).toBeTruthy();
    expect(within(settings).queryByRole("combobox", {
      name: "Base item",
    })).toBeNull();
    await user.selectOptions(showValuesAs, "percentRunningTotal");
    expect(showValuesAs.value).toBe("percentRunningTotal");
    expect(within(settings).getByRole("combobox", {
      name: "Base field",
    })).toBeTruthy();
    expect(within(settings).queryByRole("combobox", {
      name: "Base item",
    })).toBeNull();
    expect(
      within(settings).getByTestId(
        "pivot-table-measure-display-format-button",
      ).textContent,
    ).toContain("Percent");
    await user.selectOptions(showValuesAs, "rankSmallestToLargest");
    expect(showValuesAs.value).toBe("rankSmallestToLargest");
    expect(within(settings).getByRole("combobox", {
      name: "Base field",
    })).toBeTruthy();
    expect(within(settings).queryByRole("combobox", {
      name: "Base item",
    })).toBeNull();
    await user.selectOptions(showValuesAs, "rankLargestToSmallest");
    expect(showValuesAs.value).toBe("rankLargestToSmallest");
    expect(within(settings).getByRole("combobox", {
      name: "Base field",
    })).toBeTruthy();
    expect(within(settings).queryByRole("combobox", {
      name: "Base item",
    })).toBeNull();
    await user.selectOptions(showValuesAs, "percentOfParentRowTotal");
    expect(within(settings).queryByRole("combobox", {
      name: "Base field",
    })).toBeNull();

    await user.clear(customName);
    await user.type(customName, "% of Parent Row Total");
    await user.click(
      within(settings).getByTestId("pivot-table-measure-caption-submit"),
    );
    await waitFor(() => {
      expect(
        within(document.body).queryByTestId(
          "pivot-table-value-field-settings-dialog",
        ),
      ).toBeNull();
      expect(within(fieldList).getByText("Sum of Sales")).toBeTruthy();
      expect(
        within(fieldList).getByText("% of Parent Row Total"),
      ).toBeTruthy();
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable(pivotTableId)
          ?.definition.measures[2],
      ).toMatchObject({
        id: "pivot-source-1:measure:3",
        caption: "% of Parent Row Total",
        displayFormat: DISPLAY_FORMAT_PERCENT_VALUE,
        valueCalculation: { kind: "percentOfParentRowTotal" },
      });
      expect(
        unwrapCellValue(
          getCellData(destinationSheetId, 1, 2)?.value ?? null,
        ),
      ).toBe(20);
      expect(
        unwrapCellValue(
          getCellData(destinationSheetId, 1, 3)?.value ?? null,
        ),
      ).toBeCloseTo(0.4);
      expect(
        getCellData(destinationSheetId, 1, 3)?.format?.displayFormat,
      ).toBe(DISPLAY_FORMAT_PERCENT_VALUE);
    });

    act(() => undo());
    await waitFor(() => {
      expect(within(fieldList).getByText("Sum of Sales2")).toBeTruthy();
      expect(
        unwrapCellValue(
          getCellData(destinationSheetId, 1, 3)?.value ?? null,
        ),
      ).toBe(20);
    });
    act(() => undo());
    await waitFor(() => {
      expect(within(fieldList).queryByText("Sum of Sales2")).toBeNull();
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable(pivotTableId)
          ?.definition.measures,
      ).toHaveLength(2);
    });
  });

  it("controls PivotTable grand totals from the field panel with undo and redo", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({
      persistence: null,
      rows: 20,
      cols: 10,
      displayLanguage: "en",
    });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);
    let pivotTableId = "";
    let destinationSheetId = "";

    act(() => {
      [
        ["Region", "Units", "Sales"],
        ["East", "2", "20"],
        ["West", "3", "30"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => {
          setCellInput(rowIndex, colIndex, value);
        });
      });
      setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
      const created = createAutomaticPivot();
      if (!created.ok) throw new Error("Expected PivotTable creation");
      pivotTableId = created.pivotTable.id;
      destinationSheetId = created.pivotTable.sheetId;
    });

    const fieldList = await within(container).findByRole("complementary", {
      name: "PivotTable fields",
    });
    const grandTotalMode = within(fieldList).getByRole("combobox", {
      name: "Grand totals",
    }) as HTMLSelectElement;
    expect(grandTotalMode.value).toBe("rowsAndColumns");
    expect(
      unwrapCellValue(getCellData(destinationSheetId, 3, 0)?.value ?? null),
    ).toBe("Grand Total");

    await user.selectOptions(grandTotalMode, "off");
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable(pivotTableId)
          ?.definition.grandTotalMode,
      ).toBe("off");
      expect(getCellData(destinationSheetId, 3, 0)).toBeUndefined();
      expect(grandTotalMode.value).toBe("off");
    });

    act(() => undo());
    await waitFor(() => {
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 3, 0)?.value ?? null),
      ).toBe("Grand Total");
      expect(grandTotalMode.value).toBe("rowsAndColumns");
    });

    act(() => redo());
    await waitFor(() => {
      expect(getCellData(destinationSheetId, 3, 0)).toBeUndefined();
      expect(grandTotalMode.value).toBe("off");
    });
  });

  it("applies PivotTable style presets and banding from the field panel", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({
      persistence: null,
      rows: 20,
      cols: 10,
      displayLanguage: "en",
    });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);
    let pivotTableId = "";

    act(() => {
      [
        ["Region", "Units", "Sales"],
        ["East", "2", "20"],
        ["West", "3", "30"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => {
          setCellInput(rowIndex, colIndex, value);
        });
      });
      setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
      const created = createAutomaticPivot();
      if (!created.ok) throw new Error("Expected PivotTable creation");
      pivotTableId = created.pivotTable.id;
    });

    const fieldList = await within(container).findByRole("complementary", {
      name: "PivotTable fields",
    });
    const lightGreen = within(fieldList).getByRole("radio", {
      name: "Light green",
    });
    const mediumGreen = within(fieldList).getByRole("radio", {
      name: "Medium green",
    });
    const bandedColumns = within(fieldList).getByRole("checkbox", {
      name: "Banded columns",
    }) as HTMLInputElement;
    expect(lightGreen.getAttribute("aria-checked")).toBe("true");
    expect(bandedColumns.checked).toBe(false);

    await user.click(mediumGreen);
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable(pivotTableId)
          ?.definition.style?.styleId,
      ).toBe("mediumGreen");
      expect(mediumGreen.getAttribute("aria-checked")).toBe("true");
    });

    await user.click(bandedColumns);
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable(pivotTableId)
          ?.definition.style?.bandedColumns,
      ).toBe(true);
      expect(bandedColumns.checked).toBe(true);
    });

    await user.click(within(fieldList).getByRole("radio", { name: "None" }));
    await waitFor(() => {
      expect(bandedColumns.disabled).toBe(true);
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable(pivotTableId)
          ?.definition.style?.styleId,
      ).toBe("none");
    });

    act(() => undo());
    await waitFor(() => {
      expect(mediumGreen.getAttribute("aria-checked")).toBe("true");
      expect(bandedColumns.disabled).toBe(false);
      expect(bandedColumns.checked).toBe(true);
    });
  });

  it("copies displayed PivotTable results through toolbar and context-menu clipboard bridges", async () => {
    const user = userEvent.setup();
    const { clipboard, restore } = installMockBrowserClipboard();
    resetSpreadsheetStore({
      persistence: null,
      rows: 20,
      cols: 10,
      displayLanguage: "en",
    });
    mockGridLayout();

    try {
      const { container } = render(<Spreadsheet />);
      let pivotTableId = "";
      act(() => {
        [
          ["Region", "Units", "Sales"],
          ["East", "2", "20"],
          ["West", "3", "30"],
        ].forEach((row, rowIndex) => {
          row.forEach((value, colIndex) => {
            setCellInput(rowIndex, colIndex, value);
          });
        });
        setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
        const created = createAutomaticPivot();
        if (!created.ok) throw new Error("Expected PivotTable creation");
        pivotTableId = created.pivotTable.id;
        const pivotTable = getSpreadsheetRuntime()
          .engine.getPivotTable(pivotTableId)!;
        const formatted = getSpreadsheetRuntime()
          .engine.updatePivotTableDefinition(pivotTableId, {
            ...pivotTable.definition,
            measures: pivotTable.definition.measures.map((measure, index) => (
              index === 1
                ? { ...measure, displayFormat: "0.00" }
                : measure
            )),
          });
        if (!formatted.ok) throw new Error("Expected PivotTable formatting");
        setSelection({ row: 0, col: 0 }, { row: 3, col: 2 });
      });

      const expectedText = [
        "Region\tSum of Units\tSum of Sales",
        "East\t2\t20.00",
        "West\t3\t30.00",
        "Grand Total\t5\t50.00",
      ].join("\n");
      await user.click(within(container).getByTitle("Copy"));
      expect(clipboard.writeText).toHaveBeenLastCalledWith(expectedText);
      expect(
        getSpreadsheetStoreDebugSnapshot()
          .clipboard?.cells["1,2"]?.materializedValue,
      ).toMatchObject({
        source: {
          kind: "number",
          fractionDigits: 0,
          isPercent: false,
        },
      });

      act(() => {
        setSelection({ row: 0, col: 0 }, { row: 3, col: 2 });
      });
      rightClickCell(container, 1, 1);
      await user.click(
        within(document.body).getByRole("menuitem", { name: "Copy" }),
      );
      expect(clipboard.writeText).toHaveBeenLastCalledWith(expectedText);
      expect(clipboard.writeText).toHaveBeenCalledTimes(2);
    } finally {
      restore();
    }
  });

  it("switches PivotTable report layouts from the field panel with undo and redo", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({
      persistence: null,
      rows: 20,
      cols: 10,
      displayLanguage: "en",
    });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);
    let pivotTableId = "";
    let destinationSheetId = "";

    act(() => {
      [
        ["Region", "City", "Sales"],
        ["East", "Boston", "20"],
        ["West", "Miami", "30"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => {
          setCellInput(rowIndex, colIndex, value);
        });
      });
      setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
      const created = createAutomaticPivot();
      if (!created.ok) throw new Error("Expected PivotTable creation");
      pivotTableId = created.pivotTable.id;
      destinationSheetId = created.pivotTable.sheetId;
    });

    const fieldList = await within(container).findByRole("complementary", {
      name: "PivotTable fields",
    });
    const reportLayout = within(fieldList).getByRole("combobox", {
      name: "Report layout",
    }) as HTMLSelectElement;
    expect(reportLayout.value).toBe("tabular");
    expect(
      getSpreadsheetRuntime()
        .engine.getPivotTableResultState(pivotTableId)
        ?.layout,
    ).toMatchObject({ width: 3, height: 4 });
    expect(
      unwrapCellValue(getCellData(destinationSheetId, 1, 1)?.value ?? null),
    ).toBe("Boston");

    await user.selectOptions(reportLayout, "compact");
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable(pivotTableId)
          ?.definition.reportLayout,
      ).toBe("compact");
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTableResultState(pivotTableId)
          ?.layout,
      ).toMatchObject({ width: 2, height: 6 });
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 0, 0)?.value ?? null),
      ).toBe("Row Labels");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 1, 0)?.value ?? null),
      ).toBe("East");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
      ).toBe("Boston");
      expect(getCellData(destinationSheetId, 2, 0)?.format?.indent).toBe(3);
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 1)?.value ?? null),
      ).toBe(20);
      expect(reportLayout.value).toBe("compact");
    });

    await user.selectOptions(reportLayout, "outline");
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTableResultState(pivotTableId)
          ?.layout,
      ).toMatchObject({ width: 3, height: 6 });
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
      ).toBeNull();
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 1)?.value ?? null),
      ).toBe("Boston");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 2)?.value ?? null),
      ).toBe(20);
      expect(reportLayout.value).toBe("outline");
    });

    act(() => undo());
    await waitFor(() => {
      expect(reportLayout.value).toBe("compact");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
      ).toBe("Boston");
      expect(getCellData(destinationSheetId, 2, 0)?.format?.indent).toBe(3);
    });

    act(() => redo());
    await waitFor(() => {
      expect(reportLayout.value).toBe("outline");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 1)?.value ?? null),
      ).toBe("Boston");
    });
  });

  it("controls repeated PivotTable item labels from the field panel", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({
      persistence: null,
      rows: 20,
      cols: 10,
      displayLanguage: "en",
    });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);
    let pivotTableId = "";
    let destinationSheetId = "";

    act(() => {
      [
        ["Region", "City", "Sales"],
        ["East", "Boston", "20"],
        ["East", "Cambridge", "10"],
        ["West", "Miami", "30"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => {
          setCellInput(rowIndex, colIndex, value);
        });
      });
      setSelection({ row: 0, col: 0 }, { row: 3, col: 2 });
      const created = createAutomaticPivot();
      if (!created.ok) throw new Error("Expected PivotTable creation");
      pivotTableId = created.pivotTable.id;
      destinationSheetId = created.pivotTable.sheetId;
    });

    const fieldList = await within(container).findByRole("complementary", {
      name: "PivotTable fields",
    });
    const itemLabels = within(fieldList).getByRole("combobox", {
      name: "Item labels",
    }) as HTMLSelectElement;
    const reportLayout = within(fieldList).getByRole("combobox", {
      name: "Report layout",
    }) as HTMLSelectElement;
    expect(itemLabels.value).toBe("repeat");
    expect(itemLabels.disabled).toBe(false);
    expect(
      unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
    ).toBe("East");

    await user.selectOptions(itemLabels, "doNotRepeat");
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable(pivotTableId)
          ?.definition.repeatItemLabels,
      ).toBe(false);
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
      ).toBeNull();
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 1)?.value ?? null),
      ).toBe("Cambridge");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 2)?.value ?? null),
      ).toBe(10);
      expect(itemLabels.value).toBe("doNotRepeat");
    });

    act(() => undo());
    await waitFor(() => {
      expect(itemLabels.value).toBe("repeat");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
      ).toBe("East");
    });
    act(() => redo());
    await waitFor(() => {
      expect(itemLabels.value).toBe("doNotRepeat");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
      ).toBeNull();
    });

    await user.selectOptions(reportLayout, "compact");
    await waitFor(() => {
      expect(itemLabels.disabled).toBe(true);
      expect(itemLabels.value).toBe("doNotRepeat");
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable(pivotTableId)
          ?.definition.repeatItemLabels,
      ).toBe(false);
    });

    await user.selectOptions(reportLayout, "tabular");
    await waitFor(() => {
      expect(itemLabels.disabled).toBe(false);
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
      ).toBeNull();
    });
  });

  it("expands and collapses PivotTable row members from grid cells", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({
      persistence: null,
      rows: 20,
      cols: 10,
      displayLanguage: "en",
    });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);
    let pivotTableId = "";
    let destinationSheetId = "";
    let eastId = "";

    act(() => {
      [
        ["Region", "City", "Sales"],
        ["East", "Boston", "20"],
        ["East", "Cambridge", "10"],
        ["West", "Miami", "30"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => {
          setCellInput(rowIndex, colIndex, value);
        });
      });
      setSelection({ row: 0, col: 0 }, { row: 3, col: 2 });
      const created = createAutomaticPivot();
      if (!created.ok) throw new Error("Expected PivotTable creation");
      pivotTableId = created.pivotTable.id;
      destinationSheetId = created.pivotTable.sheetId;
      eastId = getSpreadsheetRuntime()
        .engine.getPivotTableResultState(pivotTableId)
        ?.result?.rowTree[0]?.id ?? "";
    });

    const collapseEast = await within(container).findByRole("button", {
      name: "Collapse East",
    });
    expect(collapseEast.getAttribute("aria-expanded")).toBe("true");
    expect(collapseEast.getAttribute("data-member-axis")).toBe("row");
    expect(
      getSpreadsheetRuntime()
        .engine.getPivotTableResultState(pivotTableId)
        ?.region?.range.end,
    ).toEqual({ row: 4, col: 2 });
    expect(
      unwrapCellValue(getCellData(destinationSheetId, 2, 1)?.value ?? null),
    ).toBe("Cambridge");

    await user.click(collapseEast);
    const expandEast = await within(container).findByRole("button", {
      name: "Expand East",
    });
    await waitFor(() => {
      expect(expandEast.getAttribute("aria-expanded")).toBe("false");
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable(pivotTableId)
          ?.definition.collapsedRowMemberIds,
      ).toEqual([eastId]);
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTableResultState(pivotTableId)
          ?.region?.range.end,
      ).toEqual({ row: 3, col: 2 });
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 1, 0)?.value ?? null),
      ).toBe("East");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 1, 1)?.value ?? null),
      ).toBeNull();
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 1, 2)?.value ?? null),
      ).toBe(30);
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
      ).toBe("West");
    });

    act(() => undo());
    await within(container).findByRole("button", { name: "Collapse East" });
    await waitFor(() => {
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 1)?.value ?? null),
      ).toBe("Cambridge");
    });

    act(() => redo());
    const redoExpandEast = await within(container).findByRole("button", {
      name: "Expand East",
    });
    await user.click(redoExpandEast);
    await within(container).findByRole("button", { name: "Collapse East" });
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable(pivotTableId)
          ?.definition.collapsedRowMemberIds,
      ).toEqual([]);
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 1)?.value ?? null),
      ).toBe("Cambridge");
    });
  });

  it("shows PivotTable details from the cell menu on a new worksheet", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({
      persistence: null,
      rows: 20,
      cols: 10,
      displayLanguage: "en",
    });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);
    let pivotSheetId = "";

    act(() => {
      [
        ["Region", "Sales"],
        ["East", "10"],
        ["West", "20"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => setCellInput(rowIndex, colIndex, value));
      });
      setSelection({ row: 0, col: 0 }, { row: 2, col: 1 });
      const created = createAutomaticPivot();
      if (!created.ok) throw new Error("Expected PivotTable creation");
      pivotSheetId = created.pivotTable.sheetId;
    });

    rightClickCell(container, 3, 1);
    const menu = within(document.body).getByRole("menu", {
      name: "Cell actions",
    });
    const showDetails = within(menu).getByRole("menuitem", {
      name: "Show Details",
    });
    expect(
      within(menu)
        .getByTestId("grid-context-menu-show-pivot-details")
        .querySelector("svg[aria-hidden='true']"),
    ).toBeTruthy();
    await user.click(showDetails);

    let detailsSheetId = "";
    await waitFor(() => {
      detailsSheetId = getActiveSheet().id;
      expect(detailsSheetId).not.toBe(pivotSheetId);
      expect(unwrapCellValue(getCellData(detailsSheetId, 0, 0)?.value ?? null))
        .toBe("Region");
      expect(unwrapCellValue(getCellData(detailsSheetId, 0, 1)?.value ?? null))
        .toBe("Sales");
      expect(unwrapCellValue(getCellData(detailsSheetId, 1, 0)?.value ?? null))
        .toBe("East");
      expect(unwrapCellValue(getCellData(detailsSheetId, 2, 1)?.value ?? null))
        .toBe(20);
    });

    act(() => undo());
    expect(getSpreadsheetRuntime().engine.getState().sheets[detailsSheetId])
      .toBeUndefined();
  });

  it("selects PivotTable labels, values, and the entire report from the cell menu", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({
      persistence: null,
      rows: 20,
      cols: 10,
      displayLanguage: "en",
    });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);

    act(() => {
      [
        ["Region", "Units", "Sales"],
        ["East", "2", "20"],
        ["West", "3", "30"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => setCellInput(rowIndex, colIndex, value));
      });
      setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
      const created = createAutomaticPivot();
      if (!created.ok) throw new Error("Expected PivotTable creation");
    });

    async function selectPivotTarget(row: number, col: number, target: string) {
      rightClickCell(container, row, col);
      const menu = within(document.body).getByRole("menu", { name: "Cell actions" });
      const select = within(menu).getByRole("menuitem", { name: "Select" });
      expect(select.getAttribute("aria-haspopup")).toBe("true");
      await user.click(select);
      const submenu = await within(document.body).findByRole("menu", {
        name: "PivotTable selection",
      });
      await user.click(within(submenu).getByRole("menuitem", { name: target }));
    }

    await selectPivotTarget(1, 2, "Values");
    expect(getSpreadsheetSessionRuntimeBinding().session.getState().selection).toEqual({
      activeCell: { row: 1, col: 2 },
      ranges: [{ start: { row: 1, col: 1 }, end: { row: 3, col: 2 } }],
    });

    await selectPivotTarget(1, 0, "Labels");
    expect(getSpreadsheetSessionRuntimeBinding().session.getState().selection).toEqual({
      activeCell: { row: 1, col: 0 },
      ranges: [
        { start: { row: 0, col: 0 }, end: { row: 0, col: 2 } },
        { start: { row: 1, col: 0 }, end: { row: 3, col: 0 } },
      ],
    });

    await selectPivotTarget(1, 0, "Entire PivotTable");
    expect(getSpreadsheetSessionRuntimeBinding().session.getState().selection).toEqual({
      activeCell: { row: 1, col: 0 },
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 3, col: 2 } }],
    });
  });

  it("groups and ungroups selected PivotTable members from the cell menu", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({
      persistence: null,
      rows: 20,
      cols: 10,
      displayLanguage: "en",
    });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);
    let pivotTableId = "";
    let destinationSheetId = "";

    act(() => {
      [
        ["Region", "Sales"],
        ["East", "10"],
        ["North", "20"],
        ["South", "30"],
        ["West", "40"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => {
          setCellInput(rowIndex, colIndex, value);
        });
      });
      setSelection({ row: 0, col: 0 }, { row: 4, col: 1 });
      const created = createAutomaticPivot();
      if (!created.ok) throw new Error("Expected PivotTable creation");
      pivotTableId = created.pivotTable.id;
      destinationSheetId = created.pivotTable.sheetId;
      setSelection({ row: 1, col: 0 }, { row: 2, col: 0 });
    });

    rightClickCell(container, 1, 0);
    let menu = within(document.body).getByRole("menu", {
      name: "Cell actions",
    });
    const group = within(menu).getByRole("menuitem", { name: "Group" });
    expect(
      within(menu)
        .getByTestId("grid-context-menu-group-pivot-items")
        .querySelector("svg[aria-hidden='true']"),
    ).toBeTruthy();
    await user.click(group);

    await waitFor(() => {
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable(pivotTableId)
          ?.definition.manualGroupings,
      ).toHaveLength(1);
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 1, 0)?.value ?? null),
      ).toBe("Group1");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 1, 1)?.value ?? null),
      ).toBe(30);
    });

    const fieldList = await within(container).findByRole("complementary", {
      name: "PivotTable fields",
    });
    await user.click(
      within(fieldList).getByTestId(
        "pivot-configure-pivot-source-1:field:1",
      ),
    );
    await user.click(
      within(document.body).getByRole("button", {
        name: "Manual group settings for Region",
      }),
    );
    const groupingDialog = within(document.body).getByRole("dialog", {
      name: "Manual group settings for Region",
    });
    const fieldNameInput = within(groupingDialog).getByRole("textbox", {
      name: "Grouped field name",
    });
    await waitFor(() => expect(document.activeElement).toBe(fieldNameInput));
    await user.keyboard("{Shift>}{Tab}{/Shift}");
    expect(
      document.activeElement,
    ).toBe(within(groupingDialog).getByRole("button", { name: "Save" }));
    await user.clear(fieldNameInput);
    await user.type(fieldNameInput, "Territories");
    const groupNameInput = within(groupingDialog).getByRole("textbox", {
      name: "Group 1 name",
    });
    await user.clear(groupNameInput);
    await user.type(groupNameInput, "Atlantic");
    await user.click(
      within(groupingDialog).getByRole("button", { name: "Save" }),
    );

    await waitFor(() => {
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 0, 0)?.value ?? null),
      ).toBe("Territories");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 1, 0)?.value ?? null),
      ).toBe("Atlantic");
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable(pivotTableId)
          ?.definition.manualGroupings[0],
      ).toMatchObject({
        fieldName: "Territories",
        groups: [{ name: "Atlantic" }],
      });
    });

    act(() => {
      setActiveCell({ row: 1, col: 0 });
    });
    rightClickCell(container, 1, 0);
    menu = within(document.body).getByRole("menu", { name: "Cell actions" });
    await user.click(
      within(menu).getByRole("menuitem", { name: "Ungroup" }),
    );

    await waitFor(() => {
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable(pivotTableId)
          ?.definition.manualGroupings,
      ).toEqual([]);
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 1, 0)?.value ?? null),
      ).toBe("East");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
      ).toBe("North");
    });
  });

  it("expands and collapses PivotTable column members from grid cells", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({
      persistence: null,
      rows: 20,
      cols: 10,
      displayLanguage: "en",
    });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);
    let pivotTableId = "";
    let destinationSheetId = "";
    let fy25Id = "";

    act(() => {
      [
        ["Region", "Year", "Quarter", "Sales"],
        ["East", "FY25", "Q1", "20"],
        ["East", "FY25", "Q2", "10"],
        ["West", "FY25", "Q1", "5"],
        ["West", "FY26", "Q1", "7"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => {
          setCellInput(rowIndex, colIndex, value);
        });
      });
      setSelection({ row: 0, col: 0 }, { row: 4, col: 3 });
      const pivotTables = getSpreadsheetSessionRuntimeBinding()
        .session.pivotTables;
      const created = createAutomaticPivot();
      if (!created.ok) throw new Error("Expected PivotTable creation");
      pivotTableId = created.pivotTable.id;
      destinationSheetId = created.pivotTable.sheetId;

      let fieldList = pivotTables.getFieldListReadModel();
      const yearMove = fieldList?.areas.rows
        .find((item) => item.fieldId === "pivot-source-1:field:2")
        ?.moveCommands.find((option) => option.area === "columns")?.command;
      if (!yearMove || !pivotTables.dispatchFieldCommand(yearMove).ok) {
        throw new Error("Expected Year to move to Columns");
      }
      fieldList = pivotTables.getFieldListReadModel();
      const quarterMove = fieldList?.areas.rows
        .find((item) => item.fieldId === "pivot-source-1:field:3")
        ?.moveCommands.find((option) => option.area === "columns")?.command;
      if (!quarterMove || !pivotTables.dispatchFieldCommand(quarterMove).ok) {
        throw new Error("Expected Quarter to move to Columns");
      }
      fy25Id = getSpreadsheetRuntime()
        .engine.getPivotTableResultState(pivotTableId)
        ?.result?.columnTree[0]?.id ?? "";
    });

    const collapseFy25 = await within(container).findByRole("button", {
      name: "Collapse FY25",
    });
    expect(collapseFy25.getAttribute("aria-expanded")).toBe("true");
    expect(collapseFy25.getAttribute("data-member-axis")).toBe("column");
    expect(
      getSpreadsheetRuntime()
        .engine.getPivotTableResultState(pivotTableId)
        ?.region?.range.end,
    ).toEqual({ row: 5, col: 4 });
    expect(
      unwrapCellValue(getCellData(destinationSheetId, 1, 1)?.value ?? null),
    ).toBe("Q1");

    await user.click(collapseFy25);
    const expandFy25 = await within(container).findByRole("button", {
      name: "Expand FY25",
    });
    await waitFor(() => {
      expect(expandFy25.getAttribute("aria-expanded")).toBe("false");
      expect(expandFy25.getAttribute("data-member-axis")).toBe("column");
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable(pivotTableId)
          ?.definition.collapsedColumnMemberIds,
      ).toEqual([fy25Id]);
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTableResultState(pivotTableId)
          ?.region?.range.end,
      ).toEqual({ row: 5, col: 3 });
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 0, 1)?.value ?? null),
      ).toBe("FY25");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 1, 1)?.value ?? null),
      ).toBeNull();
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 3, 0)?.value ?? null),
      ).toBe("East");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 3, 1)?.value ?? null),
      ).toBe(30);
    });

    act(() => undo());
    await within(container).findByRole("button", { name: "Collapse FY25" });
    await waitFor(() => {
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 1, 1)?.value ?? null),
      ).toBe("Q1");
    });

    act(() => redo());
    const redoExpandFy25 = await within(container).findByRole("button", {
      name: "Expand FY25",
    });
    await user.click(redoExpandFy25);
    await within(container).findByRole("button", { name: "Collapse FY25" });
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable(pivotTableId)
          ?.definition.collapsedColumnMemberIds,
      ).toEqual([]);
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 1, 1)?.value ?? null),
      ).toBe("Q1");
    });
  });

  it("controls automatic field subtotals from the field panel with undo and redo", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({
      persistence: null,
      rows: 20,
      cols: 10,
      displayLanguage: "en",
    });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);
    let pivotTableId = "";
    let destinationSheetId = "";

    act(() => {
      [
        ["Region", "City", "Sales"],
        ["East", "Boston", "20"],
        ["West", "Miami", "30"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => {
          setCellInput(rowIndex, colIndex, value);
        });
      });
      setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
      const created = createAutomaticPivot();
      if (!created.ok) throw new Error("Expected PivotTable creation");
      pivotTableId = created.pivotTable.id;
      destinationSheetId = created.pivotTable.sheetId;
    });

    const fieldList = await within(container).findByRole("complementary", {
      name: "PivotTable fields",
    });
    await user.click(
      within(fieldList).getByTestId(
        "pivot-configure-pivot-source-1:field:1",
      ),
    );
    const subtotalMode = within(fieldList).getByRole("combobox", {
      name: "Subtotals for Region",
    }) as HTMLSelectElement;
    expect(subtotalMode.value).toBe("none");
    expect(
      unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
    ).toBe("West");

    await user.selectOptions(subtotalMode, "automatic");
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable(pivotTableId)
          ?.definition.subtotals,
      ).toEqual([{
        fieldId: "pivot-source-1:field:1",
        mode: "automatic",
      }]);
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
      ).toBe("East Total");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 2)?.value ?? null),
      ).toBe(20);
      expect(subtotalMode.value).toBe("automatic");
    });

    act(() => undo());
    await waitFor(() => {
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
      ).toBe("West");
      expect(subtotalMode.value).toBe("none");
    });

    act(() => redo());
    await waitFor(() => {
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
      ).toBe("East Total");
      expect(subtotalMode.value).toBe("automatic");
    });
  });

  it("groups PivotTable numbers into intervals from an accessible dialog", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({
      persistence: null,
      rows: 20,
      cols: 10,
      displayLanguage: "en",
    });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);
    let pivotTableId = "";

    act(() => {
      [
        ["Amount", "Sales"],
        ["-5", "10"],
        ["0", "20"],
        ["9.5", "30"],
        ["10", "40"],
        ["19.99", "50"],
        ["20", "60"],
        ["30", "70"],
        ["35", "80"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => {
          setCellInput(rowIndex, colIndex, value);
        });
      });
      setSelection({ row: 0, col: 0 }, { row: 8, col: 1 });
      const created = createAutomaticPivot();
      if (!created.ok) throw new Error("Expected PivotTable creation");
      pivotTableId = created.pivotTable.id;
    });

    const fieldList = await within(container).findByRole("complementary", {
      name: "PivotTable fields",
    });
    await user.selectOptions(
      within(fieldList).getByTestId("pivot-add-pivot-source-1:field:1"),
      "rows",
    );
    await user.click(
      within(fieldList).getByTestId(
        "pivot-configure-pivot-source-1:field:1",
      ),
    );
    const groupingButton = await within(fieldList).findByRole("button", {
      name: "Group numbers for Amount",
    });
    expect(groupingButton.textContent).toBe("Group numbers…");
    await user.click(groupingButton);

    const dialog = within(document.body).getByRole("dialog", {
      name: "Group numbers for Amount",
    });
    const start = within(dialog).getByRole("textbox", {
      name: "Starting at",
    }) as HTMLInputElement;
    const end = within(dialog).getByRole("textbox", {
      name: "Ending at",
    }) as HTMLInputElement;
    const step = within(dialog).getByRole("textbox", {
      name: "By",
    }) as HTMLInputElement;
    await waitFor(() => {
      expect(document.activeElement).toBe(start);
    });
    expect(start.value).toBe("-5");
    expect(end.value).toBe("35");
    expect(step.value).toBe("5");

    await user.clear(step);
    await user.type(step, "0");
    await user.click(
      within(dialog).getByTestId("pivot-table-numeric-grouping-apply"),
    );
    expect((await within(dialog).findByRole("alert")).textContent).toContain(
      "By greater than zero",
    );

    await user.clear(start);
    await user.type(start, "0");
    await user.clear(end);
    await user.type(end, "30");
    await user.clear(step);
    await user.type(step, "10");
    await user.click(
      within(dialog).getByTestId("pivot-table-numeric-grouping-apply"),
    );

    await waitFor(() => {
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable(pivotTableId)
          ?.definition.numericGroupings,
      ).toEqual([{
        fieldId: "pivot-source-1:field:1",
        start: { kind: "number", value: 0 },
        end: { kind: "number", value: 30 },
        step: { kind: "number", value: 10 },
      }]);
      expect(groupingButton.textContent).toBe("0 to 30 by 10");
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTableResultState(pivotTableId)
          ?.result?.rowTree.map((group) => group.value),
      ).toEqual(["<0", "0–<10", "10–<20", "20–30", ">30"]);
    });

    await user.click(groupingButton);
    const activeDialog = within(document.body).getByRole("dialog", {
      name: "Group numbers for Amount",
    });
    expect((
      within(activeDialog).getByTestId(
        "pivot-table-numeric-grouping-clear",
      ) as HTMLButtonElement
    ).disabled).toBe(false);
    await user.click(
      within(activeDialog).getByTestId("pivot-table-numeric-grouping-clear"),
    );
    await waitFor(() => {
      expect(groupingButton.textContent).toBe("Group numbers…");
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable(pivotTableId)
          ?.definition.numericGroupings,
      ).toEqual([]);
    });
  });

  it("groups PivotTable dates into a calendar hierarchy from the field panel", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({
      persistence: null,
      rows: 20,
      cols: 10,
      displayLanguage: "en",
    });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);
    let pivotTableId = "";

    act(() => {
      [
        ["Date", "Sales"],
        [String(buildDateSerial(2024, 1, 5)), "10"],
        [String(buildDateSerial(2024, 3, 15)), "20"],
        [String(buildDateSerial(2025, 1, 10)), "30"],
        [String(buildDateSerial(2025, 4, 2)), "40"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => {
          setCellInput(rowIndex, colIndex, value);
        });
      });
      getSpreadsheetRuntime().engine.formatCells(
        getActiveSheet().id,
        [
          { row: 1, col: 0 },
          { row: 2, col: 0 },
          { row: 3, col: 0 },
          { row: 4, col: 0 },
        ],
        { displayFormat: "yyyy-mm-dd" },
      );
      setSelection({ row: 0, col: 0 }, { row: 4, col: 1 });
      const created = createAutomaticPivot();
      if (!created.ok) throw new Error("Expected PivotTable creation");
      pivotTableId = created.pivotTable.id;
    });

    const fieldList = await within(container).findByRole("complementary", {
      name: "PivotTable fields",
    });
    await user.click(
      within(fieldList).getByTestId(
        "pivot-configure-pivot-source-1:field:1",
      ),
    );
    const grouping = within(fieldList).getByRole("combobox", {
      name: "Group dates for Date",
    }) as HTMLSelectElement;
    expect(grouping.value).toBe("none");
    expect(Array.from(grouping.options).map((option) => option.text)).toContain(
      "Years, Quarters, Months",
    );

    await user.selectOptions(grouping, "yearsQuartersMonths");
    await waitFor(() => {
      expect(grouping.value).toBe("yearsQuartersMonths");
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable(pivotTableId)
          ?.definition.dateGroupings,
      ).toEqual([{
        fieldId: "pivot-source-1:field:1",
        levels: ["year", "quarter", "month"],
      }]);
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTableResultState(pivotTableId)
          ?.layout?.cells
          .filter((cell) => cell.role === "rowFieldHeader")
          .map((cell) => cell.value),
      ).toEqual(["Years", "Quarters", "Months"]);
    });

    act(() => undo());
    await waitFor(() => {
      expect(grouping.value).toBe("none");
    });
    act(() => redo());
    await waitFor(() => {
      expect(grouping.value).toBe("yearsQuartersMonths");
    });
  });

  it("shows filtered-out PivotTable items as blank rows from the field panel", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({
      persistence: null,
      rows: 20,
      cols: 10,
      displayLanguage: "en",
    });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);
    let pivotTableId = "";
    let destinationSheetId = "";

    act(() => {
      [
        ["Region", "Channel", "Sales"],
        ["East", "Online", "10"],
        ["West", "Retail", "20"],
        ["North", "Online", "30"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => {
          setCellInput(rowIndex, colIndex, value);
        });
      });
      setSelection({ row: 0, col: 0 }, { row: 3, col: 2 });
      const created = createAutomaticPivot();
      if (!created.ok) throw new Error("Expected PivotTable creation");
      pivotTableId = created.pivotTable.id;
      destinationSheetId = created.pivotTable.sheetId;
      const updated = getSpreadsheetRuntime().engine.updatePivotTableDefinition(
        pivotTableId,
        {
          ...created.pivotTable.definition,
          rowFieldIds: ["pivot-source-1:field:1"],
          filters: [{
            id: `${pivotTableId}:filter:1`,
            kind: "items",
            fieldId: "pivot-source-1:field:2",
            mode: "include",
            items: ["Online"],
          }],
        },
      );
      if (!updated.ok) throw new Error("Expected PivotTable filter update");
    });

    const fieldList = await within(container).findByRole("complementary", {
      name: "PivotTable fields",
    });
    await user.click(
      within(fieldList).getByTestId(
        "pivot-configure-pivot-source-1:field:1",
      ),
    );
    const showItems = within(fieldList).getByRole("checkbox", {
      name: "Show items with no data for Region",
    }) as HTMLInputElement;
    expect(showItems.checked).toBe(false);
    expect(
      unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
    ).toBe("North");

    await user.click(showItems);
    await waitFor(() => {
      expect(showItems.checked).toBe(true);
      expect(
        getSpreadsheetRuntime()
          .engine.getPivotTable(pivotTableId)
          ?.definition.showItemsWithNoDataFieldIds,
      ).toEqual(["pivot-source-1:field:1"]);
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
      ).toBe("West");
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 1)?.value ?? null),
      ).toBeNull();
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 4, 1)?.value ?? null),
      ).toBe(40);
    });

    act(() => undo());
    await waitFor(() => {
      expect(showItems.checked).toBe(false);
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
      ).toBe("North");
    });

    act(() => redo());
    await waitFor(() => {
      expect(showItems.checked).toBe(true);
      expect(
        unwrapCellValue(getCellData(destinationSheetId, 2, 0)?.value ?? null),
      ).toBe("West");
    });
  });

  it("creates on an existing worksheet and moves the PivotTable through its action menu", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({
      persistence: null,
      rows: 20,
      cols: 10,
      displayLanguage: "en",
    });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);
    const sourceSheet = getActiveSheet();
    let moveSheetId = "";

    act(() => {
      [
        ["Region", "Units", "Sales"],
        ["East", "2", "20"],
        ["West", "3", "30"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => {
          setCellInput(rowIndex, colIndex, value);
        });
      });
      setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
      moveSheetId = getSpreadsheetRuntime().engine.addSheet();
    });

    await user.click(
      within(container).getByRole("button", { name: "Insert PivotTable" }),
    );
    const createDialog = within(document.body).getByRole("dialog", {
      name: "Create PivotTable",
    });
    await user.click(
      within(createDialog).getByLabelText("Existing worksheet"),
    );
    expect(
      (within(createDialog).getByRole("combobox", {
        name: "Worksheet",
      }) as HTMLSelectElement).value,
    ).toBe(sourceSheet.id);
    const createLocation = within(createDialog).getByRole("textbox", {
      name: "Location",
    });
    await user.clear(createLocation);
    await user.click(
      within(createDialog).getByTestId("create-pivot-table-submit"),
    );
    expect(within(createDialog).getByRole("alert").textContent).toBe(
      "Choose a worksheet and enter a valid cell, like E1.",
    );
    expect(
      within(container).queryByTestId("pivot-table-field-list"),
    ).toBeNull();
    await user.type(createLocation, "E1");
    await user.click(
      within(createDialog).getByTestId("create-pivot-table-submit"),
    );

    await waitFor(() => {
      expect(getActiveSheet().id).toBe(sourceSheet.id);
      expect(
        within(container).getByTestId("pivot-table-field-list"),
      ).toBeTruthy();
      expect(
        getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel()?.areas,
      ).toMatchObject({
        filters: [],
        columns: [],
        rows: [],
        values: [],
      });
      expect(
        unwrapCellValue(getCellData(sourceSheet.id, 0, 4)?.value ?? null),
      ).toBeNull();
    });
    expect(within(container).getAllByTestId("sheet-tab")).toHaveLength(2);
    expect(
      (within(container).getByTestId("active-cell-label") as HTMLInputElement)
        .value,
    ).toBe("E1");

    act(() => {
      const pivotTables = getSpreadsheetSessionRuntimeBinding()
        .session.pivotTables;
      for (const [fieldName, area] of [
        ["Region", "rows"],
        ["Units", "values"],
        ["Sales", "values"],
      ] as const) {
        const command = pivotTables.getFieldListReadModel()?.fields
          .find((field) => field.name === fieldName)
          ?.addCommands.find((option) => option.area === area)?.command;
        if (!command || !pivotTables.dispatchFieldCommand(command).ok) {
          throw new Error(`Expected ${fieldName} to be added to ${area}`);
        }
      }
    });
    await waitFor(() => {
      expect(
        unwrapCellValue(getCellData(sourceSheet.id, 0, 4)?.value ?? null),
      ).toBe("Region");
    });

    const fieldList = within(container).getByRole("complementary", {
      name: "PivotTable fields",
    });
    await user.click(
      within(fieldList).getByRole("button", { name: "PivotTable actions" }),
    );
    await user.click(
      within(document.body).getByRole("menuitem", {
        name: "Move PivotTable…",
      }),
    );
    const moveDialog = within(document.body).getByRole("dialog", {
      name: "Move PivotTable",
    });
    expect(
      (within(moveDialog).getByRole("textbox", {
        name: "Location",
      }) as HTMLInputElement).value,
    ).toBe("E1");
    await user.selectOptions(
      within(moveDialog).getByRole("combobox", { name: "Worksheet" }),
      moveSheetId,
    );
    const moveLocation = within(moveDialog).getByRole("textbox", {
      name: "Location",
    });
    await user.clear(moveLocation);
    await user.type(moveLocation, "B2");
    await user.click(
      within(moveDialog).getByTestId("move-pivot-table-submit"),
    );

    await waitFor(() => {
      expect(getActiveSheet().id).toBe(moveSheetId);
      expect(
        unwrapCellValue(getCellData(moveSheetId, 1, 1)?.value ?? null),
      ).toBe("Region");
      expect(getCellData(sourceSheet.id, 0, 4)).toBeUndefined();
      expect(
        within(document.body).queryByTestId("move-pivot-table-dialog"),
      ).toBeNull();
    });
    const pivotTableId = Object.keys(
      getSpreadsheetRuntime().engine.getPivotTables(),
    )[0]!;

    act(() => undo());
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime().engine.getPivotTable(pivotTableId),
      ).toMatchObject({
        sheetId: sourceSheet.id,
        anchor: { row: 0, col: 4 },
      });
      expect(
        unwrapCellValue(getCellData(sourceSheet.id, 0, 4)?.value ?? null),
      ).toBe("Region");
      expect(getCellData(moveSheetId, 1, 1)).toBeUndefined();
    });

    act(() => redo());
    await waitFor(() => {
      expect(
        getSpreadsheetRuntime().engine.getPivotTable(pivotTableId),
      ).toMatchObject({
        sheetId: moveSheetId,
        anchor: { row: 1, col: 1 },
      });
      expect(
        unwrapCellValue(getCellData(moveSheetId, 2, 3)?.value ?? null),
      ).toBe(20);
      expect(
        within(container).getByTestId("pivot-table-field-list"),
      ).toBeTruthy();
    });
  });

  it("duplicates a PivotTable through its action menu and keeps one shared source", async () => {
    const user = userEvent.setup();
    resetSpreadsheetStore({
      persistence: null,
      rows: 20,
      cols: 10,
      displayLanguage: "en",
    });
    mockGridLayout();
    const { container } = render(<Spreadsheet />);
    let destinationSheetId = "";
    let sourceSheetId = "";

    act(() => {
      sourceSheetId = getActiveSheet().id;
      [
        ["Region", "Units", "Sales"],
        ["East", "2", "20"],
        ["West", "3", "30"],
      ].forEach((row, rowIndex) => {
        row.forEach((value, colIndex) => {
          setCellInput(rowIndex, colIndex, value);
        });
      });
      setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
      const created = createAutomaticPivot();
      if (!created.ok) throw new Error("Expected PivotTable creation");
      destinationSheetId = created.pivotTable.sheetId;
      getSpreadsheetRuntime().engine.setCellInput(sourceSheetId, 1, 2, "25");
    });

    const fieldList = await within(container).findByRole("complementary", {
      name: "PivotTable fields",
    });
    await user.click(
      within(fieldList).getByRole("button", { name: "PivotTable actions" }),
    );
    await user.click(
      within(document.body).getByRole("menuitem", {
        name: "Duplicate PivotTable…",
      }),
    );
    const duplicateDialog = within(document.body).getByRole("dialog", {
      name: "Duplicate PivotTable",
    });
    expect(
      (within(duplicateDialog).getByRole("textbox", {
        name: "Location",
      }) as HTMLInputElement).value,
    ).toBe("A6");
    await user.click(
      within(duplicateDialog).getByTestId("duplicate-pivot-table-submit"),
    );

    await waitFor(() => {
      expect(Object.values(
        getSpreadsheetRuntime().engine.getPivotTables(),
      )).toMatchObject([
        { id: "pivot-table-1", name: "PivotTable1" },
        {
          id: "pivot-table-2",
          name: "PivotTable2",
          sourceId: "pivot-source-1",
          sheetId: destinationSheetId,
          anchor: { row: 5, col: 0 },
        },
      ]);
      expect(Object.keys(getSpreadsheetRuntime().engine.getPivotSources()))
        .toEqual(["pivot-source-1"]);
      expect(
        unwrapCellValue(
          getCellData(destinationSheetId, 6, 2)?.value ?? null,
        ),
      ).toBe(20);
      expect(
        within(document.body).queryByTestId("duplicate-pivot-table-dialog"),
      ).toBeNull();
    });
    expect(within(fieldList).getByText("PivotTable2")).toBeTruthy();

    act(() => undo());
    await waitFor(() => {
      expect(getSpreadsheetRuntime().engine.getPivotTable("pivot-table-2"))
        .toBeUndefined();
      expect(getSpreadsheetRuntime().engine.getPivotSource("pivot-source-1"))
        .toBeDefined();
      expect(getCellData(destinationSheetId, 5, 0)).toBeUndefined();
    });

    act(() => redo());
    await waitFor(() => {
      expect(getSpreadsheetRuntime().engine.getPivotTable("pivot-table-2"))
        .toMatchObject({ sourceId: "pivot-source-1" });
      expect(
        unwrapCellValue(
          getCellData(destinationSheetId, 6, 2)?.value ?? null,
        ),
      ).toBe(25);
    });
  });
});

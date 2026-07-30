import { describe, expect, it } from "vitest";
import { buildGridLayoutMetrics } from "@msheet/grid-layout";
import {
  createGridPivotTableOverlayViewModel,
} from "../pivot-table-overlay-view-model";
import { buildGridRenderTransaction } from "../transaction";

const chrome = {
  columnHeaderHeight: 24,
  rowHeaderWidth: 50,
};

describe("PivotTable overlay view model", () => {
  it("derives host-local outline, field-header, and filter anchors", () => {
    const layout = buildGridLayoutMetrics({
      cols: 10,
      defaultColumnWidth: 100,
      defaultRowHeight: 30,
      rows: 20,
    });
    const renderTransaction = buildGridRenderTransaction({
      chrome,
      layout,
      viewport: {
        height: 240,
        scrollLeft: 100,
        scrollTop: 30,
        width: 420,
      },
    });
    const model = createGridPivotTableOverlayViewModel({
      layout,
      renderTransaction,
      source: {
        bounds: {
          topLeft: { row: 2, col: 1 },
          bottomRight: { row: 6, col: 4 },
        },
        cells: [{
          coord: { row: 2, col: 1 },
          fieldId: "field-region",
          id: "cell-region",
          role: "rowFieldHeader",
        }, {
          coord: { row: 3, col: 1 },
          fieldId: "field-region",
          id: "cell-north",
          memberExpansion: {
            axis: "row",
            command: {
              kind: "setPivotTableRowMemberExpanded",
              pivotTableId: "pivot-1",
              memberId: "member-north",
              expanded: false,
            },
            isExpanded: true,
            label: "North",
          },
          memberId: "member-north",
          role: "rowMember",
        }, {
          coord: { row: 2, col: 2 },
          fieldId: "field-year",
          id: "cell-fy25",
          memberExpansion: {
            axis: "column",
            command: {
              kind: "setPivotTableColumnMemberExpanded",
              pivotTableId: "pivot-1",
              memberId: "member-fy25",
              expanded: true,
            },
            isExpanded: false,
            label: "FY25",
          },
          memberId: "member-fy25",
          role: "columnMember",
        }, {
          coord: { row: 3, col: 2 },
          id: "cell-value",
          measureId: "measure-sales",
          role: "value",
        }],
        filters: [{
          fieldId: "field-date",
          filterId: "filter-date",
          isActive: true,
          label: "Date",
        }],
        headers: [{
          axisField: {
            clearFiltersCommand: {
              fieldId: "field-region",
              kind: "clearPivotTableFieldFilters",
              pivotTableId: "pivot-1",
            },
            isFiltered: true,
            labelFilter: {
              applyCommand: {
                fieldId: "field-region",
                kind: "setPivotTableFieldLabelFilter",
                operator: "contains",
                pivotTableId: "pivot-1",
                value: "e",
              },
              clearCommand: {
                fieldId: "field-region",
                kind: "clearPivotTableFieldLabelFilter",
                pivotTableId: "pivot-1",
              },
              isActive: true,
              operator: "contains",
              value: "e",
            },
            rankFilter: {
              applyCommand: {
                count: "10",
                direction: "top",
                fieldId: "field-region",
                kind: "setPivotTableFieldRankFilter",
                measureId: "measure-sales",
                pivotTableId: "pivot-1",
              },
              clearCommand: {
                fieldId: "field-region",
                kind: "clearPivotTableFieldRankFilter",
                pivotTableId: "pivot-1",
              },
              count: 10,
              direction: "top",
              isActive: false,
              measureId: "measure-sales",
              measures: [{
                id: "measure-sales",
                label: "Sum of Sales",
              }],
            },
            valueFilter: {
              applyCommand: {
                fieldId: "field-region",
                kind: "setPivotTableFieldValueFilter",
                measureId: "measure-sales",
                operator: "greaterThan",
                pivotTableId: "pivot-1",
                value: "",
              },
              clearCommand: {
                fieldId: "field-region",
                kind: "clearPivotTableFieldValueFilter",
                pivotTableId: "pivot-1",
              },
              isActive: false,
              measureId: "measure-sales",
              measures: [{
                id: "measure-sales",
                label: "Sum of Sales",
              }],
              operator: "greaterThan",
              secondValue: "",
              value: "",
            },
            sortOptionId: "label:descending",
            sortOptions: [{
              command: {
                fieldId: "field-region",
                kind: "clearPivotTableFieldSort",
                pivotTableId: "pivot-1",
              },
              id: "none",
              kind: "none",
            }, {
              command: {
                by: { kind: "label" },
                direction: "descending",
                fieldId: "field-region",
                kind: "setPivotTableFieldSort",
                pivotTableId: "pivot-1",
              },
              direction: "descending",
              id: "label:descending",
              kind: "label",
            }],
          },
          coord: { row: 2, col: 1 },
          fieldId: "field-region",
          id: "header-region",
          label: "Region",
          role: "rowFieldHeader",
        }],
        name: "PivotTable1",
        pivotTableId: "pivot-1",
        sheetId: "sheet-1",
      },
    });

    expect(model).toMatchObject({
      id: "pivot-table-overlay:pivot-1",
      kind: "pivot-table-overlay",
      name: "PivotTable1",
      pivotTableId: "pivot-1",
    });
    expect(model.outlineFrames).toHaveLength(1);
    expect(model.outlineFrames[0]).toMatchObject({
      rect: {
        height: 150,
        left: 0,
        top: 30,
        width: 370,
      },
      sides: {
        top: true,
        right: false,
        bottom: true,
        left: true,
      },
    });
    expect(model.fieldHeaderAnchors[0]).toMatchObject({
      buttonRect: {
        height: 18,
        left: 80,
        top: 36,
        width: 18,
      },
      coord: { row: 2, col: 1 },
      fieldId: "field-region",
      isFiltered: true,
      role: "rowFieldHeader",
      sortDirection: "descending",
    });
    expect(model.cells).toEqual([
      expect.objectContaining({
        coord: { row: 2, col: 1 },
        fieldId: "field-region",
        role: "rowFieldHeader",
      }),
      expect.objectContaining({
        coord: { row: 3, col: 1 },
        fieldId: "field-region",
        memberId: "member-north",
        role: "rowMember",
      }),
      expect.objectContaining({
        coord: { row: 2, col: 2 },
        fieldId: "field-year",
        memberId: "member-fy25",
        role: "columnMember",
      }),
      expect.objectContaining({
        coord: { row: 3, col: 2 },
        measureId: "measure-sales",
        role: "value",
      }),
    ]);
    expect(model.filterAnchors[0]).toMatchObject({
      fieldId: "field-date",
      filterId: "filter-date",
      isActive: true,
      label: "Date",
    });
    expect(model.memberExpansionAnchors).toEqual([
      expect.objectContaining({
        axis: "row",
        buttonRect: {
          height: 16,
          left: 8,
          top: 67,
          width: 16,
        },
        command: {
          kind: "setPivotTableRowMemberExpanded",
          pivotTableId: "pivot-1",
          memberId: "member-north",
          expanded: false,
        },
        coord: { row: 3, col: 1 },
        isExpanded: true,
        label: "North",
        memberId: "member-north",
      }),
      expect.objectContaining({
        axis: "column",
        buttonRect: {
          height: 16,
          left: 108,
          top: 37,
          width: 16,
        },
        command: {
          kind: "setPivotTableColumnMemberExpanded",
          pivotTableId: "pivot-1",
          memberId: "member-fy25",
          expanded: true,
        },
        coord: { row: 2, col: 2 },
        isExpanded: false,
        label: "FY25",
        memberId: "member-fy25",
      }),
    ]);
  });

  it("splits report outlines across frozen panes without painting internal seams", () => {
    const layout = buildGridLayoutMetrics({
      cols: 8,
      defaultColumnWidth: 100,
      defaultRowHeight: 30,
      rows: 10,
    });
    const renderTransaction = buildGridRenderTransaction({
      chrome,
      freeze: {
        frozenColumns: 1,
        frozenRows: 1,
      },
      layout,
      viewport: {
        height: 250,
        scrollLeft: 0,
        scrollTop: 0,
        width: 450,
      },
    });
    const model = createGridPivotTableOverlayViewModel({
      layout,
      renderTransaction,
      source: {
        bounds: {
          topLeft: { row: 0, col: 0 },
          bottomRight: { row: 3, col: 3 },
        },
        cells: [],
        filters: [],
        headers: [],
        name: "PivotTable1",
        pivotTableId: "pivot-1",
        sheetId: "sheet-1",
      },
    });

    expect(model.outlineFrames).toHaveLength(4);
    expect(model.outlineFrames.map((frame) => frame.sides)).toEqual([
      { top: true, right: false, bottom: false, left: true },
      { top: true, right: true, bottom: false, left: false },
      { top: false, right: false, bottom: true, left: true },
      { top: false, right: true, bottom: true, left: false },
    ]);
  });

  it("returns a stable empty overlay when no PivotTable is active", () => {
    const layout = buildGridLayoutMetrics({
      cols: 2,
      defaultColumnWidth: 100,
      defaultRowHeight: 30,
      rows: 2,
    });
    const renderTransaction = buildGridRenderTransaction({
      chrome,
      layout,
      viewport: {
        height: 120,
        scrollLeft: 0,
        scrollTop: 0,
        width: 250,
      },
    });

    expect(createGridPivotTableOverlayViewModel({
      layout,
      renderTransaction,
    })).toEqual({
      bounds: null,
      cells: [],
      fieldHeaderAnchors: [],
      filterAnchors: [],
      id: "pivot-table-overlay",
      kind: "pivot-table-overlay",
      memberExpansionAnchors: [],
      name: null,
      outlineFrames: [],
      pivotTableId: null,
    });
  });
});

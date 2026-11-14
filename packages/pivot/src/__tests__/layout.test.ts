import {
  isNumericValue,
  numberBackend,
  numericToApproxNumber,
} from "@msheet/core/numeric";
import type { CellValue } from "@msheet/core/types";
import { describe, expect, it } from "vitest";
import {
  computePivotResult,
  computePivotTabularLayout,
  createPivotGeneratedRegion,
  type PivotDefinition,
  type PivotRecord,
  type PivotSourceField,
  type PivotTabularLayout,
} from "../index";

const fields: readonly PivotSourceField[] = [
  { id: "region", name: "Region" },
  { id: "product", name: "Product" },
  { id: "sales", name: "Sales" },
];

const records: readonly PivotRecord[] = [
  { region: "North", product: "A", sales: numberBackend.fromNumber(10) },
  { region: "North", product: "B", sales: numberBackend.fromNumber(20) },
  { region: "South", product: "A", sales: numberBackend.fromNumber(7) },
];

function cell(
  layout: PivotTabularLayout,
  row: number,
  col: number,
) {
  return layout.cells[row * layout.width + col];
}

function plainValue(value: CellValue | undefined) {
  return value && isNumericValue(value)
    ? numericToApproxNumber(value)
    : value;
}

describe("pivot tabular layout", () => {
  it("maps row and column axes, ordered measures, and totals into a semantic matrix", () => {
    const definition: PivotDefinition = {
      rowFieldIds: ["region"],
      columnFieldIds: ["product"],
      filters: [],
      measures: [
        {
          id: "sales-sum",
          sourceFieldId: "sales",
          caption: "Sum of Sales",
          summarizeBy: "sum",
          displayFormat: "\"$\"#,##0.00",
        },
        {
          id: "sales-count",
          sourceFieldId: "sales",
          caption: "Count of Sales",
          summarizeBy: "count",
          displayFormat: "0",
        },
      ],
    };
    const result = computePivotResult({ fields, records, definition });
    const layout = computePivotTabularLayout({ fields, definition, result });

    expect(layout).toMatchObject({
      width: 7,
      height: 5,
      headerRowCount: 2,
      rowHeaderColumnCount: 1,
    });
    expect(layout.cells).toHaveLength(35);
    expect(cell(layout, 0, 0)).toMatchObject({
      role: "columnFieldHeader",
      value: "Product",
      fieldId: "product",
    });
    expect(cell(layout, 0, 1)).toMatchObject({
      role: "columnMember",
      value: "A",
      fieldId: "product",
      measureId: "sales-sum",
    });
    expect(cell(layout, 0, 2)).toMatchObject({
      role: "columnMember",
      value: "A",
      measureId: "sales-count",
    });
    expect(cell(layout, 0, 5)).toMatchObject({
      role: "grandTotalLabel",
      value: "Grand Total",
    });
    expect(cell(layout, 1, 0)).toMatchObject({
      role: "rowFieldHeader",
      value: "Region",
      fieldId: "region",
    });
    expect(cell(layout, 1, 1)).toMatchObject({
      role: "measureHeader",
      value: "Sum of Sales",
      measureId: "sales-sum",
    });
    expect(cell(layout, 1, 1)).not.toHaveProperty("displayFormat");
    expect(cell(layout, 2, 0)).toMatchObject({
      role: "rowMember",
      value: "North",
      fieldId: "region",
    });
    expect(cell(layout, 2, 1)?.role).toBe("value");
    expect(cell(layout, 2, 1)?.displayFormat).toBe("\"$\"#,##0.00");
    expect(plainValue(cell(layout, 2, 1)?.value)).toBe(10);
    expect(cell(layout, 2, 6)?.role).toBe("rowGrandTotal");
    expect(cell(layout, 2, 6)?.displayFormat).toBe("0");
    expect(plainValue(cell(layout, 2, 6)?.value)).toBe(2);
    expect(cell(layout, 4, 0)).toMatchObject({
      role: "grandTotalLabel",
      value: "Grand Total",
    });
    expect(cell(layout, 4, 3)?.role).toBe("columnGrandTotal");
    expect(plainValue(cell(layout, 4, 3)?.value)).toBe(20);
    expect(cell(layout, 4, 5)?.role).toBe("grandTotal");
    expect(plainValue(cell(layout, 4, 5)?.value)).toBe(37);
    expect(cell(layout, 4, 5)?.coordinates).toMatchObject({
      row: [],
      column: [],
      measureId: "sales-sum",
    });
  });

  it("shows row and column grand totals independently without changing detail coordinates", () => {
    const baseDefinition: PivotDefinition = {
      rowFieldIds: ["region"],
      columnFieldIds: ["product"],
      filters: [],
      measures: [{
        id: "sales-sum",
        sourceFieldId: "sales",
        caption: "Sum of Sales",
        summarizeBy: "sum",
      }],
    };
    const result = computePivotResult({
      fields,
      records,
      definition: baseDefinition,
    });
    const layouts = {
      rowsAndColumns: computePivotTabularLayout({
        fields,
        result,
        definition: {
          ...baseDefinition,
          grandTotalMode: "rowsAndColumns",
        },
      }),
      rowsOnly: computePivotTabularLayout({
        fields,
        result,
        definition: {
          ...baseDefinition,
          grandTotalMode: "rowsOnly",
        },
      }),
      columnsOnly: computePivotTabularLayout({
        fields,
        result,
        definition: {
          ...baseDefinition,
          grandTotalMode: "columnsOnly",
        },
      }),
      off: computePivotTabularLayout({
        fields,
        result,
        definition: {
          ...baseDefinition,
          grandTotalMode: "off",
        },
      }),
    };

    expect(layouts.rowsAndColumns).toMatchObject({ width: 4, height: 5 });
    expect(layouts.rowsOnly).toMatchObject({ width: 4, height: 4 });
    expect(layouts.columnsOnly).toMatchObject({ width: 3, height: 5 });
    expect(layouts.off).toMatchObject({ width: 3, height: 4 });
    expect(computePivotTabularLayout({
      fields,
      result,
      definition: baseDefinition,
    })).toMatchObject({ width: 4, height: 5 });

    expect(layouts.rowsOnly.cells.some(
      (candidate) => candidate.role === "rowGrandTotal",
    )).toBe(true);
    expect(layouts.rowsOnly.cells.some(
      (candidate) => candidate.role === "columnGrandTotal",
    )).toBe(false);
    expect(layouts.columnsOnly.cells.some(
      (candidate) => candidate.role === "rowGrandTotal",
    )).toBe(false);
    expect(layouts.columnsOnly.cells.some(
      (candidate) => candidate.role === "columnGrandTotal",
    )).toBe(true);
    expect(layouts.off.cells.some((candidate) => (
      candidate.role === "rowGrandTotal"
      || candidate.role === "columnGrandTotal"
      || candidate.role === "grandTotal"
      || candidate.role === "grandTotalLabel"
    ))).toBe(false);

    for (const layout of Object.values(layouts)) {
      const northA = layout.cells.find((candidate) => (
        candidate.role === "value"
        && candidate.measureId === "sales-sum"
        && candidate.coordinates?.row[0]?.value === "North"
        && candidate.coordinates.column[0]?.value === "A"
      ));
      expect(northA?.coordinates).toMatchObject({
        row: [{ fieldId: "region", value: "North" }],
        column: [{ fieldId: "product", value: "A" }],
        measureId: "sales-sum",
      });
      expect(plainValue(northA?.value)).toBe(10);
    }
  });

  it("projects automatic row and column subtotals with semantic labels and roles", () => {
    const rowDefinition: PivotDefinition = {
      rowFieldIds: ["region", "product"],
      columnFieldIds: [],
      filters: [],
      measures: [{
        id: "sales-sum",
        sourceFieldId: "sales",
        caption: "Sum of Sales",
        summarizeBy: "sum",
      }],
      subtotals: [{ fieldId: "region", mode: "automatic" }],
    };
    const rowResult = computePivotResult({
      fields,
      records,
      definition: rowDefinition,
    });
    const rowLayout = computePivotTabularLayout({
      fields,
      definition: rowDefinition,
      result: rowResult,
    });

    expect(rowLayout).toMatchObject({
      width: 3,
      height: 7,
      headerRowCount: 1,
      rowHeaderColumnCount: 2,
    });
    expect(cell(rowLayout, 3, 0)).toMatchObject({
      role: "subtotalLabel",
      value: "North Total",
      fieldId: "region",
    });
    expect(cell(rowLayout, 3, 1)?.role).toBe("blank");
    expect(cell(rowLayout, 3, 2)?.role).toBe("rowSubtotal");
    expect(plainValue(cell(rowLayout, 3, 2)?.value)).toBe(30);
    expect(cell(rowLayout, 5, 0)).toMatchObject({
      role: "subtotalLabel",
      value: "South Total",
    });
    expect(plainValue(cell(rowLayout, 5, 2)?.value)).toBe(7);
    expect(cell(rowLayout, 6, 0)).toMatchObject({
      role: "grandTotalLabel",
      value: "Grand Total",
    });

    const columnDefinition: PivotDefinition = {
      rowFieldIds: [],
      columnFieldIds: ["region", "product"],
      filters: [],
      measures: rowDefinition.measures,
      subtotals: [{ fieldId: "region", mode: "automatic" }],
    };
    const columnResult = computePivotResult({
      fields,
      records,
      definition: columnDefinition,
    });
    const columnLayout = computePivotTabularLayout({
      fields,
      definition: columnDefinition,
      result: columnResult,
    });

    expect(columnLayout).toMatchObject({
      width: 7,
      height: 4,
      headerRowCount: 3,
      rowHeaderColumnCount: 1,
    });
    expect(cell(columnLayout, 0, 3)).toMatchObject({
      role: "subtotalLabel",
      value: "North Total",
      fieldId: "region",
    });
    expect(cell(columnLayout, 3, 3)?.role).toBe("columnSubtotal");
    expect(plainValue(cell(columnLayout, 3, 3)?.value)).toBe(30);
    expect(cell(columnLayout, 0, 5)).toMatchObject({
      role: "subtotalLabel",
      value: "South Total",
    });
    expect(plainValue(cell(columnLayout, 3, 5)?.value)).toBe(7);
  });

  it("switches compact, outline, and tabular row geometry without changing values", () => {
    const baseDefinition: PivotDefinition = {
      rowFieldIds: ["region", "product"],
      columnFieldIds: [],
      filters: [],
      measures: [{
        id: "sales-sum",
        sourceFieldId: "sales",
        caption: "Sum of Sales",
        summarizeBy: "sum",
      }],
      subtotals: [{ fieldId: "region", mode: "automatic" }],
    };
    const result = computePivotResult({
      fields,
      records,
      definition: baseDefinition,
    });
    const layouts = Object.fromEntries(
      (["compact", "outline", "tabular"] as const).map((reportLayout) => [
        reportLayout,
        computePivotTabularLayout({
          fields,
          result,
          definition: { ...baseDefinition, reportLayout },
        }),
      ]),
    ) as Record<"compact" | "outline" | "tabular", PivotTabularLayout>;

    expect(layouts.compact).toMatchObject({
      width: 2,
      height: 7,
      rowHeaderColumnCount: 1,
    });
    expect(cell(layouts.compact, 0, 0)).toMatchObject({
      role: "rowFieldHeader",
      value: "Row Labels",
      fieldId: "region",
    });
    expect(cell(layouts.compact, 1, 0)).toMatchObject({
      role: "subtotalLabel",
      value: "North Total",
      indentLevel: 2,
    });
    expect(cell(layouts.compact, 2, 0)).toMatchObject({
      role: "rowMember",
      value: "A",
      fieldId: "product",
      indentLevel: 3,
    });
    expect(cell(layouts.compact, 2, 1)?.role).toBe("value");
    expect(plainValue(cell(layouts.compact, 2, 1)?.value)).toBe(10);

    expect(layouts.outline).toMatchObject({
      width: 3,
      height: 7,
      rowHeaderColumnCount: 2,
    });
    expect(cell(layouts.outline, 1, 0)).toMatchObject({
      role: "subtotalLabel",
      value: "North Total",
    });
    expect(cell(layouts.outline, 2, 0)?.role).toBe("blank");
    expect(cell(layouts.outline, 2, 1)).toMatchObject({
      role: "rowMember",
      value: "A",
      fieldId: "product",
    });
    expect(plainValue(cell(layouts.outline, 2, 2)?.value)).toBe(10);

    expect(layouts.tabular).toMatchObject({
      width: 3,
      height: 7,
      rowHeaderColumnCount: 2,
    });
    expect(cell(layouts.tabular, 1, 0)).toMatchObject({
      role: "rowMember",
      value: "North",
    });
    expect(cell(layouts.tabular, 1, 1)).toMatchObject({
      role: "rowMember",
      value: "A",
    });
    expect(cell(layouts.tabular, 3, 0)).toMatchObject({
      role: "subtotalLabel",
      value: "North Total",
    });

    const defaultLayout = computePivotTabularLayout({
      fields,
      definition: baseDefinition,
      result,
    });
    expect(defaultLayout).toEqual(layouts.tabular);

    for (const layout of Object.values(layouts)) {
      const northA = layout.cells.find((candidate) => (
        candidate.role === "value"
        && candidate.coordinates?.row[0]?.value === "North"
        && candidate.coordinates.row[1]?.value === "A"
      ));
      expect(plainValue(northA?.value)).toBe(10);
      expect(northA?.coordinates).toMatchObject({
        row: [
          { fieldId: "region", value: "North" },
          { fieldId: "product", value: "A" },
        ],
        column: [],
        measureId: "sales-sum",
      });
    }
  });

  it("suppresses repeated tabular ancestors without changing semantic values", () => {
    const definition: PivotDefinition = {
      rowFieldIds: ["region", "product"],
      columnFieldIds: [],
      filters: [],
      measures: [{
        id: "sales-sum",
        sourceFieldId: "sales",
        caption: "Sum of Sales",
        summarizeBy: "sum",
      }],
      reportLayout: "tabular",
      subtotals: [{ fieldId: "region", mode: "automatic" }],
    };
    const result = computePivotResult({ fields, records, definition });
    const repeated = computePivotTabularLayout({
      fields,
      definition: { ...definition, repeatItemLabels: true },
      result,
    });
    const notRepeated = computePivotTabularLayout({
      fields,
      definition: { ...definition, repeatItemLabels: false },
      result,
    });

    expect(computePivotTabularLayout({ fields, definition, result }))
      .toEqual(repeated);
    expect(cell(repeated, 2, 0)).toMatchObject({
      role: "rowMember",
      value: "North",
    });
    expect(cell(notRepeated, 1, 0)).toMatchObject({
      role: "rowMember",
      value: "North",
    });
    expect(cell(notRepeated, 2, 0)).toMatchObject({
      role: "blank",
      value: null,
    });
    expect(cell(notRepeated, 2, 1)).toMatchObject({
      role: "rowMember",
      value: "B",
    });
    expect(cell(notRepeated, 3, 0)).toMatchObject({
      role: "subtotalLabel",
      value: "North Total",
    });
    expect(plainValue(cell(notRepeated, 2, 2)?.value)).toBe(20);
    expect(cell(notRepeated, 2, 2)?.coordinates)
      .toEqual(cell(repeated, 2, 2)?.coordinates);

    for (const reportLayout of ["compact", "outline"] as const) {
      expect(computePivotTabularLayout({
        fields,
        definition: {
          ...definition,
          reportLayout,
          repeatItemLabels: false,
        },
        result,
      })).toEqual(computePivotTabularLayout({
        fields,
        definition: {
          ...definition,
          reportLayout,
          repeatItemLabels: true,
        },
        result,
      }));
    }
  });

  it("collapses row hierarchy members without changing aggregate results", () => {
    const definition: PivotDefinition = {
      rowFieldIds: ["region", "product"],
      columnFieldIds: [],
      filters: [],
      measures: [{
        id: "sales-sum",
        sourceFieldId: "sales",
        caption: "Sum of Sales",
        summarizeBy: "sum",
      }],
      reportLayout: "tabular",
    };
    const expandedResult = computePivotResult({
      fields,
      records,
      definition,
    });
    const northId = expandedResult.rowTree[0]!.id;
    const southId = expandedResult.rowTree[1]!.id;
    const collapsedDefinition: PivotDefinition = {
      ...definition,
      collapsedRowMemberIds: [northId],
    };
    const collapsedResult = computePivotResult({
      fields,
      records,
      definition: collapsedDefinition,
    });

    expect(collapsedResult).toEqual(expandedResult);
    expect(
      expandedResult.groupCells.find((candidate) => (
        candidate.coordinates.row[candidate.coordinates.row.length - 1]?.memberId === northId
        && candidate.coordinates.column.length === 0
      )),
    ).toMatchObject({
      role: "rowSubtotal",
      value: numberBackend.fromNumber(30),
    });

    const expanded = computePivotTabularLayout({
      fields,
      definition,
      result: expandedResult,
    });
    const collapsed = computePivotTabularLayout({
      fields,
      definition: collapsedDefinition,
      result: collapsedResult,
    });

    expect(expanded).toMatchObject({ width: 3, height: 5 });
    expect(cell(expanded, 1, 0)).toMatchObject({
      hasChildren: true,
      isCollapsed: false,
      memberExpansionAxis: "row",
      memberId: northId,
      role: "rowMember",
      value: "North",
    });
    expect(cell(expanded, 2, 0)).not.toHaveProperty("hasChildren");

    expect(collapsed).toMatchObject({ width: 3, height: 4 });
    expect(cell(collapsed, 1, 0)).toMatchObject({
      hasChildren: true,
      isCollapsed: true,
      memberExpansionAxis: "row",
      memberId: northId,
      role: "rowMember",
      value: "North",
    });
    expect(cell(collapsed, 1, 1)).toMatchObject({
      role: "blank",
      value: null,
    });
    expect(cell(collapsed, 1, 2)?.role).toBe("rowSubtotal");
    expect(plainValue(cell(collapsed, 1, 2)?.value)).toBe(30);
    expect(cell(collapsed, 1, 2)?.coordinates?.row).toHaveLength(1);
    expect(cell(collapsed, 2, 0)?.value).toBe("South");
    expect(cell(collapsed, 2, 1)?.value).toBe("A");
    expect(plainValue(cell(collapsed, 2, 2)?.value)).toBe(7);

    const compact = computePivotTabularLayout({
      fields,
      definition: {
        ...collapsedDefinition,
        collapsedRowMemberIds: [northId, southId],
        reportLayout: "compact",
      },
      result: collapsedResult,
    });
    expect(compact).toMatchObject({ width: 2, height: 4 });
    expect(cell(compact, 1, 0)).toMatchObject({
      hasChildren: true,
      indentLevel: 2,
      isCollapsed: true,
      value: "North",
    });
    expect(plainValue(cell(compact, 1, 1)?.value)).toBe(30);
    expect(cell(compact, 2, 0)).toMatchObject({
      hasChildren: true,
      indentLevel: 2,
      isCollapsed: true,
      value: "South",
    });
    expect(plainValue(cell(compact, 2, 1)?.value)).toBe(7);

    const filteredDefinition: PivotDefinition = {
      ...definition,
      filters: [{
        id: "products-over-15",
        kind: "value",
        fieldId: "product",
        measureId: "sales-sum",
        operator: "greaterThan",
        value: numberBackend.fromNumber(15),
      }],
    };
    const filteredResult = computePivotResult({
      fields,
      records,
      definition: filteredDefinition,
    });
    const filteredNorthId = filteredResult.rowTree[0]!.id;
    const filteredCollapsed = computePivotTabularLayout({
      fields,
      definition: {
        ...filteredDefinition,
        collapsedRowMemberIds: [filteredNorthId],
      },
      result: filteredResult,
    });
    expect(filteredCollapsed).toMatchObject({ width: 3, height: 3 });
    expect(filteredCollapsed.cells.some((candidate) => (
      candidate.value === "A"
    ))).toBe(false);
    expect(plainValue(cell(filteredCollapsed, 1, 2)?.value)).toBe(20);
  });

  it("collapses column hierarchy members without changing aggregate results", () => {
    const definition: PivotDefinition = {
      rowFieldIds: [],
      columnFieldIds: ["region", "product"],
      filters: [],
      measures: [{
        id: "sales-sum",
        sourceFieldId: "sales",
        caption: "Sum of Sales",
        summarizeBy: "sum",
      }],
    };
    const expandedResult = computePivotResult({ fields, records, definition });
    const northId = expandedResult.columnTree[0]!.id;
    const collapsedDefinition: PivotDefinition = {
      ...definition,
      collapsedColumnMemberIds: [northId],
    };
    const collapsedResult = computePivotResult({
      fields,
      records,
      definition: collapsedDefinition,
    });

    expect(collapsedResult).toEqual(expandedResult);
    expect(
      expandedResult.groupCells.find((candidate) => (
        candidate.coordinates.row.length === 0
        && candidate.coordinates.column[
          candidate.coordinates.column.length - 1
        ]?.memberId === northId
      )),
    ).toMatchObject({
      role: "columnSubtotal",
      value: numberBackend.fromNumber(30),
    });

    const expanded = computePivotTabularLayout({
      fields,
      definition,
      result: expandedResult,
    });
    const collapsed = computePivotTabularLayout({
      fields,
      definition: collapsedDefinition,
      result: collapsedResult,
    });

    expect(expanded).toMatchObject({
      width: 5,
      height: 4,
      headerRowCount: 3,
    });
    expect(cell(expanded, 0, 1)).toMatchObject({
      hasChildren: true,
      indentLevel: 2,
      isCollapsed: false,
      memberExpansionAxis: "column",
      memberId: northId,
      role: "columnMember",
      value: "North",
    });
    expect(cell(expanded, 0, 2)).not.toHaveProperty("hasChildren");
    expect(cell(expanded, 1, 1)?.value).toBe("A");
    expect(cell(expanded, 1, 2)?.value).toBe("B");

    expect(collapsed).toMatchObject({ width: 4, height: 4 });
    expect(cell(collapsed, 0, 1)).toMatchObject({
      hasChildren: true,
      indentLevel: 2,
      isCollapsed: true,
      memberExpansionAxis: "column",
      memberId: northId,
      role: "columnMember",
      value: "North",
    });
    expect(cell(collapsed, 1, 1)).toMatchObject({
      role: "blank",
      value: null,
    });
    expect(cell(collapsed, 3, 1)?.role).toBe("columnSubtotal");
    expect(plainValue(cell(collapsed, 3, 1)?.value)).toBe(30);
    expect(cell(collapsed, 3, 1)?.coordinates?.column).toHaveLength(1);
    expect(cell(collapsed, 0, 2)?.value).toBe("South");
    expect(cell(collapsed, 1, 2)?.value).toBe("A");
    expect(plainValue(cell(collapsed, 3, 2)?.value)).toBe(7);
    expect(plainValue(cell(collapsed, 3, 3)?.value)).toBe(37);

    const multipleMeasuresDefinition: PivotDefinition = {
      ...collapsedDefinition,
      measures: [
        ...definition.measures,
        {
          id: "sales-count",
          sourceFieldId: "sales",
          caption: "Count of Sales",
          summarizeBy: "count",
        },
      ],
    };
    const multipleMeasuresResult = computePivotResult({
      fields,
      records,
      definition: multipleMeasuresDefinition,
    });
    const multipleMeasures = computePivotTabularLayout({
      fields,
      definition: multipleMeasuresDefinition,
      result: multipleMeasuresResult,
    });
    expect(multipleMeasures).toMatchObject({ width: 7, height: 4 });
    expect(cell(multipleMeasures, 0, 1)).toMatchObject({
      hasChildren: true,
      memberExpansionAxis: "column",
      value: "North",
    });
    expect(cell(multipleMeasures, 0, 2)).toMatchObject({ value: "North" });
    expect(cell(multipleMeasures, 0, 2)).not.toHaveProperty("hasChildren");
    expect(plainValue(cell(multipleMeasures, 3, 1)?.value)).toBe(30);
    expect(plainValue(cell(multipleMeasures, 3, 2)?.value)).toBe(2);

    const filteredDefinition: PivotDefinition = {
      ...definition,
      filters: [{
        id: "products-over-15",
        kind: "value",
        fieldId: "product",
        measureId: "sales-sum",
        operator: "greaterThan",
        value: numberBackend.fromNumber(15),
      }],
    };
    const filteredResult = computePivotResult({
      fields,
      records,
      definition: filteredDefinition,
    });
    const filteredNorthId = filteredResult.columnTree[0]!.id;
    const filteredCollapsed = computePivotTabularLayout({
      fields,
      definition: {
        ...filteredDefinition,
        collapsedColumnMemberIds: [filteredNorthId],
      },
      result: filteredResult,
    });
    expect(filteredCollapsed).toMatchObject({ width: 3, height: 4 });
    expect(filteredCollapsed.cells.some((candidate) => (
      candidate.value === "B"
    ))).toBe(false);
    expect(plainValue(cell(filteredCollapsed, 3, 1)?.value)).toBe(20);
  });

  it("projects collapsed row and column groups from their shared aggregate", () => {
    const crossFields: readonly PivotSourceField[] = [
      { id: "region", name: "Region" },
      { id: "city", name: "City" },
      { id: "year", name: "Year" },
      { id: "quarter", name: "Quarter" },
      { id: "sales", name: "Sales" },
    ];
    const crossRecords: readonly PivotRecord[] = [
      {
        region: "East",
        city: "Boston",
        year: "FY25",
        quarter: "Q1",
        sales: numberBackend.fromNumber(10),
      },
      {
        region: "East",
        city: "Cambridge",
        year: "FY25",
        quarter: "Q2",
        sales: numberBackend.fromNumber(20),
      },
      {
        region: "West",
        city: "Miami",
        year: "FY25",
        quarter: "Q1",
        sales: numberBackend.fromNumber(5),
      },
      {
        region: "West",
        city: "Miami",
        year: "FY26",
        quarter: "Q1",
        sales: numberBackend.fromNumber(7),
      },
    ];
    const definition: PivotDefinition = {
      rowFieldIds: ["region", "city"],
      columnFieldIds: ["year", "quarter"],
      filters: [],
      measures: [{
        id: "sales-sum",
        sourceFieldId: "sales",
        caption: "Sum of Sales",
        summarizeBy: "sum",
      }],
    };
    const result = computePivotResult({
      fields: crossFields,
      records: crossRecords,
      definition,
    });
    const eastId = result.rowTree[0]!.id;
    const fy25Id = result.columnTree[0]!.id;
    const groupIntersection = result.groupCells.find((candidate) => (
      candidate.coordinates.row[
        candidate.coordinates.row.length - 1
      ]?.memberId === eastId
      && candidate.coordinates.column[
        candidate.coordinates.column.length - 1
      ]?.memberId === fy25Id
    ));

    expect(groupIntersection).toMatchObject({
      role: "subtotal",
      value: numberBackend.fromNumber(30),
    });
    const layout = computePivotTabularLayout({
      fields: crossFields,
      definition: {
        ...definition,
        collapsedRowMemberIds: [eastId],
        collapsedColumnMemberIds: [fy25Id],
      },
      result,
    });

    expect(layout).toMatchObject({ width: 5, height: 6 });
    expect(cell(layout, 0, 2)).toMatchObject({
      isCollapsed: true,
      memberExpansionAxis: "column",
      value: "FY25",
    });
    expect(cell(layout, 3, 0)).toMatchObject({
      isCollapsed: true,
      memberExpansionAxis: "row",
      value: "East",
    });
    expect(cell(layout, 3, 2)).toMatchObject({
      role: "subtotal",
      value: numberBackend.fromNumber(30),
    });
    expect(result.cells.some((candidate) => (
      candidate.coordinates.row.some((member) => member.value === "Boston")
      && candidate.coordinates.column.some((member) => member.value === "Q1")
      && plainValue(candidate.value) === 10
    ))).toBe(true);
  });

  it("uses one label column and one row for a no-axis report", () => {
    const definition: PivotDefinition = {
      rowFieldIds: [],
      columnFieldIds: [],
      filters: [],
      measures: [
        {
          id: "sales-sum",
          sourceFieldId: "sales",
          caption: "Sum of Sales",
          summarizeBy: "sum",
        },
        {
          id: "sales-count",
          sourceFieldId: "sales",
          caption: "Count of Sales",
          summarizeBy: "count",
        },
      ],
    };
    const result = computePivotResult({ fields, records, definition });
    const layout = computePivotTabularLayout({ fields, definition, result });

    expect(layout).toMatchObject({
      width: 3,
      height: 2,
      headerRowCount: 1,
      rowHeaderColumnCount: 1,
    });
    expect(cell(layout, 0, 0)?.role).toBe("blank");
    expect(cell(layout, 0, 1)?.value).toBe("Sum of Sales");
    expect(cell(layout, 1, 0)).toMatchObject({
      role: "grandTotalLabel",
      value: "Grand Total",
    });
    expect(cell(layout, 1, 1)?.role).toBe("grandTotal");
    expect(plainValue(cell(layout, 1, 1)?.value)).toBe(37);
    expect(plainValue(cell(layout, 1, 2)?.value)).toBe(3);
  });

  it("carries temporal field semantics into generated member cells", () => {
    const datedFields: readonly PivotSourceField[] = [
      { id: "date", kind: "date", name: "Date", displayFormat: "yyyy-mm-dd" },
      { id: "sales", kind: "number", name: "Sales" },
    ];
    const datedRecords: readonly PivotRecord[] = [{
      date: numberBackend.fromNumber(46023),
      sales: numberBackend.fromNumber(10),
    }];
    const definition: PivotDefinition = {
      rowFieldIds: ["date"],
      columnFieldIds: [],
      filters: [],
      measures: [{
        id: "sales-sum",
        sourceFieldId: "sales",
        caption: "Sum of Sales",
        summarizeBy: "sum",
      }],
    };
    const result = computePivotResult({
      fields: datedFields,
      records: datedRecords,
      definition,
    });
    const layout = computePivotTabularLayout({
      fields: datedFields,
      definition,
      result,
    });

    expect(cell(layout, 1, 0)).toMatchObject({
      fieldId: "date",
      role: "rowMember",
      displayFormat: "yyyy-mm-dd",
    });
    expect(cell(layout, 1, 0)?.source).toBeUndefined();
    const columnDefinition = {...definition, rowFieldIds: [], columnFieldIds: ["date"]};
    const columnResult = computePivotResult({fields: datedFields, records: datedRecords, definition: columnDefinition});
    const columnLayout = computePivotTabularLayout({fields: datedFields, definition: columnDefinition, result: columnResult});
    expect(columnLayout.cells.find(cell => cell.role === "columnMember")).toMatchObject({
      fieldId: "date", displayFormat: "yyyy-mm-dd",
    });
    const columnMembers = columnLayout.cells.filter(cell => cell.role === "columnMember");
    expect(columnMembers).toHaveLength(1);
    expect(columnMembers[0].source).toBeUndefined();
  });

  it("derives an inclusive generated region from an anchor and layout", () => {
    const region = createPivotGeneratedRegion(
      "sheet_1",
      { row: 4, col: 3 },
      { width: 7, height: 5 },
    );
    expect(region).toEqual({
      sheetId: "sheet_1",
      anchor: { row: 4, col: 3 },
      range: {
        start: { row: 4, col: 3 },
        end: { row: 8, col: 9 },
      },
      width: 7,
      height: 5,
    });
  });
});

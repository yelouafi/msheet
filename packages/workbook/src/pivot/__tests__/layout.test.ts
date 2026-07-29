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
} from "../../index";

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
    expect(cell(layout, 2, 0)).toMatchObject({
      role: "rowMember",
      value: "North",
      fieldId: "region",
    });
    expect(cell(layout, 2, 1)?.role).toBe("value");
    expect(plainValue(cell(layout, 2, 1)?.value)).toBe(10);
    expect(cell(layout, 2, 6)?.role).toBe("rowGrandTotal");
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
      { id: "date", kind: "date", name: "Date" },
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
      source: {
        kind: "temporal",
        temporalKind: "date",
      },
    });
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

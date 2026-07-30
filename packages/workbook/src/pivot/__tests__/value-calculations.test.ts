import { ErrorType, SpreadsheetError } from "@msheet/core/errors";
import {
  isNumericValue,
  numberBackend,
  numericToApproxNumber,
} from "@msheet/core/numeric";
import { describe, expect, it } from "vitest";
import {
  computePivotResult,
  computePivotTabularLayout,
  DEFAULT_PIVOT_PERCENT_DISPLAY_FORMAT,
  type PivotDefinition,
  type PivotRecord,
  type PivotResult,
  type PivotResultCell,
  type PivotSourceField,
} from "../index";

const fields: readonly PivotSourceField[] = [
  { id: "region", kind: "text", name: "Region" },
  { id: "product", kind: "text", name: "Product" },
  { id: "sales", kind: "number", name: "Sales" },
];

const rawSalesMeasure = {
  id: "sales-raw",
  sourceFieldId: "sales",
  caption: "Sum of Sales",
  summarizeBy: "sum" as const,
};

const percentSalesMeasure = {
  id: "sales-percent",
  sourceFieldId: "sales",
  caption: "% of Grand Total",
  summarizeBy: "sum" as const,
  showValuesAs: "percentOfGrandTotal" as const,
};

function numeric(value: number) {
  return numberBackend.fromNumber(value);
}

function approximateValue(cell: PivotResultCell | undefined): number | null {
  return cell && isNumericValue(cell.value)
    ? numericToApproxNumber(cell.value)
    : null;
}

function findCell(
  result: PivotResult,
  measureId: string,
  row: readonly string[],
  column: readonly string[],
  role?: PivotResultCell["role"],
): PivotResultCell | undefined {
  return result.cells.find((cell) => (
    cell.coordinates.measureId === measureId
    && (!role || cell.role === role)
    && cell.coordinates.row.map((member) => member.value).join("|")
      === row.join("|")
    && cell.coordinates.column.map((member) => member.value).join("|")
      === column.join("|")
  ));
}

describe("PivotTable Show Values As calculations", () => {
  it("computes percent of grand total after base aggregation", () => {
    const records: readonly PivotRecord[] = [
      { region: "East", product: "A", sales: numeric(20) },
      { region: "East", product: "B", sales: numeric(30) },
      { region: "West", product: "A", sales: numeric(50) },
    ];
    const definition: PivotDefinition = {
      rowFieldIds: ["region"],
      columnFieldIds: ["product"],
      filters: [],
      measures: [rawSalesMeasure, percentSalesMeasure],
    };

    const result = computePivotResult({ fields, records, definition });

    expect(approximateValue(
      findCell(result, "sales-raw", ["East"], ["A"]),
    )).toBe(20);
    expect(approximateValue(
      findCell(result, "sales-percent", ["East"], ["A"]),
    )).toBeCloseTo(0.2);
    expect(approximateValue(
      findCell(result, "sales-percent", ["East"], ["B"]),
    )).toBeCloseTo(0.3);
    expect(approximateValue(
      findCell(result, "sales-percent", ["West"], ["A"]),
    )).toBeCloseTo(0.5);
    expect(approximateValue(
      findCell(
        result,
        "sales-percent",
        ["East"],
        [],
        "rowGrandTotal",
      ),
    )).toBeCloseTo(0.5);
    expect(approximateValue(
      findCell(
        result,
        "sales-percent",
        [],
        ["A"],
        "columnGrandTotal",
      ),
    )).toBeCloseTo(0.7);
    expect(approximateValue(
      findCell(result, "sales-percent", [], [], "grandTotal"),
    )).toBe(1);
    expect(result.measures[1]).toMatchObject({
      id: "sales-percent",
      displayFormat: DEFAULT_PIVOT_PERCENT_DISPLAY_FORMAT,
      showValuesAs: "percentOfGrandTotal",
    });

    const layout = computePivotTabularLayout({
      fields,
      definition,
      result,
    });
    expect(layout.cells.find((cell) => (
      cell.measureId === "sales-percent"
      && cell.role === "value"
      && isNumericValue(cell.value)
      && numericToApproxNumber(cell.value) === 0.2
    ))).toMatchObject({
      displayFormat: DEFAULT_PIVOT_PERCENT_DISPLAY_FORMAT,
    });
  });

  it("keeps value filters on base aggregates before percentage projection", () => {
    const records: readonly PivotRecord[] = [
      { region: "East", product: "A", sales: numeric(30) },
      { region: "West", product: "A", sales: numeric(70) },
    ];
    const result = computePivotResult({
      fields,
      records,
      definition: {
        rowFieldIds: ["region"],
        columnFieldIds: [],
        filters: [{
          id: "sales-over-50",
          kind: "value",
          fieldId: "region",
          measureId: "sales-percent",
          operator: "greaterThan",
          value: numeric(50),
        }],
        measures: [percentSalesMeasure],
      },
    });

    expect(result.rowTree.map((member) => member.value)).toEqual(["West"]);
    expect(approximateValue(
      findCell(result, "sales-percent", ["West"], []),
    )).toBe(1);
    expect(approximateValue(
      findCell(result, "sales-percent", [], [], "grandTotal"),
    )).toBe(1);
  });

  it("projects subtotals and collapsed group aggregates against the grand total", () => {
    const nestedFields: readonly PivotSourceField[] = [
      { id: "region", kind: "text", name: "Region" },
      { id: "city", kind: "text", name: "City" },
      { id: "sales", kind: "number", name: "Sales" },
    ];
    const records: readonly PivotRecord[] = [
      { region: "East", city: "Boston", sales: numeric(20) },
      { region: "East", city: "Cambridge", sales: numeric(30) },
      { region: "West", city: "Miami", sales: numeric(50) },
    ];
    const baseDefinition: PivotDefinition = {
      rowFieldIds: ["region", "city"],
      columnFieldIds: [],
      filters: [],
      subtotals: [{ fieldId: "region", mode: "automatic" }],
      measures: [percentSalesMeasure],
    };
    const expanded = computePivotResult({
      fields: nestedFields,
      records,
      definition: baseDefinition,
    });
    const eastMemberId = expanded.rowTree[0]?.id;
    if (!eastMemberId) throw new Error("Expected East member.");

    const result = computePivotResult({
      fields: nestedFields,
      records,
      definition: {
        ...baseDefinition,
        collapsedRowMemberIds: [eastMemberId],
      },
    });
    expect(approximateValue(
      findCell(
        result,
        "sales-percent",
        ["East"],
        [],
        "rowSubtotal",
      ),
    )).toBeCloseTo(0.5);
    const eastGroup = result.groupCells.find((cell) => (
      cell.coordinates.measureId === "sales-percent"
      && cell.coordinates.row[cell.coordinates.row.length - 1]?.value
        === "East"
      && cell.coordinates.column.length === 0
    ));
    expect(approximateValue(eastGroup)).toBeCloseTo(0.5);
  });

  it("returns division errors when the grand total is zero", () => {
    const records: readonly PivotRecord[] = [
      { region: "East", product: "A", sales: numeric(10) },
      { region: "West", product: "A", sales: numeric(-10) },
    ];
    const result = computePivotResult({
      fields,
      records,
      definition: {
        rowFieldIds: ["region"],
        columnFieldIds: [],
        filters: [],
        measures: [percentSalesMeasure],
      },
    });

    for (const cell of result.cells) {
      expect(cell.value).toBeInstanceOf(SpreadsheetError);
      expect((cell.value as SpreadsheetError).type).toBe(ErrorType.DIV0);
    }
  });

  it("rejects unsupported Show Values As modes", () => {
    expect(() => computePivotResult({
      fields,
      records: [],
      definition: {
        rowFieldIds: ["region"],
        columnFieldIds: [],
        filters: [],
        measures: [{
          ...percentSalesMeasure,
          showValuesAs: "percentOfMoon" as "percentOfGrandTotal",
        }],
      },
    })).toThrowError(expect.objectContaining({
      code: "invalidDefinition",
    }));
  });
});

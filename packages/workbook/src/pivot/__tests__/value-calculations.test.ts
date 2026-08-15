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
  valueCalculation: { kind: "percentOfGrandTotal" as const },
};

const percentOfRowSalesMeasure = {
  id: "sales-percent-row",
  sourceFieldId: "sales",
  caption: "% of Row Total",
  summarizeBy: "sum" as const,
  valueCalculation: { kind: "percentOfRowTotal" as const },
};

const percentOfColumnSalesMeasure = {
  id: "sales-percent-column",
  sourceFieldId: "sales",
  caption: "% of Column Total",
  summarizeBy: "sum" as const,
  valueCalculation: { kind: "percentOfColumnTotal" as const },
};

const percentOfParentRowSalesMeasure = {
  id: "sales-percent-parent-row",
  sourceFieldId: "sales",
  caption: "% of Parent Row Total",
  summarizeBy: "sum" as const,
  valueCalculation: { kind: "percentOfParentRowTotal" as const },
};

const percentOfParentColumnSalesMeasure = {
  id: "sales-percent-parent-column",
  sourceFieldId: "sales",
  caption: "% of Parent Column Total",
  summarizeBy: "sum" as const,
  valueCalculation: { kind: "percentOfParentColumnTotal" as const },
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
      valueCalculation: { kind: "percentOfGrandTotal" },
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

  it("computes percent of row and column totals from semantic coordinates", () => {
    const records: readonly PivotRecord[] = [
      { region: "East", product: "A", sales: numeric(20) },
      { region: "East", product: "B", sales: numeric(30) },
      { region: "West", product: "A", sales: numeric(50) },
    ];
    const result = computePivotResult({
      fields,
      records,
      definition: {
        rowFieldIds: ["region"],
        columnFieldIds: ["product"],
        filters: [],
        measures: [
          rawSalesMeasure,
          percentOfRowSalesMeasure,
          percentOfColumnSalesMeasure,
        ],
      },
    });

    expect(approximateValue(
      findCell(result, "sales-raw", ["East"], ["A"]),
    )).toBe(20);
    expect(approximateValue(
      findCell(result, "sales-percent-row", ["East"], ["A"]),
    )).toBeCloseTo(0.4);
    expect(approximateValue(
      findCell(result, "sales-percent-row", ["East"], ["B"]),
    )).toBeCloseTo(0.6);
    expect(approximateValue(
      findCell(result, "sales-percent-row", ["West"], ["A"]),
    )).toBe(1);
    expect(approximateValue(
      findCell(
        result,
        "sales-percent-row",
        ["East"],
        [],
        "rowGrandTotal",
      ),
    )).toBe(1);
    expect(approximateValue(
      findCell(result, "sales-percent-column", ["East"], ["A"]),
    )).toBeCloseTo(2 / 7);
    expect(approximateValue(
      findCell(result, "sales-percent-column", ["West"], ["A"]),
    )).toBeCloseTo(5 / 7);
    expect(approximateValue(
      findCell(result, "sales-percent-column", ["East"], ["B"]),
    )).toBe(1);
    expect(approximateValue(
      findCell(
        result,
        "sales-percent-column",
        [],
        ["A"],
        "columnGrandTotal",
      ),
    )).toBe(1);
    expect(approximateValue(
      findCell(
        result,
        "sales-percent-column",
        ["East"],
        [],
        "rowGrandTotal",
      ),
    )).toBeCloseTo(0.5);
    expect(approximateValue(
      findCell(
        result,
        "sales-percent-column",
        [],
        [],
        "grandTotal",
      ),
    )).toBe(1);
    expect(result.measures.slice(1)).toMatchObject([
      {
        valueCalculation: { kind: "percentOfRowTotal" },
        displayFormat: DEFAULT_PIVOT_PERCENT_DISPLAY_FORMAT,
      },
      {
        valueCalculation: { kind: "percentOfColumnTotal" },
        displayFormat: DEFAULT_PIVOT_PERCENT_DISPLAY_FORMAT,
      },
    ]);
  });

  it("resolves nested subtotal, group, and parent denominators", () => {
    const nestedFields: readonly PivotSourceField[] = [
      { id: "region", kind: "text", name: "Region" },
      { id: "city", kind: "text", name: "City" },
      { id: "year", kind: "text", name: "Year" },
      { id: "quarter", kind: "text", name: "Quarter" },
      { id: "sales", kind: "number", name: "Sales" },
    ];
    const records: readonly PivotRecord[] = [
      {
        region: "East",
        city: "Boston",
        year: "FY25",
        quarter: "Q1",
        sales: numeric(10),
      },
      {
        region: "East",
        city: "Boston",
        year: "FY25",
        quarter: "Q2",
        sales: numeric(30),
      },
      {
        region: "East",
        city: "Boston",
        year: "FY26",
        quarter: "Q1",
        sales: numeric(10),
      },
      {
        region: "East",
        city: "Cambridge",
        year: "FY25",
        quarter: "Q1",
        sales: numeric(10),
      },
      {
        region: "West",
        city: "Miami",
        year: "FY25",
        quarter: "Q1",
        sales: numeric(40),
      },
    ];
    const result = computePivotResult({
      fields: nestedFields,
      records,
      definition: {
        rowFieldIds: ["region", "city"],
        columnFieldIds: ["year", "quarter"],
        filters: [],
        subtotals: [
          { fieldId: "region", mode: "automatic" },
          { fieldId: "year", mode: "automatic" },
        ],
        measures: [
          percentOfRowSalesMeasure,
          percentOfColumnSalesMeasure,
          percentOfParentRowSalesMeasure,
          percentOfParentColumnSalesMeasure,
        ],
      },
    });

    expect(approximateValue(findCell(
      result,
      "sales-percent-row",
      ["East", "Boston"],
      ["FY25", "Q1"],
    ))).toBeCloseTo(0.2);
    expect(approximateValue(findCell(
      result,
      "sales-percent-column",
      ["East", "Boston"],
      ["FY25", "Q1"],
    ))).toBeCloseTo(1 / 6);
    expect(approximateValue(findCell(
      result,
      "sales-percent-row",
      ["East"],
      ["FY25"],
      "subtotal",
    ))).toBeCloseTo(5 / 6);
    expect(approximateValue(findCell(
      result,
      "sales-percent-column",
      ["East"],
      ["FY25"],
      "subtotal",
    ))).toBeCloseTo(5 / 9);
    expect(approximateValue(findCell(
      result,
      "sales-percent-parent-row",
      ["East", "Boston"],
      ["FY25", "Q1"],
    ))).toBeCloseTo(0.5);
    expect(approximateValue(findCell(
      result,
      "sales-percent-parent-column",
      ["East", "Boston"],
      ["FY25", "Q1"],
    ))).toBeCloseTo(0.25);
    expect(approximateValue(findCell(
      result,
      "sales-percent-parent-row",
      ["East"],
      ["FY25"],
      "subtotal",
    ))).toBeCloseTo(5 / 9);
    expect(approximateValue(findCell(
      result,
      "sales-percent-parent-column",
      ["East"],
      ["FY25"],
      "subtotal",
    ))).toBeCloseTo(5 / 6);
    expect(approximateValue(findCell(
      result,
      "sales-percent-parent-row",
      ["East", "Boston"],
      [],
      "rowGrandTotal",
    ))).toBeCloseTo(5 / 6);
    expect(approximateValue(findCell(
      result,
      "sales-percent-parent-column",
      [],
      ["FY25", "Q1"],
      "columnGrandTotal",
    ))).toBeCloseTo(2 / 3);
    expect(approximateValue(findCell(
      result,
      "sales-percent-parent-row",
      [],
      [],
      "grandTotal",
    ))).toBe(1);
    expect(approximateValue(findCell(
      result,
      "sales-percent-parent-column",
      [],
      [],
      "grandTotal",
    ))).toBe(1);

    const rowGroup = result.groupCells.find((cell) => (
      cell.coordinates.measureId === "sales-percent-row"
      && cell.coordinates.row[cell.coordinates.row.length - 1]?.value
        === "East"
      && cell.coordinates.column[cell.coordinates.column.length - 1]?.value
        === "FY25"
    ));
    const columnGroup = result.groupCells.find((cell) => (
      cell.coordinates.measureId === "sales-percent-column"
      && cell.coordinates.row[cell.coordinates.row.length - 1]?.value
        === "East"
      && cell.coordinates.column[cell.coordinates.column.length - 1]?.value
        === "FY25"
    ));
    const parentRowGroup = result.groupCells.find((cell) => (
      cell.coordinates.measureId === "sales-percent-parent-row"
      && cell.coordinates.row[cell.coordinates.row.length - 1]?.value
        === "East"
      && cell.coordinates.column[cell.coordinates.column.length - 1]?.value
        === "FY25"
    ));
    const parentColumnGroup = result.groupCells.find((cell) => (
      cell.coordinates.measureId === "sales-percent-parent-column"
      && cell.coordinates.row[cell.coordinates.row.length - 1]?.value
        === "East"
      && cell.coordinates.column[cell.coordinates.column.length - 1]?.value
        === "FY25"
    ));
    expect(approximateValue(rowGroup)).toBeCloseTo(5 / 6);
    expect(approximateValue(columnGroup)).toBeCloseTo(5 / 9);
    expect(approximateValue(parentRowGroup)).toBeCloseTo(5 / 9);
    expect(approximateValue(parentColumnGroup)).toBeCloseTo(5 / 6);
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

  it("returns division errors for zero row and column denominators", () => {
    const records: readonly PivotRecord[] = [
      { region: "East", product: "A", sales: numeric(10) },
      { region: "East", product: "B", sales: numeric(-10) },
      { region: "West", product: "A", sales: numeric(-10) },
      { region: "West", product: "B", sales: numeric(30) },
    ];
    const result = computePivotResult({
      fields,
      records,
      definition: {
        rowFieldIds: ["region"],
        columnFieldIds: ["product"],
        filters: [],
        measures: [
          percentOfRowSalesMeasure,
          percentOfColumnSalesMeasure,
          percentOfParentRowSalesMeasure,
          percentOfParentColumnSalesMeasure,
        ],
      },
    });

    for (const product of ["A", "B"]) {
      const cell = findCell(
        result,
        "sales-percent-row",
        ["East"],
        [product],
      );
      expect(cell?.value).toBeInstanceOf(SpreadsheetError);
      expect((cell?.value as SpreadsheetError).type).toBe(ErrorType.DIV0);
    }
    for (const region of ["East", "West"]) {
      const cell = findCell(
        result,
        "sales-percent-column",
        [region],
        ["A"],
      );
      expect(cell?.value).toBeInstanceOf(SpreadsheetError);
      expect((cell?.value as SpreadsheetError).type).toBe(ErrorType.DIV0);
    }
    const parentRowCell = findCell(
      result,
      "sales-percent-parent-row",
      ["East"],
      ["A"],
    );
    expect(parentRowCell?.value).toBeInstanceOf(SpreadsheetError);
    expect((parentRowCell?.value as SpreadsheetError).type)
      .toBe(ErrorType.DIV0);
    const parentColumnCell = findCell(
      result,
      "sales-percent-parent-column",
      ["East"],
      ["A"],
    );
    expect(parentColumnCell?.value).toBeInstanceOf(SpreadsheetError);
    expect((parentColumnCell?.value as SpreadsheetError).type)
      .toBe(ErrorType.DIV0);
    expect(approximateValue(
      findCell(result, "sales-percent-row", ["West"], ["B"]),
    )).toBeCloseTo(1.5);
    expect(approximateValue(
      findCell(result, "sales-percent-column", ["West"], ["B"]),
    )).toBeCloseTo(1.5);
  });

  it("computes Difference From against sorted row peers and explicit items", () => {
    const records: readonly PivotRecord[] = [
      { region: "East", sales: numeric(10) },
      { region: "West", sales: numeric(30) },
      { region: "North", sales: numeric(20) },
    ];
    const previousMeasure = {
      ...rawSalesMeasure,
      id: "sales-difference-previous",
      caption: "Difference From Previous",
      valueCalculation: {
        kind: "differenceFrom" as const,
        baseFieldId: "region",
        baseItem: { kind: "previous" as const },
      },
    };
    const eastMeasure = {
      ...rawSalesMeasure,
      id: "sales-difference-east",
      caption: "Difference From East",
      valueCalculation: {
        kind: "differenceFrom" as const,
        baseFieldId: "region",
        baseItem: { kind: "item" as const, value: "East" },
      },
    };
    const result = computePivotResult({
      fields,
      records,
      definition: {
        rowFieldIds: ["region"],
        columnFieldIds: [],
        filters: [],
        measures: [previousMeasure, eastMeasure],
        sort: [{
          fieldId: "region",
          direction: "descending",
          by: { kind: "value", measureId: previousMeasure.id },
        }],
      },
    });

    expect(result.rowTree.map((member) => member.value)).toEqual([
      "West",
      "North",
      "East",
    ]);
    expect(findCell(
      result,
      previousMeasure.id,
      ["West"],
      [],
    )?.value).toBeNull();
    expect(approximateValue(findCell(
      result,
      previousMeasure.id,
      ["North"],
      [],
    ))).toBe(-10);
    expect(approximateValue(findCell(
      result,
      previousMeasure.id,
      ["East"],
      [],
    ))).toBe(-10);
    expect(approximateValue(findCell(
      result,
      eastMeasure.id,
      ["West"],
      [],
    ))).toBe(20);
    expect(approximateValue(findCell(
      result,
      eastMeasure.id,
      ["East"],
      [],
    ))).toBe(0);
    expect(findCell(
      result,
      previousMeasure.id,
      [],
      [],
      "grandTotal",
    )?.value).toBeNull();

    const filtered = computePivotResult({
      fields,
      records,
      definition: {
        rowFieldIds: ["region"],
        columnFieldIds: [],
        filters: [{
          id: "exclude-north",
          kind: "axisItems",
          fieldId: "region",
          mode: "exclude",
          items: ["North"],
        }],
        measures: [previousMeasure],
        sort: [{
          fieldId: "region",
          direction: "descending",
          by: { kind: "value", measureId: previousMeasure.id },
        }],
      },
    });
    expect(filtered.rowTree.map((member) => member.value)).toEqual([
      "West",
      "East",
    ]);
    expect(approximateValue(findCell(
      filtered,
      previousMeasure.id,
      ["East"],
      [],
    ))).toBe(-20);
  });

  it("resolves Difference From on columns and through nested descendants", () => {
    const nestedFields: readonly PivotSourceField[] = [
      { id: "region", kind: "text", name: "Region" },
      { id: "city", kind: "text", name: "City" },
      { id: "product", kind: "text", name: "Product" },
      { id: "sales", kind: "number", name: "Sales" },
    ];
    const columnMeasure = {
      ...rawSalesMeasure,
      id: "sales-next-product",
      valueCalculation: {
        kind: "differenceFrom" as const,
        baseFieldId: "product",
        baseItem: { kind: "next" as const },
      },
    };
    const nestedMeasure = {
      ...rawSalesMeasure,
      id: "sales-next-region",
      valueCalculation: {
        kind: "differenceFrom" as const,
        baseFieldId: "region",
        baseItem: { kind: "next" as const },
      },
    };
    const records: readonly PivotRecord[] = [
      { region: "East", city: "Boston", product: "A", sales: numeric(10) },
      { region: "East", city: "Boston", product: "B", sales: numeric(30) },
      { region: "East", city: "Cambridge", product: "A", sales: numeric(20) },
      { region: "West", city: "Boston", product: "A", sales: numeric(40) },
    ];
    const columnResult = computePivotResult({
      fields: nestedFields,
      records,
      definition: {
        rowFieldIds: ["region"],
        columnFieldIds: ["product"],
        filters: [],
        measures: [columnMeasure],
      },
    });
    expect(approximateValue(findCell(
      columnResult,
      columnMeasure.id,
      ["East"],
      ["A"],
    ))).toBe(0);
    expect(findCell(
      columnResult,
      columnMeasure.id,
      ["East"],
      ["B"],
    )?.value).toBeNull();

    const nestedResult = computePivotResult({
      fields: nestedFields,
      records,
      definition: {
        rowFieldIds: ["region", "city"],
        columnFieldIds: [],
        filters: [],
        measures: [nestedMeasure],
      },
    });
    expect(approximateValue(findCell(
      nestedResult,
      nestedMeasure.id,
      ["East", "Boston"],
      [],
    ))).toBe(0);
    expect(findCell(
      nestedResult,
      nestedMeasure.id,
      ["East", "Cambridge"],
      [],
    )?.value).toBeNull();
    expect(findCell(
      nestedResult,
      nestedMeasure.id,
      ["West", "Boston"],
      [],
    )?.value).toBeNull();
  });

  it("computes Percent Difference From and reports a zero base as DIV/0", () => {
    const previousMeasure = {
      ...rawSalesMeasure,
      id: "sales-percent-difference-previous",
      caption: "% Difference From Previous",
      valueCalculation: {
        kind: "percentDifferenceFrom" as const,
        baseFieldId: "region",
        baseItem: { kind: "previous" as const },
      },
    };
    const eastMeasure = {
      ...rawSalesMeasure,
      id: "sales-percent-difference-east",
      caption: "% Difference From East",
      valueCalculation: {
        kind: "percentDifferenceFrom" as const,
        baseFieldId: "region",
        baseItem: { kind: "item" as const, value: "East" },
      },
    };
    const result = computePivotResult({
      fields,
      records: [
        { region: "East", sales: numeric(10) },
        { region: "West", sales: numeric(30) },
        { region: "North", sales: numeric(20) },
      ],
      definition: {
        rowFieldIds: ["region"],
        columnFieldIds: [],
        filters: [],
        measures: [previousMeasure, eastMeasure],
      },
    });

    expect(findCell(
      result,
      previousMeasure.id,
      ["East"],
      [],
    )?.value).toBeNull();
    expect(approximateValue(findCell(
      result,
      previousMeasure.id,
      ["West"],
      [],
    ))).toBe(2);
    expect(approximateValue(findCell(
      result,
      previousMeasure.id,
      ["North"],
      [],
    ))).toBeCloseTo(-1 / 3);
    expect(approximateValue(findCell(
      result,
      eastMeasure.id,
      ["East"],
      [],
    ))).toBe(0);
    expect(approximateValue(findCell(
      result,
      eastMeasure.id,
      ["West"],
      [],
    ))).toBe(2);
    expect(result.measures).toMatchObject([
      {
        valueCalculation: { kind: "percentDifferenceFrom" },
        displayFormat: DEFAULT_PIVOT_PERCENT_DISPLAY_FORMAT,
      },
      {
        valueCalculation: { kind: "percentDifferenceFrom" },
        displayFormat: DEFAULT_PIVOT_PERCENT_DISPLAY_FORMAT,
      },
    ]);

    const zeroBase = computePivotResult({
      fields,
      records: [
        { region: "East", sales: numeric(0) },
        { region: "West", sales: numeric(10) },
      ],
      definition: {
        rowFieldIds: ["region"],
        columnFieldIds: [],
        filters: [],
        measures: [previousMeasure],
      },
    });
    const west = findCell(
      zeroBase,
      previousMeasure.id,
      ["West"],
      [],
    );
    expect(west?.value).toBeInstanceOf(SpreadsheetError);
    expect((west?.value as SpreadsheetError).type).toBe(ErrorType.DIV0);
  });

  it("computes Running Total in sorted and filtered sibling order", () => {
    const runningMeasure = {
      ...rawSalesMeasure,
      id: "sales-running-region",
      caption: "Running Total",
      valueCalculation: {
        kind: "runningTotal" as const,
        baseFieldId: "region",
      },
    };
    const percentRunningMeasure = {
      ...rawSalesMeasure,
      id: "sales-percent-running-region",
      caption: "% Running Total",
      valueCalculation: {
        kind: "percentRunningTotal" as const,
        baseFieldId: "region",
      },
    };
    const records: readonly PivotRecord[] = [
      { region: "East", sales: numeric(10) },
      { region: "West", sales: numeric(30) },
      { region: "North", sales: numeric(20) },
    ];
    const result = computePivotResult({
      fields,
      records,
      definition: {
        rowFieldIds: ["region"],
        columnFieldIds: [],
        filters: [],
        measures: [runningMeasure, percentRunningMeasure],
        sort: [{
          fieldId: "region",
          direction: "descending",
          by: { kind: "value", measureId: runningMeasure.id },
        }],
      },
    });

    expect(result.rowTree.map((member) => member.value)).toEqual([
      "West",
      "North",
      "East",
    ]);
    expect(approximateValue(findCell(
      result,
      runningMeasure.id,
      ["West"],
      [],
    ))).toBe(30);
    expect(approximateValue(findCell(
      result,
      runningMeasure.id,
      ["North"],
      [],
    ))).toBe(50);
    expect(approximateValue(findCell(
      result,
      runningMeasure.id,
      ["East"],
      [],
    ))).toBe(60);
    expect(approximateValue(findCell(
      result,
      runningMeasure.id,
      [],
      [],
      "grandTotal",
    ))).toBe(60);
    expect(approximateValue(findCell(
      result,
      percentRunningMeasure.id,
      ["West"],
      [],
    ))).toBeCloseTo(0.5);
    expect(approximateValue(findCell(
      result,
      percentRunningMeasure.id,
      ["North"],
      [],
    ))).toBeCloseTo(5 / 6);
    expect(approximateValue(findCell(
      result,
      percentRunningMeasure.id,
      ["East"],
      [],
    ))).toBeCloseTo(1);
    expect(approximateValue(findCell(
      result,
      percentRunningMeasure.id,
      [],
      [],
      "grandTotal",
    ))).toBeCloseTo(1);
    expect(result.measures).toContainEqual(expect.objectContaining({
      id: percentRunningMeasure.id,
      displayFormat: DEFAULT_PIVOT_PERCENT_DISPLAY_FORMAT,
    }));

    const filtered = computePivotResult({
      fields,
      records,
      definition: {
        rowFieldIds: ["region"],
        columnFieldIds: [],
        filters: [{
          id: "exclude-north",
          kind: "axisItems",
          fieldId: "region",
          mode: "exclude",
          items: ["North"],
        }],
        measures: [runningMeasure, percentRunningMeasure],
        sort: [{
          fieldId: "region",
          direction: "descending",
          by: { kind: "value", measureId: runningMeasure.id },
        }],
      },
    });
    expect(filtered.rowTree.map((member) => member.value)).toEqual([
      "West",
      "East",
    ]);
    expect(approximateValue(findCell(
      filtered,
      runningMeasure.id,
      ["East"],
      [],
    ))).toBe(40);
    expect(approximateValue(findCell(
      filtered,
      runningMeasure.id,
      [],
      [],
      "grandTotal",
    ))).toBe(40);
    expect(approximateValue(findCell(
      filtered,
      percentRunningMeasure.id,
      ["West"],
      [],
    ))).toBeCloseTo(0.75);
    expect(approximateValue(findCell(
      filtered,
      percentRunningMeasure.id,
      ["East"],
      [],
    ))).toBeCloseTo(1);
    expect(approximateValue(findCell(
      filtered,
      percentRunningMeasure.id,
      [],
      [],
      "grandTotal",
    ))).toBeCloseTo(1);

    const zeroScope = computePivotResult({
      fields,
      records: [
        { region: "East", sales: numeric(0) },
        { region: "West", sales: numeric(0) },
      ],
      definition: {
        rowFieldIds: ["region"],
        columnFieldIds: [],
        filters: [],
        measures: [percentRunningMeasure],
      },
    });
    for (const row of [["East"], ["West"], []] as const) {
      const cell = findCell(
        zeroScope,
        percentRunningMeasure.id,
        row,
        [],
        row.length === 0 ? "grandTotal" : undefined,
      );
      expect(cell?.value).toBeInstanceOf(SpreadsheetError);
      expect((cell?.value as SpreadsheetError).type).toBe(ErrorType.DIV0);
    }
  });

  it("restarts Running Total inside parents and matches nested descendants", () => {
    const nestedFields: readonly PivotSourceField[] = [
      { id: "region", kind: "text", name: "Region" },
      { id: "city", kind: "text", name: "City" },
      { id: "sales", kind: "number", name: "Sales" },
    ];
    const cityRunningMeasure = {
      ...rawSalesMeasure,
      id: "sales-running-city",
      caption: "Running Total by City",
      valueCalculation: {
        kind: "runningTotal" as const,
        baseFieldId: "city",
      },
    };
    const regionRunningMeasure = {
      ...rawSalesMeasure,
      id: "sales-running-region",
      caption: "Running Total by Region",
      valueCalculation: {
        kind: "runningTotal" as const,
        baseFieldId: "region",
      },
    };
    const cityPercentRunningMeasure = {
      ...rawSalesMeasure,
      id: "sales-percent-running-city",
      caption: "% Running Total by City",
      valueCalculation: {
        kind: "percentRunningTotal" as const,
        baseFieldId: "city",
      },
    };
    const result = computePivotResult({
      fields: nestedFields,
      records: [
        { region: "East", city: "Boston", sales: numeric(10) },
        { region: "East", city: "Cambridge", sales: numeric(20) },
        { region: "West", city: "Boston", sales: numeric(30) },
        { region: "West", city: "Miami", sales: numeric(5) },
      ],
      definition: {
        rowFieldIds: ["region", "city"],
        columnFieldIds: [],
        filters: [],
        measures: [
          cityRunningMeasure,
          regionRunningMeasure,
          cityPercentRunningMeasure,
        ],
      },
    });

    expect(approximateValue(findCell(
      result,
      cityRunningMeasure.id,
      ["East", "Boston"],
      [],
    ))).toBe(10);
    expect(approximateValue(findCell(
      result,
      cityRunningMeasure.id,
      ["East", "Cambridge"],
      [],
    ))).toBe(30);
    expect(approximateValue(findCell(
      result,
      cityRunningMeasure.id,
      ["West", "Boston"],
      [],
    ))).toBe(30);
    expect(approximateValue(findCell(
      result,
      cityRunningMeasure.id,
      ["West", "Miami"],
      [],
    ))).toBe(35);
    expect(approximateValue(findCell(
      result,
      regionRunningMeasure.id,
      ["West", "Boston"],
      [],
    ))).toBe(40);
    expect(approximateValue(findCell(
      result,
      regionRunningMeasure.id,
      ["West", "Miami"],
      [],
    ))).toBe(5);
    expect(approximateValue(findCell(
      result,
      cityRunningMeasure.id,
      [],
      [],
      "grandTotal",
    ))).toBe(65);
    expect(approximateValue(findCell(
      result,
      cityPercentRunningMeasure.id,
      ["East", "Boston"],
      [],
    ))).toBeCloseTo(1 / 3);
    expect(approximateValue(findCell(
      result,
      cityPercentRunningMeasure.id,
      ["East", "Cambridge"],
      [],
    ))).toBeCloseTo(1);
    expect(approximateValue(findCell(
      result,
      cityPercentRunningMeasure.id,
      ["West", "Boston"],
      [],
    ))).toBeCloseTo(6 / 7);
    expect(approximateValue(findCell(
      result,
      cityPercentRunningMeasure.id,
      ["West", "Miami"],
      [],
    ))).toBeCloseTo(1);

    const columnResult = computePivotResult({
      fields: nestedFields,
      records: [
        { region: "East", city: "Boston", sales: numeric(10) },
        { region: "East", city: "Cambridge", sales: numeric(20) },
        { region: "West", city: "Boston", sales: numeric(30) },
        { region: "West", city: "Miami", sales: numeric(5) },
      ],
      definition: {
        rowFieldIds: ["region"],
        columnFieldIds: ["city"],
        filters: [],
        measures: [cityRunningMeasure, cityPercentRunningMeasure],
      },
    });
    expect(approximateValue(findCell(
      columnResult,
      cityRunningMeasure.id,
      ["East"],
      ["Boston"],
    ))).toBe(10);
    expect(approximateValue(findCell(
      columnResult,
      cityRunningMeasure.id,
      ["East"],
      ["Cambridge"],
    ))).toBe(30);
    expect(approximateValue(findCell(
      columnResult,
      cityRunningMeasure.id,
      ["West"],
      ["Miami"],
    ))).toBe(35);
    expect(approximateValue(findCell(
      columnResult,
      cityRunningMeasure.id,
      ["West"],
      [],
      "rowGrandTotal",
    ))).toBe(35);
    expect(approximateValue(findCell(
      columnResult,
      cityPercentRunningMeasure.id,
      ["East"],
      ["Boston"],
    ))).toBeCloseTo(1 / 3);
    expect(approximateValue(findCell(
      columnResult,
      cityPercentRunningMeasure.id,
      ["East"],
      ["Cambridge"],
    ))).toBeCloseTo(1);
    expect(approximateValue(findCell(
      columnResult,
      cityPercentRunningMeasure.id,
      ["West"],
      ["Miami"],
    ))).toBeCloseTo(1);
    expect(approximateValue(findCell(
      columnResult,
      cityPercentRunningMeasure.id,
      ["West"],
      [],
      "rowGrandTotal",
    ))).toBeCloseTo(1);
  });

  it("ranks smallest values with Excel-style competition ties", () => {
    const rankMeasure = {
      ...rawSalesMeasure,
      id: "sales-rank-smallest",
      caption: "Rank Smallest to Largest",
      valueCalculation: {
        kind: "rankSmallestToLargest" as const,
        baseFieldId: "region",
      },
    };
    const records: readonly PivotRecord[] = [
      { region: "East", sales: numeric(10) },
      { region: "West", sales: numeric(30) },
      { region: "North", sales: numeric(20) },
      { region: "South", sales: numeric(20) },
    ];
    const result = computePivotResult({
      fields,
      records,
      definition: {
        rowFieldIds: ["region"],
        columnFieldIds: [],
        filters: [],
        measures: [rankMeasure],
        sort: [{
          fieldId: "region",
          direction: "descending",
          by: { kind: "value", measureId: rankMeasure.id },
        }],
      },
    });

    expect(approximateValue(findCell(
      result,
      rankMeasure.id,
      ["East"],
      [],
    ))).toBe(1);
    expect(approximateValue(findCell(
      result,
      rankMeasure.id,
      ["North"],
      [],
    ))).toBe(2);
    expect(approximateValue(findCell(
      result,
      rankMeasure.id,
      ["South"],
      [],
    ))).toBe(2);
    expect(approximateValue(findCell(
      result,
      rankMeasure.id,
      ["West"],
      [],
    ))).toBe(4);
    expect(findCell(
      result,
      rankMeasure.id,
      [],
      [],
      "grandTotal",
    )?.value).toBeNull();
    expect(result.measures[0]).not.toHaveProperty("displayFormat");

    const filtered = computePivotResult({
      fields,
      records,
      definition: {
        rowFieldIds: ["region"],
        columnFieldIds: [],
        filters: [{
          id: "exclude-east",
          kind: "axisItems",
          fieldId: "region",
          mode: "exclude",
          items: ["East"],
        }],
        measures: [rankMeasure],
      },
    });
    expect(approximateValue(findCell(
      filtered,
      rankMeasure.id,
      ["North"],
      [],
    ))).toBe(1);
    expect(approximateValue(findCell(
      filtered,
      rankMeasure.id,
      ["South"],
      [],
    ))).toBe(1);
    expect(approximateValue(findCell(
      filtered,
      rankMeasure.id,
      ["West"],
      [],
    ))).toBe(3);
  });

  it("ranks largest values with Excel-style competition ties", () => {
    const rankMeasure = {
      ...rawSalesMeasure,
      id: "sales-rank-largest",
      caption: "Rank Largest to Smallest",
      valueCalculation: {
        kind: "rankLargestToSmallest" as const,
        baseFieldId: "region",
      },
    };
    const records: readonly PivotRecord[] = [
      { region: "East", sales: numeric(10) },
      { region: "West", sales: numeric(30) },
      { region: "North", sales: numeric(20) },
      { region: "South", sales: numeric(20) },
    ];
    const result = computePivotResult({
      fields,
      records,
      definition: {
        rowFieldIds: ["region"],
        columnFieldIds: [],
        filters: [],
        measures: [rankMeasure],
        sort: [{
          fieldId: "region",
          direction: "ascending",
          by: { kind: "value", measureId: rankMeasure.id },
        }],
      },
    });

    expect(approximateValue(findCell(
      result,
      rankMeasure.id,
      ["East"],
      [],
    ))).toBe(4);
    expect(approximateValue(findCell(
      result,
      rankMeasure.id,
      ["North"],
      [],
    ))).toBe(2);
    expect(approximateValue(findCell(
      result,
      rankMeasure.id,
      ["South"],
      [],
    ))).toBe(2);
    expect(approximateValue(findCell(
      result,
      rankMeasure.id,
      ["West"],
      [],
    ))).toBe(1);
    expect(findCell(
      result,
      rankMeasure.id,
      [],
      [],
      "grandTotal",
    )?.value).toBeNull();
    expect(result.measures[0]).not.toHaveProperty("displayFormat");

    const filtered = computePivotResult({
      fields,
      records,
      definition: {
        rowFieldIds: ["region"],
        columnFieldIds: [],
        filters: [{
          id: "exclude-west",
          kind: "axisItems",
          fieldId: "region",
          mode: "exclude",
          items: ["West"],
        }],
        measures: [rankMeasure],
      },
    });
    expect(approximateValue(findCell(
      filtered,
      rankMeasure.id,
      ["East"],
      [],
    ))).toBe(3);
    expect(approximateValue(findCell(
      filtered,
      rankMeasure.id,
      ["North"],
      [],
    ))).toBe(1);
    expect(approximateValue(findCell(
      filtered,
      rankMeasure.id,
      ["South"],
      [],
    ))).toBe(1);
  });

  it("restarts smallest ranks inside parents and ranks column peers", () => {
    const nestedFields: readonly PivotSourceField[] = [
      { id: "region", kind: "text", name: "Region" },
      { id: "city", kind: "text", name: "City" },
      { id: "sales", kind: "number", name: "Sales" },
    ];
    const rankMeasure = {
      ...rawSalesMeasure,
      id: "sales-rank-city",
      caption: "Rank City Sales",
      valueCalculation: {
        kind: "rankSmallestToLargest" as const,
        baseFieldId: "city",
      },
    };
    const records: readonly PivotRecord[] = [
      { region: "East", city: "Boston", sales: numeric(10) },
      { region: "East", city: "Cambridge", sales: numeric(20) },
      { region: "East", city: "Miami", sales: numeric(20) },
      { region: "West", city: "Boston", sales: numeric(30) },
      { region: "West", city: "Miami", sales: numeric(5) },
    ];
    const rowResult = computePivotResult({
      fields: nestedFields,
      records,
      definition: {
        rowFieldIds: ["region", "city"],
        columnFieldIds: [],
        filters: [],
        measures: [rankMeasure],
      },
    });
    expect(approximateValue(findCell(
      rowResult,
      rankMeasure.id,
      ["East", "Boston"],
      [],
    ))).toBe(1);
    expect(approximateValue(findCell(
      rowResult,
      rankMeasure.id,
      ["East", "Cambridge"],
      [],
    ))).toBe(2);
    expect(approximateValue(findCell(
      rowResult,
      rankMeasure.id,
      ["East", "Miami"],
      [],
    ))).toBe(2);
    expect(approximateValue(findCell(
      rowResult,
      rankMeasure.id,
      ["West", "Miami"],
      [],
    ))).toBe(1);
    expect(approximateValue(findCell(
      rowResult,
      rankMeasure.id,
      ["West", "Boston"],
      [],
    ))).toBe(2);

    const columnResult = computePivotResult({
      fields: nestedFields,
      records,
      definition: {
        rowFieldIds: ["region"],
        columnFieldIds: ["city"],
        filters: [],
        measures: [rankMeasure],
      },
    });
    expect(approximateValue(findCell(
      columnResult,
      rankMeasure.id,
      ["East"],
      ["Boston"],
    ))).toBe(1);
    expect(approximateValue(findCell(
      columnResult,
      rankMeasure.id,
      ["East"],
      ["Cambridge"],
    ))).toBe(2);
    expect(approximateValue(findCell(
      columnResult,
      rankMeasure.id,
      ["East"],
      ["Miami"],
    ))).toBe(2);
    expect(findCell(
      columnResult,
      rankMeasure.id,
      ["West"],
      ["Cambridge"],
    )?.value).toBeNull();
    expect(findCell(
      columnResult,
      rankMeasure.id,
      ["West"],
      [],
      "rowGrandTotal",
    )?.value).toBeNull();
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
          valueCalculation: {
            kind: "percentOfMoon" as "percentOfGrandTotal",
          },
        }],
      },
    })).toThrowError(expect.objectContaining({
      code: "invalidDefinition",
    }));
  });

  it("rejects base-dependent calculation fields outside the axes", () => {
    expect(() => computePivotResult({
      fields,
      records: [],
      definition: {
        rowFieldIds: ["region"],
        columnFieldIds: [],
        filters: [],
        measures: [{
          ...rawSalesMeasure,
          valueCalculation: {
            kind: "percentDifferenceFrom",
            baseFieldId: "product",
            baseItem: { kind: "previous" },
          },
        }],
      },
    })).toThrowError(expect.objectContaining({
      code: "invalidDefinition",
    }));
    expect(() => computePivotResult({
      fields,
      records: [],
      definition: {
        rowFieldIds: ["region"],
        columnFieldIds: [],
        filters: [],
        measures: [{
          ...rawSalesMeasure,
          valueCalculation: {
            kind: "runningTotal",
            baseFieldId: "product",
          },
        }],
      },
    })).toThrowError(expect.objectContaining({
      code: "invalidDefinition",
    }));
    expect(() => computePivotResult({
      fields,
      records: [],
      definition: {
        rowFieldIds: ["region"],
        columnFieldIds: [],
        filters: [],
        measures: [{
          ...rawSalesMeasure,
          valueCalculation: {
            kind: "percentRunningTotal",
            baseFieldId: "product",
          },
        }],
      },
    })).toThrowError(expect.objectContaining({
      code: "invalidDefinition",
    }));
    expect(() => computePivotResult({
      fields,
      records: [],
      definition: {
        rowFieldIds: ["region"],
        columnFieldIds: [],
        filters: [],
        measures: [{
          ...rawSalesMeasure,
          valueCalculation: {
            kind: "rankSmallestToLargest",
            baseFieldId: "product",
          },
        }],
      },
    })).toThrowError(expect.objectContaining({
      code: "invalidDefinition",
    }));
    expect(() => computePivotResult({
      fields,
      records: [],
      definition: {
        rowFieldIds: ["region"],
        columnFieldIds: [],
        filters: [],
        measures: [{
          ...rawSalesMeasure,
          valueCalculation: {
            kind: "rankLargestToSmallest",
            baseFieldId: "product",
          },
        }],
      },
    })).toThrowError(expect.objectContaining({
      code: "invalidDefinition",
    }));
  });
});

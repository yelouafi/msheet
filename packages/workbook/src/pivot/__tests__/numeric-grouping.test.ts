import {
  isNumericValue,
  numberBackend,
  numericToApproxNumber,
} from "@msheet/core/numeric";
import { describe, expect, it } from "vitest";
import {
  computePivotResult,
  computePivotTabularLayout,
  getPivotNumericGroupingFieldId,
  materializePivotNumericGroupings,
  PivotComputationError,
  type PivotDefinition,
  type ResolvedPivotSource,
} from "../../index";

const sourceId = "orders";
const amountFieldId = `${sourceId}:field:1`;
const salesFieldId = `${sourceId}:field:2`;

function numeric(value: number) {
  return numberBackend.fromNumber(value);
}

function createResolvedSource(): ResolvedPivotSource {
  const amounts = [-5, 0, 9.5, 10, 19.99, 20, 30, 35];
  return {
    source: {
      id: sourceId,
      kind: "range",
      revision: 1,
      sheetId: "sheet-1",
      range: {
        start: { row: 0, col: 0 },
        end: { row: amounts.length, col: 1 },
      },
      fieldIds: [amountFieldId, salesFieldId],
    },
    sheetId: "sheet-1",
    fields: [
      {
        id: amountFieldId,
        name: "Amount",
        kind: "number",
        sourceColumn: 0,
      },
      {
        id: salesFieldId,
        name: "Sales",
        kind: "number",
        sourceColumn: 1,
      },
    ],
    records: amounts.map((amount) => ({
      [amountFieldId]: numeric(amount),
      [salesFieldId]: numeric(1),
    })),
    sourceRows: amounts.map((_, index) => index + 1),
    headerRow: 0,
    dataRange: {
      start: { row: 1, col: 0 },
      end: { row: amounts.length, col: 1 },
    },
  };
}

function createDefinition(
  axis: "row" | "column" = "row",
): PivotDefinition {
  return {
    rowFieldIds: axis === "row" ? [amountFieldId] : [],
    columnFieldIds: axis === "column" ? [amountFieldId] : [],
    filters: [],
    measures: [{
      id: "sales-count",
      sourceFieldId: salesFieldId,
      caption: "Sum of Sales",
      summarizeBy: "sum",
    }],
    numericGroupings: [{
      fieldId: amountFieldId,
      start: numeric(0),
      end: numeric(30),
      step: numeric(10),
    }],
  };
}

describe("PivotTable numeric grouping", () => {
  it("materializes ordered intervals with explicit underflow and overflow", () => {
    const source = createResolvedSource();
    const definition = createDefinition();
    const materialized = materializePivotNumericGroupings(
      source,
      definition,
      numberBackend,
    );
    const groupedFieldId = getPivotNumericGroupingFieldId(amountFieldId);

    expect(materialized.definition.rowFieldIds).toEqual([groupedFieldId]);
    expect(materialized.fields[materialized.fields.length - 1]).toMatchObject({
      id: groupedFieldId,
      name: "Amount Groups",
      kind: "text",
      numericGrouping: {
        sourceFieldId: amountFieldId,
        start: numeric(0),
        end: numeric(30),
        step: numeric(10),
      },
    });
    expect(materialized.records.map((record) => record[groupedFieldId]))
      .toEqual([
        "<0",
        "0–<10",
        "0–<10",
        "10–<20",
        "10–<20",
        "20–30",
        "20–30",
        ">30",
      ]);

    const result = computePivotResult({
      fields: source.fields,
      records: source.records,
      definition,
    });
    expect(result.rowTree.map((group) => group.value)).toEqual([
      "<0",
      "0–<10",
      "10–<20",
      "20–30",
      ">30",
    ]);
    expect(result.cells.map((cell) => (
      isNumericValue(cell.value)
        ? numericToApproxNumber(cell.value)
        : cell.value
    ))).toEqual([1, 2, 2, 2, 1, 8]);

    const layout = computePivotTabularLayout({
      fields: materialized.fields,
      definition: materialized.definition,
      result,
    });
    expect(layout.cells.find((cell) => (
      cell.role === "rowFieldHeader"
    ))?.value).toBe("Amount Groups");
  });

  it("groups column axes and remaps axis features to the derived field", () => {
    const definition = {
      ...createDefinition("column"),
      subtotals: [{ fieldId: amountFieldId, mode: "automatic" as const }],
      showItemsWithNoDataFieldIds: [amountFieldId],
      sort: [{
        fieldId: amountFieldId,
        direction: "descending" as const,
        by: { kind: "label" as const },
      }],
    };
    const materialized = materializePivotNumericGroupings(
      createResolvedSource(),
      definition,
      numberBackend,
    );
    const groupedFieldId = getPivotNumericGroupingFieldId(amountFieldId);

    expect(materialized.definition.columnFieldIds).toEqual([groupedFieldId]);
    expect(materialized.definition.subtotals).toEqual([{
      fieldId: groupedFieldId,
      mode: "automatic",
    }]);
    expect(materialized.definition.showItemsWithNoDataFieldIds)
      .toEqual([groupedFieldId]);
    expect(materialized.definition.sort).toMatchObject([{
      fieldId: groupedFieldId,
      direction: "descending",
    }]);
  });

  it("composes grouped axes with base-field value calculations", () => {
    const source = createResolvedSource();
    const definition: PivotDefinition = {
      ...createDefinition(),
      measures: [{
        ...createDefinition().measures[0]!,
        valueCalculation: {
          kind: "runningTotal",
          baseFieldId: amountFieldId,
        },
      }],
    };
    const groupedFieldId = getPivotNumericGroupingFieldId(amountFieldId);
    const materialized = materializePivotNumericGroupings(
      source,
      definition,
      numberBackend,
    );

    expect(materialized.definition.measures[0]?.valueCalculation).toEqual({
      kind: "runningTotal",
      baseFieldId: groupedFieldId,
    });
    const result = computePivotResult({
      fields: source.fields,
      records: source.records,
      definition,
    });
    expect(result.cells.map((cell) => (
      isNumericValue(cell.value)
        ? numericToApproxNumber(cell.value)
        : cell.value
    ))).toEqual([1, 3, 5, 7, 8, 8]);
  });

  it("translates explicit base items into numeric bucket members", () => {
    const source = createResolvedSource();
    const definition: PivotDefinition = {
      ...createDefinition(),
      measures: [{
        ...createDefinition().measures[0]!,
        valueCalculation: {
          kind: "differenceFrom",
          baseFieldId: amountFieldId,
          baseItem: { kind: "item", value: numeric(0) },
        },
      }],
    };
    const materialized = materializePivotNumericGroupings(
      source,
      definition,
      numberBackend,
    );

    expect(materialized.definition.measures[0]?.valueCalculation).toEqual({
      kind: "differenceFrom",
      baseFieldId: getPivotNumericGroupingFieldId(amountFieldId),
      baseItem: { kind: "item", value: "0–<10" },
    });
    const result = computePivotResult({
      fields: source.fields,
      records: source.records,
      definition,
    });
    expect(result.cells.slice(0, 5).map((cell) => (
      isNumericValue(cell.value)
        ? numericToApproxNumber(cell.value)
        : cell.value
    ))).toEqual([-1, 0, 0, 0, -1]);
  });

  it("rejects invalid intervals, nonnumeric fields, duplicates, and off-axis fields", () => {
    const source = createResolvedSource();
    const invalidRules = [
      {
        ...createDefinition(),
        numericGroupings: [{
          fieldId: amountFieldId,
          start: numeric(0),
          end: numeric(0),
          step: numeric(10),
        }],
      },
      {
        ...createDefinition(),
        numericGroupings: [{
          fieldId: amountFieldId,
          start: numeric(0),
          end: numeric(30),
          step: numeric(0),
        }],
      },
      {
        ...createDefinition(),
        numericGroupings: [{
          fieldId: salesFieldId,
          start: numeric(0),
          end: numeric(30),
          step: numeric(10),
        }],
      },
      {
        ...createDefinition(),
        rowFieldIds: [],
      },
      {
        ...createDefinition(),
        numericGroupings: [
          createDefinition().numericGroupings![0]!,
          createDefinition().numericGroupings![0]!,
        ],
      },
    ];
    const nonnumericSource: ResolvedPivotSource = {
      ...source,
      fields: source.fields.map((field) => (
        field.id === amountFieldId ? { ...field, kind: "text" } : field
      )),
    };

    for (const definition of invalidRules.slice(0, 2)) {
      expect(() => materializePivotNumericGroupings(
        source,
        definition,
        numberBackend,
      )).toThrowError(expect.objectContaining({
        code: "invalidDefinition",
      }));
    }
    expect(() => materializePivotNumericGroupings(
      source,
      invalidRules[2]!,
      numberBackend,
    )).toThrowError(PivotComputationError);
    expect(() => materializePivotNumericGroupings(
      source,
      invalidRules[3]!,
      numberBackend,
    )).toThrowError(expect.objectContaining({
      code: "invalidDefinition",
    }));
    expect(() => materializePivotNumericGroupings(
      source,
      invalidRules[4]!,
      numberBackend,
    )).toThrowError(expect.objectContaining({
      code: "invalidDefinition",
    }));
    expect(() => materializePivotNumericGroupings(
      nonnumericSource,
      createDefinition(),
      numberBackend,
    )).toThrowError(expect.objectContaining({
      code: "invalidDefinition",
    }));
  });
});

import {
  buildDateSerial,
} from "@msheet/core/temporal";
import {
  isNumericValue,
  numberBackend,
  numericToApproxNumber,
} from "@msheet/core/numeric";
import { describe, expect, it } from "vitest";
import {
  computePivotResult,
  computePivotTabularLayout,
  getPivotDateGroupingMonthMemberValue,
  materializePivotDateGroupings,
  PivotComputationError,
  type PivotDefinition,
  type PivotDateGroupingLevel,
  type ResolvedPivotSource,
} from "../index";

const sourceId = "orders";
const dateFieldId = `${sourceId}:field:1`;
const salesFieldId = `${sourceId}:field:2`;

function numeric(value: number) {
  return numberBackend.fromNumber(value);
}

function createResolvedSource(): ResolvedPivotSource {
  return {
    source: {
      id: sourceId,
      kind: "range",
      revision: 1,
      sheetId: "sheet-1",
      range: {
        start: { row: 0, col: 0 },
        end: { row: 4, col: 1 },
      },
      fieldIds: [dateFieldId, salesFieldId],
    },
    sheetId: "sheet-1",
    fields: [
      {
        id: dateFieldId,
        name: "Order Date",
        kind: "date",
        sourceColumn: 0,
      },
      {
        id: salesFieldId,
        name: "Sales",
        kind: "number",
        sourceColumn: 1,
      },
    ],
    records: [
      {
        [dateFieldId]: numeric(buildDateSerial(2025, 3, 15)),
        [salesFieldId]: numeric(10),
      },
      {
        [dateFieldId]: numeric(buildDateSerial(2024, 12, 20)),
        [salesFieldId]: numeric(20),
      },
      {
        [dateFieldId]: numeric(buildDateSerial(2025, 1, 5)),
        [salesFieldId]: numeric(30),
      },
      {
        [dateFieldId]: numeric(buildDateSerial(2025, 4, 2)),
        [salesFieldId]: numeric(40),
      },
    ],
    sourceRows: [1, 2, 3, 4],
    headerRow: 0,
    dataRange: {
      start: { row: 1, col: 0 },
      end: { row: 4, col: 1 },
    },
  };
}

function createDefinition(
  levels: readonly PivotDateGroupingLevel[],
): PivotDefinition {
  return {
    rowFieldIds: [dateFieldId],
    columnFieldIds: [],
    filters: [],
    measures: [{
      id: "sales-sum",
      sourceFieldId: salesFieldId,
      caption: "Sum of Sales",
      summarizeBy: "sum",
    }],
    dateGroupings: [{ fieldId: dateFieldId, levels }],
  };
}

describe("PivotTable date grouping", () => {
  it("materializes a stable Years > Quarters > Months hierarchy", () => {
    const source = createResolvedSource();
    const definition = createDefinition(["year", "quarter", "month"]);
    const materialized = materializePivotDateGroupings(
      source,
      definition,
      numberBackend,
      "en-US",
    );

    expect(materialized.definition.rowFieldIds).toEqual([
      `${dateFieldId}:date-group:year`,
      `${dateFieldId}:date-group:quarter`,
      `${dateFieldId}:date-group:month`,
    ]);
    expect(materialized.fields.slice(-3)).toMatchObject([
      { name: "Years", dateGrouping: { level: "year" } },
      { name: "Quarters", dateGrouping: { level: "quarter" } },
      { name: "Months", dateGrouping: { level: "month" } },
    ]);
    expect(materialized.records).toHaveLength(4);
    const january = getPivotDateGroupingMonthMemberValue(1);
    const march = getPivotDateGroupingMonthMemberValue(3);
    const april = getPivotDateGroupingMonthMemberValue(4);
    const december = getPivotDateGroupingMonthMemberValue(12);
    expect(materialized.records[0]).toMatchObject({
      [`${dateFieldId}:date-group:year`]: "2025",
      [`${dateFieldId}:date-group:quarter`]: "Q1",
      [`${dateFieldId}:date-group:month`]: march,
    });
    expect(materialized.records[1]).toMatchObject({
      [`${dateFieldId}:date-group:year`]: "2024",
      [`${dateFieldId}:date-group:quarter`]: "Q4",
      [`${dateFieldId}:date-group:month`]: december,
    });

    const result = computePivotResult({
      fields: source.fields,
      records: source.records,
      definition,
      locale: "en-US",
    });
    expect(result.rowTree.map((year) => ({
      value: year.value,
      quarters: year.children.map((quarter) => ({
        value: quarter.value,
        months: quarter.children.map((month) => month.value),
      })),
    }))).toEqual([
      {
        value: "2024",
        quarters: [{ value: "Q4", months: [december] }],
      },
      {
        value: "2025",
        quarters: [
          { value: "Q1", months: [january, march] },
          { value: "Q2", months: [april] },
        ],
      },
    ]);

    const layout = computePivotTabularLayout({
      fields: materialized.fields,
      definition: materialized.definition,
      result,
    });
    expect(layout).toMatchObject({
      width: 4,
      height: 6,
      rowHeaderColumnCount: 3,
    });
    expect(layout.cells.filter((cell) => cell.role === "rowFieldHeader")
      .map((cell) => cell.value)).toEqual([
      "Years",
      "Quarters",
      "Months",
    ]);
    const januaryValue = layout.cells.find((cell) => (
      cell.coordinates?.row.map((member) => member.value).join("/") ===
      `2025/Q1/${january}`
    ))?.value;
    expect(isNumericValue(januaryValue)
      ? numericToApproxNumber(januaryValue)
      : null).toBe(30);
    expect(layout.cells.filter((cell) => cell.role === "rowMember")
      .map((cell) => cell.value)).toEqual(expect.arrayContaining([
        "January",
        "March",
        "April",
        "December",
      ]));
  });

  it("keeps month member identity stable while localizing display labels", () => {
    const source = createResolvedSource();
    const definition = createDefinition(["month"]);
    const enMaterialized = materializePivotDateGroupings(
      source,
      definition,
      numberBackend,
      "en-US",
    );
    const frMaterialized = materializePivotDateGroupings(
      source,
      definition,
      numberBackend,
      "fr-FR",
    );
    const enResult = computePivotResult({
      fields: source.fields,
      records: source.records,
      definition,
      locale: "en-US",
    });
    const frResult = computePivotResult({
      fields: source.fields,
      records: source.records,
      definition,
      locale: "fr-FR",
    });

    expect(frResult.rowTree.map((member) => member.id))
      .toEqual(enResult.rowTree.map((member) => member.id));
    expect(frResult.rowTree.map((member) => member.value))
      .toEqual(enResult.rowTree.map((member) => member.value));

    const enLayout = computePivotTabularLayout({
      fields: enMaterialized.fields,
      definition: enMaterialized.definition,
      result: enResult,
    });
    const frLayout = computePivotTabularLayout({
      fields: frMaterialized.fields,
      definition: frMaterialized.definition,
      result: frResult,
    });
    expect(enLayout.cells.some((cell) => (
      cell.role === "rowMember" && cell.value === "January"
    ))).toBe(true);
    expect(frLayout.cells.some((cell) => (
      cell.role === "rowMember" && cell.value === "janvier"
    ))).toBe(true);
  });

  it("remaps base-field value calculations to the deepest grouped level", () => {
    const source = createResolvedSource();
    const definition: PivotDefinition = {
      ...createDefinition(["year", "quarter", "month"]),
      measures: [{
        ...createDefinition(["year"]).measures[0]!,
        valueCalculation: {
          kind: "runningTotal",
          baseFieldId: dateFieldId,
        },
      }],
    };
    const materialized = materializePivotDateGroupings(
      source,
      definition,
      numberBackend,
      "en-US",
    );

    expect(materialized.definition.measures[0]?.valueCalculation)
      .toEqual({
        kind: "runningTotal",
        baseFieldId: `${dateFieldId}:date-group:month`,
      });
    expect(() => computePivotResult({
      fields: source.fields,
      records: source.records,
      definition,
      locale: "en-US",
    })).not.toThrow();
  });

  it("translates explicit base items into date-group members", () => {
    const source = createResolvedSource();
    const definition: PivotDefinition = {
      ...createDefinition(["month"]),
      measures: [{
        ...createDefinition(["month"]).measures[0]!,
        valueCalculation: {
          kind: "percentDifferenceFrom",
          baseFieldId: dateFieldId,
          baseItem: {
            kind: "item",
            value: numeric(buildDateSerial(2025, 1, 5)),
          },
        },
      }],
    };
    const materialized = materializePivotDateGroupings(
      source,
      definition,
      numberBackend,
      "en-US",
    );

    expect(materialized.definition.measures[0]?.valueCalculation).toEqual({
      kind: "percentDifferenceFrom",
      baseFieldId: `${dateFieldId}:date-group:month`,
      baseItem: {
        kind: "item",
        value: getPivotDateGroupingMonthMemberValue(1),
      },
    });
    expect(computePivotResult({
      fields: source.fields,
      records: source.records,
      definition,
      locale: "en-US",
    }).cells.some((cell) => cell.value !== null)).toBe(true);
  });

  it("groups individual days as chronologically sorted ISO dates", () => {
    const source = createResolvedSource();
    const definition = createDefinition(["day"]);
    const result = computePivotResult({
      fields: source.fields,
      records: source.records,
      definition,
    });

    expect(result.rowTree.map((day) => day.value)).toEqual([
      "2024-12-20",
      "2025-01-05",
      "2025-03-15",
      "2025-04-02",
    ]);
  });

  it("rejects unsupported combinations, non-date fields, and off-axis fields", () => {
    expect(() => materializePivotDateGroupings(
      createResolvedSource(),
      createDefinition(
        ["month", "year"] as unknown as readonly PivotDateGroupingLevel[],
      ),
      numberBackend,
    )).toThrowError(expect.objectContaining({
      code: "invalidDefinition",
    }));

    expect(() => materializePivotDateGroupings(
      createResolvedSource(),
      {
        ...createDefinition(["year"]),
        dateGroupings: [{ fieldId: salesFieldId, levels: ["year"] }],
      },
      numberBackend,
    )).toThrowError(PivotComputationError);

    expect(() => materializePivotDateGroupings(
      createResolvedSource(),
      {
        ...createDefinition(["year"]),
        rowFieldIds: [],
      },
      numberBackend,
    )).toThrowError(expect.objectContaining({
      code: "invalidDefinition",
    }));
  });
});

it('groups early Excel serials by 1900 year and January/February and retains day-zero key', () => {
  const source = createResolvedSource();
  source.records = [
    {[dateFieldId]: numeric(1), [salesFieldId]: numeric(10)},
    {[dateFieldId]: numeric(60), [salesFieldId]: numeric(20)},
  ];
  const grouped = materializePivotDateGroupings(source, createDefinition(['year', 'month']), numberBackend, 'en-US');
  expect(grouped.fields).toHaveLength(4);
  expect(grouped.records).toHaveLength(2);
  expect(grouped.records).toEqual([
    {[dateFieldId]: numeric(1), [salesFieldId]: numeric(10), [`${dateFieldId}:date-group:year`]: '1900', [`${dateFieldId}:date-group:month`]: '\u0000pivot-date-month:01'},
    {[dateFieldId]: numeric(60), [salesFieldId]: numeric(20), [`${dateFieldId}:date-group:year`]: '1900', [`${dateFieldId}:date-group:month`]: '\u0000pivot-date-month:02'},
  ]);
  source.records = [{[dateFieldId]: numeric(0), [salesFieldId]: numeric(1)}];
  const days = materializePivotDateGroupings(source, createDefinition(['day']), numberBackend, 'en-US');
  expect(days.records).toHaveLength(1);
  expect(days.records[0][`${dateFieldId}:date-group:day`]).toBe('1900-01-00');
});

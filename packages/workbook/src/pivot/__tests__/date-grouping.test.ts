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
  materializePivotDateGroupings,
  PivotComputationError,
  type PivotDefinition,
  type PivotDateGroupingLevel,
  type ResolvedPivotSource,
} from "../../index";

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
    const materialized = materializePivotDateGroupings(
      createResolvedSource(),
      createDefinition(["year", "quarter", "month"]),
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
    expect(materialized.records[0]).toMatchObject({
      [`${dateFieldId}:date-group:year`]: "2025",
      [`${dateFieldId}:date-group:quarter`]: "Q1",
      [`${dateFieldId}:date-group:month`]: "March",
    });
    expect(materialized.records[1]).toMatchObject({
      [`${dateFieldId}:date-group:year`]: "2024",
      [`${dateFieldId}:date-group:quarter`]: "Q4",
      [`${dateFieldId}:date-group:month`]: "December",
    });

    const result = computePivotResult({
      fields: materialized.fields,
      records: materialized.records,
      definition: materialized.definition,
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
        quarters: [{ value: "Q4", months: ["December"] }],
      },
      {
        value: "2025",
        quarters: [
          { value: "Q1", months: ["January", "March"] },
          { value: "Q2", months: ["April"] },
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
      "2025/Q1/January"
    ))?.value;
    expect(isNumericValue(januaryValue)
      ? numericToApproxNumber(januaryValue)
      : null).toBe(30);
  });

  it("groups individual days as chronologically sorted ISO dates", () => {
    const materialized = materializePivotDateGroupings(
      createResolvedSource(),
      createDefinition(["day"]),
      numberBackend,
      "en-US",
    );
    const result = computePivotResult({
      fields: materialized.fields,
      records: materialized.records,
      definition: materialized.definition,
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

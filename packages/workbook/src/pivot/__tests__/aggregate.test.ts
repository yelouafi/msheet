import { ErrorType, SpreadsheetError } from "@msheet/core/errors";
import {
  isNumericValue,
  numberBackend,
  numericToApproxNumber,
} from "@msheet/core/numeric";
import type { CellValue } from "@msheet/core/types";
import { describe, expect, it } from "vitest";
import {
  computePivotResult,
  PivotComputationError,
  type PivotDefinition,
  type PivotMeasure,
  type PivotRecord,
  type PivotResult,
  type PivotSourceField,
} from "../../index";

const fields: readonly PivotSourceField[] = [
  { id: "region", name: "Region" },
  { id: "product", name: "Product" },
  { id: "sales", name: "Sales" },
];

const sumMeasure: PivotMeasure = {
  id: "sales-sum",
  sourceFieldId: "sales",
  caption: "Sum of Sales",
  summarizeBy: "sum",
};

const definition: PivotDefinition = {
  rowFieldIds: ["region"],
  columnFieldIds: ["product"],
  measures: [sumMeasure],
};

function numeric(value: number) {
  return numberBackend.fromNumber(value);
}

function plainValue(value: CellValue): string | number | boolean | null {
  if (isNumericValue(value)) return numericToApproxNumber(value);
  if (value instanceof SpreadsheetError) return value.type;
  return value;
}

function plainResultCells(result: PivotResult) {
  return result.cells.map((cell) => ({
    role: cell.role,
    row: cell.coordinates.row.map((member) => plainValue(member.value)),
    column: cell.coordinates.column.map((member) => plainValue(member.value)),
    measureId: cell.coordinates.measureId,
    value: plainValue(cell.value),
    sourceRecordCount: cell.sourceRecordCount,
    numericValueCount: cell.numericValueCount,
  }));
}

describe("pivot aggregation kernel", () => {
  it("groups records by row and column, sums values, and emits grand totals", () => {
    const records: readonly PivotRecord[] = [
      { region: "North", product: "A", sales: numeric(10) },
      { region: "North", product: "B", sales: numeric(20) },
      { region: "South", product: "A", sales: numeric(7) },
      { region: "South", product: "A", sales: numeric(3) },
      { region: "South", product: "B", sales: numeric(5) },
    ];

    const result = computePivotResult({ fields, records, definition });

    expect(result.sourceRecordCount).toBe(5);
    expect(result.measures).toEqual(definition.measures);
    expect(result.rowTree.map((member) => ({
      fieldId: member.fieldId,
      value: member.value,
      recordCount: member.recordCount,
    }))).toEqual([
      { fieldId: "region", value: "North", recordCount: 2 },
      { fieldId: "region", value: "South", recordCount: 3 },
    ]);
    expect(result.columnTree.map((member) => ({
      fieldId: member.fieldId,
      value: member.value,
      recordCount: member.recordCount,
    }))).toEqual([
      { fieldId: "product", value: "A", recordCount: 3 },
      { fieldId: "product", value: "B", recordCount: 2 },
    ]);

    expect(plainResultCells(result)).toEqual([
      {
        role: "value",
        row: ["North"],
        column: ["A"],
        measureId: "sales-sum",
        value: 10,
        sourceRecordCount: 1,
        numericValueCount: 1,
      },
      {
        role: "value",
        row: ["North"],
        column: ["B"],
        measureId: "sales-sum",
        value: 20,
        sourceRecordCount: 1,
        numericValueCount: 1,
      },
      {
        role: "value",
        row: ["South"],
        column: ["A"],
        measureId: "sales-sum",
        value: 10,
        sourceRecordCount: 2,
        numericValueCount: 2,
      },
      {
        role: "value",
        row: ["South"],
        column: ["B"],
        measureId: "sales-sum",
        value: 5,
        sourceRecordCount: 1,
        numericValueCount: 1,
      },
      {
        role: "rowGrandTotal",
        row: ["North"],
        column: [],
        measureId: "sales-sum",
        value: 30,
        sourceRecordCount: 2,
        numericValueCount: 2,
      },
      {
        role: "rowGrandTotal",
        row: ["South"],
        column: [],
        measureId: "sales-sum",
        value: 15,
        sourceRecordCount: 3,
        numericValueCount: 3,
      },
      {
        role: "columnGrandTotal",
        row: [],
        column: ["A"],
        measureId: "sales-sum",
        value: 20,
        sourceRecordCount: 3,
        numericValueCount: 3,
      },
      {
        role: "columnGrandTotal",
        row: [],
        column: ["B"],
        measureId: "sales-sum",
        value: 25,
        sourceRecordCount: 2,
        numericValueCount: 2,
      },
      {
        role: "grandTotal",
        row: [],
        column: [],
        measureId: "sales-sum",
        value: 45,
        sourceRecordCount: 5,
        numericValueCount: 5,
      },
    ]);

    const southA = result.cells[2];
    expect(southA?.coordinates.row[0]?.memberId).toBe(result.rowTree[1]?.id);
    expect(southA?.coordinates.column[0]?.memberId).toBe(result.columnTree[0]?.id);
  });

  it("builds nested member trees and retains full semantic paths", () => {
    const nestedFields: readonly PivotSourceField[] = [
      ...fields,
      { id: "year", name: "Year" },
    ];
    const nestedDefinition: PivotDefinition = {
      rowFieldIds: ["region", "product"],
      columnFieldIds: ["year"],
      measures: definition.measures,
    };
    const records: readonly PivotRecord[] = [
      { region: "North", product: "A", year: numeric(2025), sales: numeric(10) },
      { region: "North", product: "B", year: numeric(2025), sales: numeric(20) },
      { region: "South", product: "A", year: numeric(2025), sales: numeric(7) },
    ];

    const result = computePivotResult({
      fields: nestedFields,
      records,
      definition: nestedDefinition,
    });

    expect(result.rowTree.map((region) => ({
      value: region.value,
      recordCount: region.recordCount,
      children: region.children.map((product) => ({
        value: product.value,
        recordCount: product.recordCount,
      })),
    }))).toEqual([
      {
        value: "North",
        recordCount: 2,
        children: [
          { value: "A", recordCount: 1 },
          { value: "B", recordCount: 1 },
        ],
      },
      {
        value: "South",
        recordCount: 1,
        children: [
          { value: "A", recordCount: 1 },
        ],
      },
    ]);
    expect(plainResultCells(result)[0]).toMatchObject({
      role: "value",
      row: ["North", "A"],
      column: [2025],
      value: 10,
    });
  });

  it("uses typed member identities and deterministic first-seen ordering", () => {
    const notAvailable = new SpreadsheetError(ErrorType.NA);
    const records: readonly PivotRecord[] = [
      { region: numeric(1), product: "A", sales: numeric(1) },
      { region: "1", product: "A", sales: numeric(2) },
      { region: null, product: "A", sales: numeric(3) },
      { region: false, product: "A", sales: numeric(4) },
      { region: notAvailable, product: "A", sales: numeric(5) },
      { region: numeric(1), product: "A", sales: numeric(6) },
    ];

    const first = computePivotResult({ fields, records, definition });
    const second = computePivotResult({ fields, records, definition });

    expect(first).toEqual(second);
    expect(first.rowTree.map((member) => [
      plainValue(member.value),
      member.recordCount,
    ])).toEqual([
      [1, 2],
      ["1", 1],
      [null, 1],
      [false, 1],
      [ErrorType.NA, 1],
    ]);
    expect(new Set(first.rowTree.map((member) => member.id)).size).toBe(5);
  });

  it("ignores nonnumeric measure values without treating them as zero records", () => {
    const records: readonly PivotRecord[] = [
      { region: "North", product: "A", sales: numeric(2) },
      { region: "North", product: "A", sales: "5" },
      { region: "North", product: "A", sales: true },
      { region: "North", product: "A", sales: null },
      {
        region: "North",
        product: "A",
        sales: new SpreadsheetError(ErrorType.VALUE),
      },
    ];

    const result = computePivotResult({ fields, records, definition });

    expect(plainResultCells(result)[0]).toEqual({
      role: "value",
      row: ["North"],
      column: ["A"],
      measureId: "sales-sum",
      value: 2,
      sourceRecordCount: 5,
      numericValueCount: 1,
    });
  });

  it("distinguishes an empty row-column intersection from a numeric zero", () => {
    const records: readonly PivotRecord[] = [
      { region: "North", product: "A", sales: numeric(0) },
      { region: "South", product: "B", sales: numeric(5) },
    ];

    const result = computePivotResult({ fields, records, definition });

    expect(plainResultCells(result).slice(0, 4)).toEqual([
      {
        role: "value",
        row: ["North"],
        column: ["A"],
        measureId: "sales-sum",
        value: 0,
        sourceRecordCount: 1,
        numericValueCount: 1,
      },
      {
        role: "value",
        row: ["North"],
        column: ["B"],
        measureId: "sales-sum",
        value: null,
        sourceRecordCount: 0,
        numericValueCount: 0,
      },
      {
        role: "value",
        row: ["South"],
        column: ["A"],
        measureId: "sales-sum",
        value: null,
        sourceRecordCount: 0,
        numericValueCount: 0,
      },
      {
        role: "value",
        row: ["South"],
        column: ["B"],
        measureId: "sales-sum",
        value: 5,
        sourceRecordCount: 1,
        numericValueCount: 1,
      },
    ]);
  });

  it("supports row-only, column-only, and no-axis result shapes", () => {
    const records: readonly PivotRecord[] = [
      { region: "North", product: "A", sales: numeric(10) },
      { region: "North", product: "B", sales: numeric(5) },
      { region: "South", product: "A", sales: numeric(7) },
    ];

    const rowOnly = computePivotResult({
      fields,
      records,
      definition: {
        rowFieldIds: ["region"],
        columnFieldIds: [],
        measures: [sumMeasure],
      },
    });
    expect(rowOnly.columnTree).toEqual([]);
    expect(plainResultCells(rowOnly).map(({ role, row, column, value }) => ({
      role,
      row,
      column,
      value,
    }))).toEqual([
      { role: "value", row: ["North"], column: [], value: 15 },
      { role: "value", row: ["South"], column: [], value: 7 },
      { role: "grandTotal", row: [], column: [], value: 22 },
    ]);

    const columnOnly = computePivotResult({
      fields,
      records,
      definition: {
        rowFieldIds: [],
        columnFieldIds: ["product"],
        measures: [sumMeasure],
      },
    });
    expect(columnOnly.rowTree).toEqual([]);
    expect(plainResultCells(columnOnly).map(({ role, row, column, value }) => ({
      role,
      row,
      column,
      value,
    }))).toEqual([
      { role: "value", row: [], column: ["A"], value: 17 },
      { role: "value", row: [], column: ["B"], value: 5 },
      { role: "grandTotal", row: [], column: [], value: 22 },
    ]);

    const noAxes = computePivotResult({
      fields,
      records,
      definition: {
        rowFieldIds: [],
        columnFieldIds: [],
        measures: [sumMeasure],
      },
    });
    expect(noAxes.rowTree).toEqual([]);
    expect(noAxes.columnTree).toEqual([]);
    expect(plainResultCells(noAxes).map(({ role, row, column, value }) => ({
      role,
      row,
      column,
      value,
    }))).toEqual([
      { role: "grandTotal", row: [], column: [], value: 22 },
    ]);
  });

  it("computes multiple ordered measures with Excel-style summary functions", () => {
    const records: readonly PivotRecord[] = [
      { region: "North", product: "A", sales: numeric(10) },
      { region: "North", product: "A", sales: numeric(20) },
      { region: "North", product: "A", sales: "bad" },
      { region: "North", product: "A", sales: true },
      { region: "North", product: "A", sales: null },
      {
        region: "North",
        product: "A",
        sales: new SpreadsheetError(ErrorType.VALUE),
      },
    ];
    const measures: readonly PivotMeasure[] = [
      sumMeasure,
      {
        id: "sales-count",
        sourceFieldId: "sales",
        caption: "Count of Sales",
        summarizeBy: "count",
      },
      {
        id: "sales-count-numbers",
        sourceFieldId: "sales",
        caption: "Count Numbers of Sales",
        summarizeBy: "countNumbers",
      },
      {
        id: "sales-average",
        sourceFieldId: "sales",
        caption: "Average of Sales",
        summarizeBy: "average",
      },
      {
        id: "sales-min",
        sourceFieldId: "sales",
        caption: "Min of Sales",
        summarizeBy: "min",
      },
      {
        id: "sales-max",
        sourceFieldId: "sales",
        caption: "Max of Sales",
        summarizeBy: "max",
      },
    ];

    const result = computePivotResult({
      fields,
      records,
      definition: {
        rowFieldIds: [],
        columnFieldIds: [],
        measures,
      },
    });

    expect(result.measures).toEqual(measures);
    expect(result.cells.map((cell) => ({
      measureId: cell.coordinates.measureId,
      role: cell.role,
      value: plainValue(cell.value),
      sourceRecordCount: cell.sourceRecordCount,
      nonBlankValueCount: cell.nonBlankValueCount,
      numericValueCount: cell.numericValueCount,
    }))).toEqual([
      {
        measureId: "sales-sum",
        role: "grandTotal",
        value: 30,
        sourceRecordCount: 6,
        nonBlankValueCount: 5,
        numericValueCount: 2,
      },
      {
        measureId: "sales-count",
        role: "grandTotal",
        value: 5,
        sourceRecordCount: 6,
        nonBlankValueCount: 5,
        numericValueCount: 2,
      },
      {
        measureId: "sales-count-numbers",
        role: "grandTotal",
        value: 2,
        sourceRecordCount: 6,
        nonBlankValueCount: 5,
        numericValueCount: 2,
      },
      {
        measureId: "sales-average",
        role: "grandTotal",
        value: 15,
        sourceRecordCount: 6,
        nonBlankValueCount: 5,
        numericValueCount: 2,
      },
      {
        measureId: "sales-min",
        role: "grandTotal",
        value: 10,
        sourceRecordCount: 6,
        nonBlankValueCount: 5,
        numericValueCount: 2,
      },
      {
        measureId: "sales-max",
        role: "grandTotal",
        value: 20,
        sourceRecordCount: 6,
        nonBlankValueCount: 5,
        numericValueCount: 2,
      },
    ]);
  });

  it("returns zero counts and sums but empty numeric statistics for existing nonnumeric groups", () => {
    const measures: readonly PivotMeasure[] = [
      sumMeasure,
      {
        id: "sales-count",
        sourceFieldId: "sales",
        caption: "Count of Sales",
        summarizeBy: "count",
      },
      {
        id: "sales-count-numbers",
        sourceFieldId: "sales",
        caption: "Count Numbers of Sales",
        summarizeBy: "countNumbers",
      },
      {
        id: "sales-average",
        sourceFieldId: "sales",
        caption: "Average of Sales",
        summarizeBy: "average",
      },
      {
        id: "sales-min",
        sourceFieldId: "sales",
        caption: "Min of Sales",
        summarizeBy: "min",
      },
      {
        id: "sales-max",
        sourceFieldId: "sales",
        caption: "Max of Sales",
        summarizeBy: "max",
      },
    ];
    const result = computePivotResult({
      fields,
      records: [
        { region: "North", product: "A", sales: null },
        { region: "North", product: "A", sales: null },
      ],
      definition: {
        rowFieldIds: [],
        columnFieldIds: [],
        measures,
      },
    });

    expect(result.cells.map((cell) => plainValue(cell.value))).toEqual([
      0,
      0,
      0,
      null,
      null,
      null,
    ]);
  });

  it("keeps all measures empty when no source records exist", () => {
    const result = computePivotResult({
      fields,
      records: [],
      definition: {
        rowFieldIds: [],
        columnFieldIds: [],
        measures: [
          sumMeasure,
          {
            id: "sales-count",
            sourceFieldId: "sales",
            caption: "Count of Sales",
            summarizeBy: "count",
          },
        ],
      },
    });

    expect(result.cells.map((cell) => plainValue(cell.value))).toEqual([
      null,
      null,
    ]);
  });

  it("rejects duplicate axis fields and invalid measure definitions", () => {
    expect(() => computePivotResult({
      fields,
      records: [],
      definition: {
        ...definition,
        columnFieldIds: ["region"],
      },
    })).toThrowError(PivotComputationError);

    expect(() => computePivotResult({
      fields,
      records: [],
      definition: {
        ...definition,
        measures: [{
          ...sumMeasure,
          sourceFieldId: "missing",
        }],
      },
    })).toThrowError(expect.objectContaining({
      code: "unknownField",
    }));

    expect(() => computePivotResult({
      fields,
      records: [],
      definition: {
        ...definition,
        measures: [],
      },
    })).toThrowError(expect.objectContaining({
      code: "missingMeasure",
    }));

    expect(() => computePivotResult({
      fields,
      records: [],
      definition: {
        ...definition,
        measures: [sumMeasure, sumMeasure],
      },
    })).toThrowError(expect.objectContaining({
      code: "duplicateMeasure",
    }));
  });
});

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
  type PivotValueFilterOperator,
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
  filters: [],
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
    expect(result.includedRecordCount).toBe(5);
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
      filters: [],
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

  it("computes automatic row, column, and intersection subtotals from visible leaves", () => {
    const subtotalFields: readonly PivotSourceField[] = [
      { id: "region", name: "Region" },
      { id: "city", name: "City" },
      { id: "category", name: "Category" },
      { id: "product", name: "Product" },
      { id: "sales", name: "Sales" },
    ];
    const subtotalDefinition: PivotDefinition = {
      rowFieldIds: ["region", "city"],
      columnFieldIds: ["category", "product"],
      filters: [],
      measures: [sumMeasure],
      subtotals: [
        { fieldId: "region", mode: "automatic" },
        { fieldId: "category", mode: "automatic" },
      ],
    };
    const result = computePivotResult({
      fields: subtotalFields,
      records: [
        {
          region: "North",
          city: "New York",
          category: "Hardware",
          product: "Laptop",
          sales: numeric(10),
        },
        {
          region: "North",
          city: "New York",
          category: "Hardware",
          product: "Desktop",
          sales: numeric(20),
        },
        {
          region: "North",
          city: "Boston",
          category: "Hardware",
          product: "Laptop",
          sales: numeric(30),
        },
        {
          region: "South",
          city: "Miami",
          category: "Hardware",
          product: "Laptop",
          sales: numeric(7),
        },
        {
          region: "South",
          city: "Miami",
          category: "Software",
          product: "Suite",
          sales: numeric(8),
        },
      ],
      definition: subtotalDefinition,
    });
    const cells = plainResultCells(result);
    const findCell = (
      role: string,
      row: readonly string[],
      column: readonly string[],
    ) => cells.find((candidate) => (
      candidate.role === role
      && JSON.stringify(candidate.row) === JSON.stringify(row)
      && JSON.stringify(candidate.column) === JSON.stringify(column)
    ));

    expect(findCell(
      "rowSubtotal",
      ["North"],
      ["Hardware", "Laptop"],
    )).toMatchObject({ value: 40, sourceRecordCount: 2 });
    expect(findCell(
      "columnSubtotal",
      ["North", "New York"],
      ["Hardware"],
    )).toMatchObject({ value: 30, sourceRecordCount: 2 });
    expect(findCell(
      "subtotal",
      ["North"],
      ["Hardware"],
    )).toMatchObject({ value: 60, sourceRecordCount: 3 });
    expect(findCell(
      "rowSubtotal",
      ["North"],
      [],
    )).toMatchObject({ value: 60, sourceRecordCount: 3 });
    expect(findCell(
      "columnSubtotal",
      [],
      ["Hardware"],
    )).toMatchObject({ value: 67, sourceRecordCount: 4 });
    expect(findCell("grandTotal", [], [])).toMatchObject({
      value: 75,
      sourceRecordCount: 5,
    });

    const filtered = computePivotResult({
      fields: subtotalFields,
      records: [
        {
          region: "North",
          city: "New York",
          category: "Hardware",
          product: "Laptop",
          sales: numeric(10),
        },
        {
          region: "North",
          city: "Boston",
          category: "Hardware",
          product: "Laptop",
          sales: numeric(30),
        },
        {
          region: "South",
          city: "Miami",
          category: "Hardware",
          product: "Laptop",
          sales: numeric(7),
        },
      ],
      definition: {
        ...subtotalDefinition,
        filters: [{
          id: "north-only",
          kind: "label",
          fieldId: "region",
          operator: "beginsWith",
          value: "N",
        }],
      },
    });
    expect(
      plainResultCells(filtered).find((candidate) => (
        candidate.role === "rowSubtotal"
        && candidate.row[0] === "North"
        && candidate.column.length === 0
      )),
    ).toMatchObject({ value: 40, sourceRecordCount: 2 });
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

  it("sorts nested row and column member siblings by label without changing member identity", () => {
    const nestedFields: readonly PivotSourceField[] = [
      ...fields,
      { id: "city", name: "City" },
      { id: "channel", name: "Channel" },
    ];
    const records: readonly PivotRecord[] = [
      {
        region: "South",
        city: "B",
        product: "2",
        channel: "Retail",
        sales: numeric(1),
      },
      {
        region: "South",
        city: "A",
        product: "10",
        channel: "Online",
        sales: numeric(2),
      },
      {
        region: "North",
        city: "B",
        product: "2",
        channel: "Online",
        sales: numeric(3),
      },
      {
        region: "North",
        city: "A",
        product: "10",
        channel: "Retail",
        sales: numeric(4),
      },
    ];
    const unsorted = computePivotResult({
      fields: nestedFields,
      records,
      definition: {
        rowFieldIds: ["region", "city"],
        columnFieldIds: ["product"],
        filters: [],
        measures: [sumMeasure],
      },
    });
    const sorted = computePivotResult({
      fields: nestedFields,
      records,
      locale: "en-US",
      definition: {
        rowFieldIds: ["region", "city"],
        columnFieldIds: ["product"],
        filters: [],
        measures: [sumMeasure],
        sort: [
          {
            fieldId: "region",
            direction: "ascending",
            by: { kind: "label" },
          },
          {
            fieldId: "city",
            direction: "descending",
            by: { kind: "label" },
          },
          {
            fieldId: "product",
            direction: "ascending",
            by: { kind: "label" },
          },
        ],
      },
    });

    expect(sorted.rowTree.map((region) => ({
      id: region.id,
      value: region.value,
      cities: region.children.map((city) => city.value),
    }))).toEqual([
      {
        id: unsorted.rowTree[1]?.id,
        value: "North",
        cities: ["B", "A"],
      },
      {
        id: unsorted.rowTree[0]?.id,
        value: "South",
        cities: ["B", "A"],
      },
    ]);
    expect(sorted.columnTree.map((member) => member.value)).toEqual([
      "2",
      "10",
    ]);
    expect(
      sorted.cells
        .filter((cell) => cell.role === "value")
        .map((cell) => ({
          row: cell.coordinates.row.map((member) => member.value),
          column: cell.coordinates.column.map((member) => member.value),
        })),
    ).toEqual([
      { row: ["North", "B"], column: ["2"] },
      { row: ["North", "B"], column: ["10"] },
      { row: ["North", "A"], column: ["2"] },
      { row: ["North", "A"], column: ["10"] },
      { row: ["South", "B"], column: ["2"] },
      { row: ["South", "B"], column: ["10"] },
      { row: ["South", "A"], column: ["2"] },
      { row: ["South", "A"], column: ["10"] },
    ]);
  });

  it("sorts nested siblings by the selected aggregate in each semantic parent scope", () => {
    const valueFields: readonly PivotSourceField[] = [
      { id: "region", name: "Region" },
      { id: "city", name: "City" },
      { id: "sales", name: "Sales" },
      { id: "units", name: "Units" },
    ];
    const averageUnits: PivotMeasure = {
      id: "units-average",
      sourceFieldId: "units",
      caption: "Average of Units",
      summarizeBy: "average",
    };
    const records: readonly PivotRecord[] = [
      { region: "North", city: "Alpha", sales: numeric(5), units: numeric(100) },
      { region: "North", city: "Beta", sales: numeric(10), units: numeric(0) },
      { region: "North", city: "Beta", sales: numeric(10), units: numeric(0) },
      { region: "North", city: "Beta", sales: numeric(10), units: numeric(0) },
      { region: "South", city: "Gamma", sales: numeric(10), units: numeric(30) },
      { region: "South", city: "Gamma", sales: numeric(10), units: numeric(30) },
      { region: "South", city: "Delta", sales: numeric(50), units: numeric(30) },
    ];

    const result = computePivotResult({
      fields: valueFields,
      records,
      definition: {
        rowFieldIds: ["region", "city"],
        columnFieldIds: [],
        filters: [],
        measures: [sumMeasure, averageUnits],
        sort: [
          {
            fieldId: "region",
            direction: "descending",
            by: { kind: "value", measureId: averageUnits.id },
          },
          {
            fieldId: "city",
            direction: "descending",
            by: { kind: "value", measureId: sumMeasure.id },
          },
        ],
      },
    });

    expect(result.rowTree.map((region) => ({
      value: region.value,
      cities: region.children.map((city) => city.value),
    }))).toEqual([
      { value: "South", cities: ["Delta", "Gamma"] },
      { value: "North", cities: ["Beta", "Alpha"] },
    ]);
  });

  it("sorts nested column siblings by aggregate value within each parent", () => {
    const columnFields: readonly PivotSourceField[] = [
      { id: "region", name: "Region" },
      { id: "category", name: "Category" },
      { id: "product", name: "Product" },
      { id: "sales", name: "Sales" },
    ];
    const result = computePivotResult({
      fields: columnFields,
      records: [
        { region: "All", category: "Hardware", product: "X", sales: numeric(25) },
        { region: "All", category: "Hardware", product: "Y", sales: numeric(5) },
        { region: "All", category: "Software", product: "A", sales: numeric(10) },
        { region: "All", category: "Software", product: "B", sales: numeric(30) },
      ],
      definition: {
        rowFieldIds: ["region"],
        columnFieldIds: ["category", "product"],
        filters: [],
        measures: [sumMeasure],
        sort: [
          {
            fieldId: "category",
            direction: "descending",
            by: { kind: "value", measureId: sumMeasure.id },
          },
          {
            fieldId: "product",
            direction: "ascending",
            by: { kind: "value", measureId: sumMeasure.id },
          },
        ],
      },
    });

    expect(result.columnTree.map((category) => ({
      value: category.value,
      products: category.children.map((product) => product.value),
    }))).toEqual([
      { value: "Software", products: ["A", "B"] },
      { value: "Hardware", products: ["Y", "X"] },
    ]);
  });

  it("applies item filters before value sorting", () => {
    const filteredFields: readonly PivotSourceField[] = [
      ...fields,
      { id: "channel", name: "Channel" },
    ];
    const result = computePivotResult({
      fields: filteredFields,
      records: [
        { region: "South", channel: "Retail", sales: numeric(100) },
        { region: "South", channel: "Online", sales: numeric(1) },
        { region: "North", channel: "Online", sales: numeric(10) },
      ],
      definition: {
        rowFieldIds: ["region"],
        columnFieldIds: [],
        filters: [{
          id: "online-only",
          kind: "items",
          fieldId: "channel",
          mode: "include",
          items: ["Online"],
        }],
        measures: [sumMeasure],
        sort: [{
          fieldId: "region",
          direction: "descending",
          by: { kind: "value", measureId: sumMeasure.id },
        }],
      },
    });

    expect(result.rowTree.map((member) => member.value)).toEqual([
      "North",
      "South",
    ]);
  });

  it("applies axis item filters without requiring a report-filter field", () => {
    const result = computePivotResult({
      fields,
      records: [
        { region: "North", sales: numeric(10) },
        { region: "South", sales: numeric(20) },
        { region: "West", sales: numeric(30) },
      ],
      definition: {
        rowFieldIds: ["region"],
        columnFieldIds: [],
        filters: [{
          id: "selected-regions",
          kind: "axisItems",
          fieldId: "region",
          mode: "include",
          items: ["North", "West"],
        }],
        measures: [sumMeasure],
        sort: [],
      },
    });

    expect(result.rowTree.map((member) => member.value)).toEqual([
      "North",
      "West",
    ]);
    expect(result.includedRecordCount).toBe(2);
  });

  it.each([
    ["equals", "north", ["North"]],
    ["notEquals", "north", ["Northeast", "South", "EAST"]],
    ["beginsWith", "no", ["North", "Northeast"]],
    ["endsWith", "th", ["North", "South"]],
    ["contains", "east", ["Northeast", "EAST"]],
    ["doesNotContain", "east", ["North", "South"]],
  ] as const)(
    "applies the case-insensitive %s axis label filter",
    (operator, value, expectedMembers) => {
      const result = computePivotResult({
        fields,
        records: [
          { region: "North", sales: numeric(10) },
          { region: "Northeast", sales: numeric(20) },
          { region: "South", sales: numeric(30) },
          { region: "EAST", sales: numeric(40) },
        ],
        definition: {
          rowFieldIds: ["region"],
          columnFieldIds: [],
          filters: [{
            id: "region-label-filter",
            kind: "label",
            fieldId: "region",
            operator,
            value,
          }],
          measures: [sumMeasure],
        },
      });

      expect(result.rowTree.map((member) => member.value))
        .toEqual(expectedMembers);
      expect(result.includedRecordCount).toBe(expectedMembers.length);
    },
  );

  it("applies label and item filters before aggregation and value sorting", () => {
    const filteredFields: readonly PivotSourceField[] = [
      ...fields,
      { id: "channel", name: "Channel" },
    ];
    const result = computePivotResult({
      fields: filteredFields,
      records: [
        { region: "North", channel: "Online", sales: numeric(10) },
        { region: "Northeast", channel: "Retail", sales: numeric(100) },
        { region: "Northeast", channel: "Online", sales: numeric(20) },
        { region: "South", channel: "Online", sales: numeric(1000) },
      ],
      definition: {
        rowFieldIds: ["region"],
        columnFieldIds: [],
        filters: [
          {
            id: "region-label-filter",
            kind: "label",
            fieldId: "region",
            operator: "beginsWith",
            value: "n",
          },
          {
            id: "online-only",
            kind: "items",
            fieldId: "channel",
            mode: "include",
            items: ["Online"],
          },
        ],
        measures: [sumMeasure],
        sort: [{
          fieldId: "region",
          direction: "descending",
          by: { kind: "value", measureId: sumMeasure.id },
        }],
      },
    });

    expect(result.includedRecordCount).toBe(2);
    expect(result.rowTree.map((member) => member.value)).toEqual([
      "Northeast",
      "North",
    ]);
    expect(plainResultCells(result).filter(({ role }) => role === "value"))
      .toEqual([
        expect.objectContaining({ row: ["Northeast"], value: 20 }),
        expect.objectContaining({ row: ["North"], value: 10 }),
      ]);
  });

  it("shows source-backed axis items with no data without overriding their own filters", () => {
    const noDataFields: readonly PivotSourceField[] = [
      ...fields,
      { id: "channel", name: "Channel" },
    ];
    const records: readonly PivotRecord[] = [
      {
        region: "North",
        product: "A",
        channel: "Online",
        sales: numeric(10),
      },
      {
        region: "North",
        product: "B",
        channel: "Retail",
        sales: numeric(20),
      },
      {
        region: "South",
        product: "A",
        channel: "Retail",
        sales: numeric(30),
      },
      {
        region: "West",
        product: "C",
        channel: "Online",
        sales: numeric(40),
      },
    ];
    const filters: PivotDefinition["filters"] = [
      {
        id: "online-only",
        kind: "items",
        fieldId: "channel",
        mode: "include",
        items: ["Online"],
      },
      {
        id: "north-or-south",
        kind: "axisItems",
        fieldId: "region",
        mode: "include",
        items: ["North", "South"],
      },
    ];

    const childItems = computePivotResult({
      fields: noDataFields,
      records,
      definition: {
        rowFieldIds: ["region", "product"],
        columnFieldIds: [],
        filters,
        measures: [sumMeasure],
        showItemsWithNoDataFieldIds: ["product"],
      },
    });

    expect(childItems.includedRecordCount).toBe(1);
    expect(childItems.rowTree.map((region) => ({
      value: region.value,
      recordCount: region.recordCount,
      products: region.children.map((product) => ({
        value: product.value,
        recordCount: product.recordCount,
      })),
    }))).toEqual([{
      value: "North",
      recordCount: 1,
      products: [
        { value: "A", recordCount: 1 },
        { value: "B", recordCount: 0 },
      ],
    }]);
    expect(plainResultCells(childItems).filter(({ role }) => role === "value"))
      .toEqual([
        expect.objectContaining({ row: ["North", "A"], value: 10 }),
        expect.objectContaining({
          row: ["North", "B"],
          value: null,
          sourceRecordCount: 0,
        }),
      ]);

    const parentAndChildItems = computePivotResult({
      fields: noDataFields,
      records,
      definition: {
        rowFieldIds: ["region", "product"],
        columnFieldIds: [],
        filters,
        measures: [sumMeasure],
        showItemsWithNoDataFieldIds: ["region", "product"],
      },
    });

    expect(parentAndChildItems.rowTree.map((region) => ({
      value: region.value,
      products: region.children.map((product) => product.value),
    }))).toEqual([
      { value: "North", products: ["A", "B"] },
      { value: "South", products: ["A"] },
    ]);
    expect(plainResultCells(parentAndChildItems).filter(
      ({ role }) => role === "value",
    )).toEqual([
      expect.objectContaining({ row: ["North", "A"], value: 10 }),
      expect.objectContaining({ row: ["North", "B"], value: null }),
      expect.objectContaining({ row: ["South", "A"], value: null }),
    ]);

    const columnItems = computePivotResult({
      fields: noDataFields,
      records,
      definition: {
        rowFieldIds: ["region"],
        columnFieldIds: ["product"],
        filters: [filters[0]!],
        measures: [sumMeasure],
        showItemsWithNoDataFieldIds: ["product"],
      },
    });
    expect(columnItems.columnTree.map((product) => product.value)).toEqual([
      "A",
      "B",
      "C",
    ]);
    expect(plainResultCells(columnItems)).toEqual(expect.arrayContaining([
      expect.objectContaining({
        role: "value",
        row: ["North"],
        column: ["B"],
        value: null,
        sourceRecordCount: 0,
      }),
      expect.objectContaining({
        role: "columnGrandTotal",
        row: [],
        column: ["B"],
        value: null,
        sourceRecordCount: 0,
      }),
    ]));

    const sortedItems = computePivotResult({
      fields: noDataFields,
      records,
      definition: {
        rowFieldIds: ["region"],
        columnFieldIds: [],
        filters: [filters[0]!],
        measures: [sumMeasure],
        showItemsWithNoDataFieldIds: ["region"],
        sort: [{
          fieldId: "region",
          direction: "descending",
          by: { kind: "value", measureId: sumMeasure.id },
        }],
      },
    });
    expect(sortedItems.rowTree.map((region) => region.value)).toEqual([
      "West",
      "North",
      "South",
    ]);

    const explicitlyValueFiltered = computePivotResult({
      fields: noDataFields,
      records,
      definition: {
        rowFieldIds: ["region"],
        columnFieldIds: [],
        filters: [
          filters[0]!,
          {
            id: "sales-over-15",
            kind: "value",
            fieldId: "region",
            measureId: sumMeasure.id,
            operator: "greaterThan",
            value: numeric(15),
          },
        ],
        measures: [sumMeasure],
        showItemsWithNoDataFieldIds: ["region"],
      },
    });
    expect(explicitlyValueFiltered.rowTree.map((region) => region.value))
      .toEqual(["West"]);
  });

  it.each([
    ["equals", 40, undefined, ["South"], 40, 1],
    ["notEquals", 40, undefined, ["North", "East"], 110, 3],
    ["greaterThan", 35, undefined, ["South", "East"], 120, 2],
    ["greaterThanOrEqual", 40, undefined, ["South", "East"], 120, 2],
    ["lessThan", 40, undefined, ["North"], 30, 2],
    ["lessThanOrEqual", 40, undefined, ["North", "South"], 70, 3],
    ["between", 35, 60, ["South"], 40, 1],
    ["notBetween", 35, 60, ["North", "East"], 110, 3],
  ] as const)(
    "applies the post-aggregation %s value filter and updates totals",
    (
      operator,
      value,
      secondValue,
      expectedMembers,
      expectedGrandTotal,
      expectedRecordCount,
    ) => {
      const result = computePivotResult({
        fields,
        records: [
          { region: "North", sales: numeric(10) },
          { region: "North", sales: numeric(20) },
          { region: "South", sales: numeric(40) },
          { region: "East", sales: numeric(80) },
        ],
        definition: {
          rowFieldIds: ["region"],
          columnFieldIds: [],
          filters: [{
            id: "region-value-filter",
            kind: "value",
            fieldId: "region",
            measureId: sumMeasure.id,
            operator: operator as PivotValueFilterOperator,
            value: numeric(value),
            ...(secondValue === undefined
              ? {}
              : { secondValue: numeric(secondValue) }),
          }],
          measures: [sumMeasure],
        },
      });

      expect(result.rowTree.map((member) => member.value))
        .toEqual(expectedMembers);
      expect(result.includedRecordCount).toBe(expectedRecordCount);
      expect(
        plainResultCells(result).find(({ role }) => role === "grandTotal"),
      ).toMatchObject({ value: expectedGrandTotal });
    },
  );

  it("evaluates nested value filters in each semantic parent scope", () => {
    const result = computePivotResult({
      fields,
      records: [
        { region: "North", product: "A", sales: numeric(60) },
        { region: "North", product: "B", sales: numeric(10) },
        { region: "South", product: "A", sales: numeric(20) },
        { region: "South", product: "B", sales: numeric(70) },
      ],
      definition: {
        rowFieldIds: ["region", "product"],
        columnFieldIds: [],
        filters: [{
          id: "product-value-filter",
          kind: "value",
          fieldId: "product",
          measureId: sumMeasure.id,
          operator: "greaterThan",
          value: numeric(50),
        }],
        measures: [sumMeasure],
      },
    });

    expect(result.rowTree.map((region) => ({
      region: region.value,
      products: region.children.map((product) => product.value),
      recordCount: region.recordCount,
    }))).toEqual([
      { region: "North", products: ["A"], recordCount: 1 },
      { region: "South", products: ["B"], recordCount: 1 },
    ]);
    expect(
      plainResultCells(result).find(({ role }) => role === "grandTotal"),
    ).toMatchObject({ value: 130 });
  });

  it("rebuilds row, column, and grand totals from visible intersections", () => {
    const result = computePivotResult({
      fields,
      records: [
        { region: "North", product: "A", sales: numeric(60) },
        { region: "North", product: "B", sales: numeric(30) },
        { region: "South", product: "A", sales: numeric(10) },
        { region: "South", product: "B", sales: numeric(10) },
      ],
      definition: {
        rowFieldIds: ["region"],
        columnFieldIds: ["product"],
        filters: [{
          id: "product-value-filter",
          kind: "value",
          fieldId: "product",
          measureId: sumMeasure.id,
          operator: "greaterThan",
          value: numeric(50),
        }],
        measures: [sumMeasure],
      },
    });

    expect(result.columnTree.map((member) => member.value)).toEqual(["A"]);
    expect(plainResultCells(result)).toEqual([
      expect.objectContaining({ role: "value", row: ["North"], column: ["A"], value: 60 }),
      expect.objectContaining({ role: "value", row: ["South"], column: ["A"], value: 10 }),
      expect.objectContaining({ role: "rowGrandTotal", row: ["North"], value: 60 }),
      expect.objectContaining({ role: "rowGrandTotal", row: ["South"], value: 10 }),
      expect.objectContaining({ role: "columnGrandTotal", column: ["A"], value: 70 }),
      expect.objectContaining({ role: "grandTotal", value: 70 }),
    ]);
    expect(result.includedRecordCount).toBe(2);
  });

  it("supports different measures for value filtering and value sorting", () => {
    const unitsMeasure: PivotMeasure = {
      id: "units-sum",
      sourceFieldId: "units",
      caption: "Sum of Units",
      summarizeBy: "sum",
    };
    const result = computePivotResult({
      fields: [
        ...fields,
        { id: "units", name: "Units" },
      ],
      records: [
        { region: "North", sales: numeric(60), units: numeric(1) },
        { region: "South", sales: numeric(70), units: numeric(3) },
        { region: "East", sales: numeric(20), units: numeric(100) },
      ],
      definition: {
        rowFieldIds: ["region"],
        columnFieldIds: [],
        filters: [{
          id: "sales-filter",
          kind: "value",
          fieldId: "region",
          measureId: sumMeasure.id,
          operator: "greaterThan",
          value: numeric(50),
        }],
        measures: [sumMeasure, unitsMeasure],
        sort: [{
          fieldId: "region",
          direction: "descending",
          by: { kind: "value", measureId: unitsMeasure.id },
        }],
      },
    });

    expect(result.rowTree.map((member) => member.value)).toEqual([
      "South",
      "North",
    ]);
  });

  it.each([
    ["top", 2, ["South", "East"], 120, 2],
    ["bottom", 2, ["North", "South"], 70, 3],
  ] as const)(
    "keeps the %s %s items by aggregate value without implicitly sorting",
    (
      direction,
      count,
      expectedMembers,
      expectedGrandTotal,
      expectedRecordCount,
    ) => {
      const result = computePivotResult({
        fields,
        records: [
          { region: "North", sales: numeric(10) },
          { region: "North", sales: numeric(20) },
          { region: "South", sales: numeric(40) },
          { region: "East", sales: numeric(80) },
        ],
        definition: {
          rowFieldIds: ["region"],
          columnFieldIds: [],
          filters: [{
            id: `region-${direction}-${count}`,
            kind: "rank",
            fieldId: "region",
            measureId: sumMeasure.id,
            direction,
            count,
          }],
          measures: [sumMeasure],
        },
      });

      expect(result.rowTree.map((member) => member.value))
        .toEqual(expectedMembers);
      expect(result.includedRecordCount).toBe(expectedRecordCount);
      expect(
        plainResultCells(result).find(({ role }) => role === "grandTotal"),
      ).toMatchObject({ value: expectedGrandTotal });
    },
  );

  it("ranks nested fields independently inside each semantic parent scope", () => {
    const result = computePivotResult({
      fields,
      records: [
        { region: "North", product: "A", sales: numeric(60) },
        { region: "North", product: "B", sales: numeric(10) },
        { region: "North", product: "C", sales: numeric(30) },
        { region: "South", product: "A", sales: numeric(20) },
        { region: "South", product: "B", sales: numeric(70) },
        { region: "South", product: "C", sales: numeric(50) },
      ],
      definition: {
        rowFieldIds: ["region", "product"],
        columnFieldIds: [],
        filters: [{
          id: "top-two-products",
          kind: "rank",
          fieldId: "product",
          measureId: sumMeasure.id,
          direction: "top",
          count: 2,
        }],
        measures: [sumMeasure],
      },
    });

    expect(result.rowTree.map((region) => ({
      region: region.value,
      products: region.children.map((product) => product.value),
      recordCount: region.recordCount,
    }))).toEqual([
      { region: "North", products: ["A", "C"], recordCount: 2 },
      { region: "South", products: ["B", "C"], recordCount: 2 },
    ]);
    expect(
      plainResultCells(result).find(({ role }) => role === "grandTotal"),
    ).toMatchObject({ value: 210 });
  });

  it("uses source order as the deterministic exact-count tie-breaker", () => {
    const result = computePivotResult({
      fields,
      records: [
        { region: "North", sales: numeric(50) },
        { region: "South", sales: numeric(50) },
        { region: "East", sales: numeric(40) },
      ],
      definition: {
        rowFieldIds: ["region"],
        columnFieldIds: [],
        filters: [{
          id: "top-one-region",
          kind: "rank",
          fieldId: "region",
          measureId: sumMeasure.id,
          direction: "top",
          count: 1,
        }],
        measures: [sumMeasure],
      },
    });

    expect(result.rowTree.map((member) => member.value)).toEqual(["North"]);
  });

  it("excludes nonnumeric aggregate values from rank candidates", () => {
    const minMeasure: PivotMeasure = {
      ...sumMeasure,
      id: "sales-min",
      caption: "Minimum of Sales",
      summarizeBy: "min",
    };
    const result = computePivotResult({
      fields,
      records: [
        { region: "North", sales: "not numeric" },
        { region: "South", sales: numeric(20) },
        { region: "East", sales: numeric(10) },
      ],
      definition: {
        rowFieldIds: ["region"],
        columnFieldIds: [],
        filters: [{
          id: "top-ten-regions",
          kind: "rank",
          fieldId: "region",
          measureId: minMeasure.id,
          direction: "top",
          count: 10,
        }],
        measures: [minMeasure],
      },
    });

    expect(result.rowTree.map((member) => member.value))
      .toEqual(["South", "East"]);
    expect(
      plainResultCells(result).find(({ role }) => role === "grandTotal"),
    ).toMatchObject({ value: 10 });
  });

  it("applies comparison value filters before rank filters", () => {
    const result = computePivotResult({
      fields,
      records: [
        { region: "North", sales: numeric(30) },
        { region: "South", sales: numeric(40) },
        { region: "East", sales: numeric(80) },
        { region: "West", sales: numeric(10) },
      ],
      definition: {
        rowFieldIds: ["region"],
        columnFieldIds: [],
        filters: [{
          id: "over-twenty",
          kind: "value",
          fieldId: "region",
          measureId: sumMeasure.id,
          operator: "greaterThan",
          value: numeric(20),
        }, {
          id: "bottom-two",
          kind: "rank",
          fieldId: "region",
          measureId: sumMeasure.id,
          direction: "bottom",
          count: 2,
        }],
        measures: [sumMeasure],
      },
    });

    expect(result.rowTree.map((member) => member.value))
      .toEqual(["North", "South"]);
    expect(
      plainResultCells(result).find(({ role }) => role === "grandTotal"),
    ).toMatchObject({ value: 70 });
  });

  it("ranks by one measure and applies explicit sorting by another", () => {
    const unitsMeasure: PivotMeasure = {
      id: "units-sum",
      sourceFieldId: "units",
      caption: "Sum of Units",
      summarizeBy: "sum",
    };
    const result = computePivotResult({
      fields: [...fields, { id: "units", name: "Units" }],
      records: [
        { region: "North", sales: numeric(60), units: numeric(1) },
        { region: "South", sales: numeric(70), units: numeric(3) },
        { region: "East", sales: numeric(20), units: numeric(100) },
      ],
      definition: {
        rowFieldIds: ["region"],
        columnFieldIds: [],
        filters: [{
          id: "top-two-sales",
          kind: "rank",
          fieldId: "region",
          measureId: sumMeasure.id,
          direction: "top",
          count: 2,
        }],
        measures: [sumMeasure, unitsMeasure],
        sort: [{
          fieldId: "region",
          direction: "descending",
          by: { kind: "value", measureId: unitsMeasure.id },
        }],
      },
    });

    expect(result.rowTree.map((member) => member.value))
      .toEqual(["South", "North"]);
  });

  it("rebuilds row, column, and grand totals after rank filtering", () => {
    const result = computePivotResult({
      fields,
      records: [
        { region: "North", product: "A", sales: numeric(60) },
        { region: "North", product: "B", sales: numeric(30) },
        { region: "South", product: "A", sales: numeric(10) },
        { region: "South", product: "B", sales: numeric(10) },
      ],
      definition: {
        rowFieldIds: ["region"],
        columnFieldIds: ["product"],
        filters: [{
          id: "top-product",
          kind: "rank",
          fieldId: "product",
          measureId: sumMeasure.id,
          direction: "top",
          count: 1,
        }],
        measures: [sumMeasure],
      },
    });

    expect(result.columnTree.map((member) => member.value)).toEqual(["A"]);
    expect(plainResultCells(result)).toEqual([
      expect.objectContaining({ role: "value", row: ["North"], column: ["A"], value: 60 }),
      expect.objectContaining({ role: "value", row: ["South"], column: ["A"], value: 10 }),
      expect.objectContaining({ role: "rowGrandTotal", row: ["North"], value: 60 }),
      expect.objectContaining({ role: "rowGrandTotal", row: ["South"], value: 10 }),
      expect.objectContaining({ role: "columnGrandTotal", column: ["A"], value: 70 }),
      expect.objectContaining({ role: "grandTotal", value: 70 }),
    ]);
    expect(result.includedRecordCount).toBe(2);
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
        filters: [],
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
        filters: [],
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
        filters: [],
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
        filters: [],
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
        filters: [],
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
        filters: [],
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

  it("applies typed include and exclude filters before building members and totals", () => {
    const filteredFields: readonly PivotSourceField[] = [
      ...fields,
      { id: "channel", name: "Channel" },
    ];
    const records: readonly PivotRecord[] = [
      { region: "North", product: "A", channel: "Online", sales: numeric(10) },
      { region: "North", product: "B", channel: "Online", sales: numeric(20) },
      { region: "South", product: "A", channel: "Retail", sales: numeric(7) },
      { region: "South", product: "A", channel: "Online", sales: numeric(3) },
      { region: "South", product: "B", channel: "Online", sales: numeric(5) },
    ];

    const result = computePivotResult({
      fields: filteredFields,
      records,
      definition: {
        rowFieldIds: ["region"],
        columnFieldIds: ["product"],
        filters: [
          {
            id: "online-only",
            kind: "items",
            fieldId: "channel",
            mode: "include",
            items: ["Online"],
          },
          {
            id: "exclude-product-b",
            kind: "items",
            fieldId: "product",
            mode: "exclude",
            items: ["B"],
          },
        ],
        measures: [sumMeasure],
      },
    });

    expect(result.sourceRecordCount).toBe(5);
    expect(result.includedRecordCount).toBe(2);
    expect(result.rowTree.map((member) => member.value)).toEqual([
      "North",
      "South",
    ]);
    expect(result.columnTree.map((member) => member.value)).toEqual(["A"]);
    expect(plainResultCells(result).map(({ role, row, column, value }) => ({
      role,
      row,
      column,
      value,
    }))).toEqual([
      { role: "value", row: ["North"], column: ["A"], value: 10 },
      { role: "value", row: ["South"], column: ["A"], value: 3 },
      { role: "rowGrandTotal", row: ["North"], column: [], value: 10 },
      { role: "rowGrandTotal", row: ["South"], column: [], value: 3 },
      { role: "columnGrandTotal", row: [], column: ["A"], value: 13 },
      { role: "grandTotal", row: [], column: [], value: 13 },
    ]);
  });

  it("matches blank, error, numeric date-serial, and string filter items by typed identity", () => {
    const typedFields: readonly PivotSourceField[] = [
      ...fields,
      { id: "eventDate", name: "Event Date" },
    ];
    const records: readonly PivotRecord[] = [
      { region: "North", product: "A", eventDate: numeric(45292), sales: numeric(10) },
      { region: "North", product: "A", eventDate: numeric(45293), sales: numeric(20) },
      { region: "North", product: "A", eventDate: "45292", sales: numeric(30) },
      { region: "North", product: "A", eventDate: null, sales: numeric(40) },
      {
        region: "North",
        product: "A",
        eventDate: new SpreadsheetError(ErrorType.NA),
        sales: numeric(50),
      },
      { region: "North", product: "A", eventDate: ErrorType.NA, sales: numeric(60) },
    ];
    const computeForItem = (item: CellValue) => computePivotResult({
      fields: typedFields,
      records,
      definition: {
        rowFieldIds: [],
        columnFieldIds: [],
        filters: [{
          id: "event-date-item",
          kind: "items",
          fieldId: "eventDate",
          mode: "include",
          items: [item],
        }],
        measures: [sumMeasure],
      },
    });

    const dateSerial = computeForItem(numeric(45292));
    expect(dateSerial.includedRecordCount).toBe(1);
    expect(plainValue(dateSerial.cells[0]?.value ?? null)).toBe(10);

    const blank = computeForItem(null);
    expect(blank.includedRecordCount).toBe(1);
    expect(plainValue(blank.cells[0]?.value ?? null)).toBe(40);

    const error = computeForItem(new SpreadsheetError(ErrorType.NA));
    expect(error.includedRecordCount).toBe(1);
    expect(plainValue(error.cells[0]?.value ?? null)).toBe(50);

    const errorText = computeForItem(ErrorType.NA);
    expect(errorText.includedRecordCount).toBe(1);
    expect(plainValue(errorText.cells[0]?.value ?? null)).toBe(60);
  });

  it("gives empty include and exclude item sets deterministic identities", () => {
    const computeWithMode = (mode: "include" | "exclude") => computePivotResult({
      fields,
      records: [
        { region: "North", product: "A", sales: numeric(10) },
        { region: "South", product: "B", sales: numeric(20) },
      ],
      definition: {
        rowFieldIds: [],
        columnFieldIds: [],
        filters: [{
          id: "empty-items",
          kind: "items",
          fieldId: "region",
          mode,
          items: [],
        }],
        measures: [sumMeasure],
      },
    });

    const include = computeWithMode("include");
    expect(include.includedRecordCount).toBe(0);
    expect(plainValue(include.cells[0]?.value ?? null)).toBeNull();

    const exclude = computeWithMode("exclude");
    expect(exclude.includedRecordCount).toBe(2);
    expect(plainValue(exclude.cells[0]?.value ?? null)).toBe(30);
  });

  it("rejects duplicate axis fields and invalid measure definitions", () => {
    expect(() => computePivotResult({
      fields,
      records: [],
      definition: {
        ...definition,
        collapsedRowMemberIds: ["duplicate", "duplicate"],
      },
    })).toThrowError(expect.objectContaining({
      code: "invalidDefinition",
    }));

    expect(() => computePivotResult({
      fields,
      records: [],
      definition: {
        ...definition,
        collapsedColumnMemberIds: ["duplicate", "duplicate"],
      },
    })).toThrowError(expect.objectContaining({
      code: "invalidDefinition",
    }));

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
        reportLayout: "stacked" as "tabular",
      },
    })).toThrowError(expect.objectContaining({
      code: "invalidDefinition",
    }));

    expect(() => computePivotResult({
      fields,
      records: [],
      definition: {
        ...definition,
        repeatItemLabels: "sometimes" as unknown as boolean,
      },
    })).toThrowError(expect.objectContaining({
      code: "invalidDefinition",
    }));

    expect(() => computePivotResult({
      fields,
      records: [],
      definition: {
        ...definition,
        showItemsWithNoDataFieldIds: ["region", "region"],
      },
    })).toThrowError(expect.objectContaining({
      code: "invalidDefinition",
    }));

    expect(() => computePivotResult({
      fields,
      records: [],
      definition: {
        ...definition,
        showItemsWithNoDataFieldIds: ["sales"],
      },
    })).toThrowError(expect.objectContaining({
      code: "invalidDefinition",
    }));

    expect(() => computePivotResult({
      fields,
      records: [],
      definition: {
        ...definition,
        style: {
          styleId: "neon" as "none",
          showRowHeaders: true,
          showColumnHeaders: true,
          bandedRows: true,
          bandedColumns: false,
        },
      },
    })).toThrowError(expect.objectContaining({
      code: "invalidDefinition",
    }));

    expect(() => computePivotResult({
      fields,
      records: [],
      definition: {
        ...definition,
        style: {
          styleId: "lightGreen",
          showRowHeaders: "yes" as unknown as boolean,
          showColumnHeaders: true,
          bandedRows: true,
          bandedColumns: false,
        },
      },
    })).toThrowError(expect.objectContaining({
      code: "invalidDefinition",
    }));

    expect(() => computePivotResult({
      fields,
      records: [],
      definition: {
        ...definition,
        subtotals: [{ fieldId: "sales", mode: "automatic" }],
      },
    })).toThrowError(expect.objectContaining({
      code: "invalidDefinition",
    }));

    expect(() => computePivotResult({
      fields,
      records: [],
      definition: {
        ...definition,
        subtotals: [
          { fieldId: "region", mode: "automatic" },
          { fieldId: "region", mode: "automatic" },
        ],
      },
    })).toThrowError(expect.objectContaining({
      code: "invalidDefinition",
    }));

    expect(() => computePivotResult({
      fields,
      records: [],
      definition: {
        ...definition,
        subtotals: [{
          fieldId: "region",
          mode: "custom" as "automatic",
        }],
      },
    })).toThrowError(expect.objectContaining({
      code: "invalidDefinition",
    }));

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

    expect(() => computePivotResult({
      fields,
      records: [],
      definition: {
        ...definition,
        measures: [
          sumMeasure,
          {
            ...sumMeasure,
            id: "sales-copy",
            caption: "sum OF sales",
          },
        ],
      },
    })).toThrowError(expect.objectContaining({
      code: "invalidDefinition",
    }));

    expect(() => computePivotResult({
      fields,
      records: [],
      definition: {
        ...definition,
        filters: [{
          id: "bad-filter",
          kind: "items",
          fieldId: "missing",
          mode: "include",
          items: [],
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
        filters: [
          {
            id: "duplicate-filter",
            kind: "items",
            fieldId: "region",
            mode: "include",
            items: ["North"],
          },
          {
            id: "duplicate-filter",
            kind: "items",
            fieldId: "product",
            mode: "exclude",
            items: ["B"],
          },
        ],
      },
    })).toThrowError(expect.objectContaining({
      code: "duplicateFilter",
    }));

    expect(() => computePivotResult({
      fields,
      records: [],
      definition: {
        ...definition,
        filters: [{
          id: "non-axis-label-filter",
          kind: "label",
          fieldId: "sales",
          operator: "contains",
          value: "1",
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
        filters: [
          {
            id: "first-region-label-filter",
            kind: "label",
            fieldId: "region",
            operator: "contains",
            value: "n",
          },
          {
            id: "second-region-label-filter",
            kind: "label",
            fieldId: "region",
            operator: "beginsWith",
            value: "s",
          },
        ],
      },
    })).toThrowError(expect.objectContaining({
      code: "duplicateFilter",
    }));

    expect(() => computePivotResult({
      fields,
      records: [],
      definition: {
        ...definition,
        filters: [{
          id: "invalid-label-filter",
          kind: "label",
          fieldId: "region",
          operator: "startsWith" as "beginsWith",
          value: "",
        }],
      },
    })).toThrowError(expect.objectContaining({
      code: "unsupportedFilter",
    }));

    expect(() => computePivotResult({
      fields,
      records: [],
      definition: {
        ...definition,
        filters: [{
          id: "missing-rank-filter-measure",
          kind: "rank",
          fieldId: "region",
          measureId: "missing",
          direction: "top",
          count: 10,
        }],
      },
    })).toThrowError(expect.objectContaining({
      code: "unknownMeasure",
    }));

    expect(() => computePivotResult({
      fields,
      records: [],
      definition: {
        ...definition,
        filters: [{
          id: "invalid-rank-filter-count",
          kind: "rank",
          fieldId: "region",
          measureId: sumMeasure.id,
          direction: "top",
          count: 0,
        }],
      },
    })).toThrowError(expect.objectContaining({
      code: "unsupportedFilter",
    }));

    expect(() => computePivotResult({
      fields,
      records: [],
      definition: {
        ...definition,
        filters: [{
          id: "invalid-rank-filter-direction",
          kind: "rank",
          fieldId: "region",
          measureId: sumMeasure.id,
          direction: "middle" as "top",
          count: 10,
        }],
      },
    })).toThrowError(expect.objectContaining({
      code: "unsupportedFilter",
    }));

    expect(() => computePivotResult({
      fields,
      records: [],
      definition: {
        ...definition,
        filters: [{
          id: "missing-value-filter-measure",
          kind: "value",
          fieldId: "region",
          measureId: "missing",
          operator: "greaterThan",
          value: numeric(10),
        }],
      },
    })).toThrowError(expect.objectContaining({
      code: "unknownMeasure",
    }));

    expect(() => computePivotResult({
      fields,
      records: [],
      definition: {
        ...definition,
        filters: [{
          id: "invalid-between-filter",
          kind: "value",
          fieldId: "region",
          measureId: sumMeasure.id,
          operator: "between",
          value: numeric(20),
        }],
      },
    })).toThrowError(expect.objectContaining({
      code: "unsupportedFilter",
    }));

    expect(() => computePivotResult({
      fields,
      records: [],
      definition: {
        ...definition,
        filters: [{
          id: "reversed-between-filter",
          kind: "value",
          fieldId: "region",
          measureId: sumMeasure.id,
          operator: "between",
          value: numeric(20),
          secondValue: numeric(10),
        }],
      },
    })).toThrowError(expect.objectContaining({
      code: "unsupportedFilter",
    }));

    expect(() => computePivotResult({
      fields,
      records: [],
      definition: {
        ...definition,
        sort: [
          {
            fieldId: "region",
            direction: "ascending",
            by: { kind: "label" },
          },
          {
            fieldId: "region",
            direction: "descending",
            by: { kind: "value", measureId: sumMeasure.id },
          },
        ],
      },
    })).toThrowError(expect.objectContaining({
      code: "duplicateSort",
    }));

    expect(() => computePivotResult({
      fields,
      records: [],
      definition: {
        ...definition,
        sort: [{
          fieldId: "product",
          direction: "ascending",
          by: { kind: "value", measureId: "missing" },
        }],
      },
    })).toThrowError(expect.objectContaining({
      code: "unknownMeasure",
    }));
  });
});

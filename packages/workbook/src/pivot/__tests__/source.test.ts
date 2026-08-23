import { SpreadsheetError } from "@msheet/core/errors";
import {
  isNumericValue,
  numericToApproxNumber,
} from "@msheet/core/numeric";
import type { CellValue } from "@msheet/core/types";
import { describe, expect, it } from "vitest";
import {
  computePivotResult,
  createPivotRangeSource,
  createPivotTableSource,
  PivotSourceResolutionError,
  SpreadsheetEngine,
  type PivotRecord,
} from "../../index";

function createWorkbook(): SpreadsheetEngine {
  return new SpreadsheetEngine({
    persistence: null,
    rows: 30,
    cols: 12,
    includeDefaultFormulaFunctionPacks: false,
  });
}

function firstSheetId(engine: SpreadsheetEngine): string {
  return engine.getState().sheetOrder[0]!;
}

function setMatrix(
  engine: SpreadsheetEngine,
  sheetId: string,
  startRow: number,
  startCol: number,
  rows: readonly (readonly string[])[],
): void {
  rows.forEach((values, rowOffset) => {
    values.forEach((value, colOffset) => {
      engine.setCellInput(
        sheetId,
        startRow + rowOffset,
        startCol + colOffset,
        value,
      );
    });
  });
}

function plainValue(
  value: CellValue | undefined,
): string | number | boolean | null {
  if (value === undefined || value === null) return null;
  if (isNumericValue(value)) return numericToApproxNumber(value);
  if (value instanceof SpreadsheetError) return value.type;
  return value;
}

function plainRecords(records: readonly PivotRecord[]) {
  return records.map((record) => Object.fromEntries(
    Object.entries(record).map(([fieldId, value]) => [
      fieldId,
      plainValue(value),
    ]),
  ));
}

describe("pivot workbook source adapters", () => {
  it("resolves a range into stable fields and records consumable by the pivot kernel", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    setMatrix(engine, sheetId, 0, 0, [
      ["Region", "Product", "Sales"],
      ["North", "A", "=5+5"],
      ["North", "B", "20"],
      ["South", "A", "7"],
    ]);
    engine.hideRows(sheetId, 2);
    engine.setFilteredRows(sheetId, [3]);

    const source = createPivotRangeSource({
      id: "sales-range",
      sheetId,
      range: {
        start: { row: 3, col: 2 },
        end: { row: 0, col: 0 },
      },
    });
    const resolved = engine.resolvePivotSource(source);

    expect(source.range).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 3, col: 2 },
    });
    expect(resolved.fields).toEqual([
      {
        id: "sales-range:field:1",
        kind: "text",
        name: "Region",
        sourceColumn: 0,
      },
      {
        id: "sales-range:field:2",
        kind: "text",
        name: "Product",
        sourceColumn: 1,
      },
      {
        id: "sales-range:field:3",
        kind: "number",
        name: "Sales",
        sourceColumn: 2,
      },
    ]);
    expect(resolved.headerRow).toBe(0);
    expect(resolved.dataRange).toEqual({
      start: { row: 1, col: 0 },
      end: { row: 3, col: 2 },
    });
    expect(resolved.sourceRows).toEqual([1, 2, 3]);
    expect(plainRecords(resolved.records)).toEqual([
      {
        "sales-range:field:1": "North",
        "sales-range:field:2": "A",
        "sales-range:field:3": 10,
      },
      {
        "sales-range:field:1": "North",
        "sales-range:field:2": "B",
        "sales-range:field:3": 20,
      },
      {
        "sales-range:field:1": "South",
        "sales-range:field:2": "A",
        "sales-range:field:3": 7,
      },
    ]);

    const result = computePivotResult({
      fields: resolved.fields,
      records: resolved.records,
      definition: {
        rowFieldIds: [resolved.fields[0]!.id],
        columnFieldIds: [resolved.fields[1]!.id],
        filters: [],
        measures: [{
          id: "sales-sum",
          sourceFieldId: resolved.fields[2]!.id,
          caption: "Sum of Sales",
          summarizeBy: "sum",
        }],
      },
    });
    expect(plainValue(result.cells[result.cells.length - 1]?.value)).toBe(37);

    engine.setCellInput(sheetId, 0, 0, "Area");
    const renamed = engine.resolvePivotSource(source);
    expect(renamed.fields[0]).toEqual({
      id: "sales-range:field:1",
      kind: "text",
      name: "Area",
      sourceColumn: 0,
    });
  });

  it("owns object-valued records returned by source resolution", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    setMatrix(engine, sheetId, 0, 0, [["Metric"], ["42"]]);
    const source = createPivotRangeSource({
      id: "owned-records",
      sheetId,
      range: {
        start: { row: 0, col: 0 },
        end: { row: 1, col: 0 },
      },
    });
    const revision = engine.getRuntimeRevision();
    const resolved = engine.resolvePivotSource(source);
    const value = resolved.records[0]?.[resolved.fields[0]!.id];
    expect(value).toEqual({ kind: "number", value: 42 });

    (value as { kind: "number"; value: number }).value = 99;

    expect(engine.getCellData(sheetId, 1, 0)?.value)
      .toEqual({ kind: "number", value: 42 });
    expect(engine.getRuntimeRevision()).toBe(revision);
  });

  it("resolves table columns by stable ids and excludes headers and totals", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    setMatrix(engine, sheetId, 0, 0, [
      ["Region", "Product", "Sales"],
      ["North", "A", "10"],
      ["North", "B", "20"],
      ["South", "A", "7"],
    ]);

    const table = engine.createTable({
      sheetId,
      start: { row: 0, col: 0 },
      end: { row: 3, col: 2 },
      name: "SalesData",
      hasHeaders: true,
    });
    expect(table).not.toBeNull();
    expect(engine.setTableTotalRow(table!.id, true)).not.toBeNull();
    engine.hideRows(sheetId, 2);
    engine.setFilteredRows(sheetId, [3]);

    const source = createPivotTableSource({
      id: "sales-table-source",
      tableId: table!.id,
    });
    const resolved = engine.resolvePivotSource(source);

    expect(resolved.fields).toEqual([
      { id: "column_1", kind: "text", name: "Region", sourceColumn: 0 },
      { id: "column_2", kind: "text", name: "Product", sourceColumn: 1 },
      { id: "column_3", kind: "number", name: "Sales", sourceColumn: 2 },
    ]);
    expect(resolved.headerRow).toBe(0);
    expect(resolved.dataRange).toEqual({
      start: { row: 1, col: 0 },
      end: { row: 3, col: 2 },
    });
    expect(resolved.sourceRows).toEqual([1, 2, 3]);
    expect(plainRecords(resolved.records)).toEqual([
      { column_1: "North", column_2: "A", column_3: 10 },
      { column_1: "North", column_2: "B", column_3: 20 },
      { column_1: "South", column_2: "A", column_3: 7 },
    ]);

    engine.setCellInput(sheetId, 0, 0, "Area");
    const renamed = engine.resolvePivotSource(source);
    expect(renamed.fields[0]).toEqual({
      id: "column_1",
      kind: "text",
      name: "Area",
      sourceColumn: 0,
    });
  });

  it("uses table metadata names and includes the first row when a table has no headers", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    setMatrix(engine, sheetId, 5, 2, [
      ["North", "10"],
      ["South", "20"],
    ]);

    const table = engine.createTable({
      sheetId,
      start: { row: 5, col: 2 },
      end: { row: 6, col: 3 },
      name: "HeaderlessData",
      hasHeaders: false,
    });
    const resolved = engine.resolvePivotSource(createPivotTableSource({
      id: "headerless-source",
      tableId: table!.id,
    }));

    expect(resolved.fields).toEqual([
      { id: "column_1", kind: "text", name: "Column1", sourceColumn: 2 },
      { id: "column_2", kind: "number", name: "Column2", sourceColumn: 3 },
    ]);
    expect(resolved.headerRow).toBeNull();
    expect(resolved.sourceRows).toEqual([5, 6]);
    expect(plainRecords(resolved.records)).toEqual([
      { column_1: "North", column_2: 10 },
      { column_1: "South", column_2: 20 },
    ]);
  });

  it("preserves temporal field semantics alongside numeric serial values", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    setMatrix(engine, sheetId, 0, 0, [
      ["Date", "Sales"],
      ["2026-01-01", "10"],
      ["2026-01-02", "20"],
    ]);

    const resolved = engine.resolvePivotSource(createPivotRangeSource({
      id: "dated-sales",
      sheetId,
      range: {
        start: { row: 0, col: 0 },
        end: { row: 2, col: 1 },
      },
    }));

    expect(resolved.fields).toEqual([
      {
        id: "dated-sales:field:1",
        kind: "date",
        name: "Date",
        sourceColumn: 0,
      },
      {
        id: "dated-sales:field:2",
        kind: "number",
        name: "Sales",
        sourceColumn: 1,
      },
    ]);
    expect(plainRecords(resolved.records)).toEqual([
      {
        "dated-sales:field:1": 46023,
        "dated-sales:field:2": 10,
      },
      {
        "dated-sales:field:1": 46024,
        "dated-sales:field:2": 20,
      },
    ]);
  });

  it("infers temporal semantics for formula results from their display format", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    setMatrix(engine, sheetId, 0, 0, [
      ["Raw Date", "Calculated Date", "Metric"],
      ["2026-01-01", "=A2", "=1+1"],
      ["2026-01-02", "=A3", "=2+2"],
    ]);
    engine.formatCells(sheetId, [
      { row: 1, col: 1 },
      { row: 2, col: 1 },
    ], {
      displayFormat: "yyyy-mm-dd",
    });
    engine.formatCells(sheetId, [
      { row: 1, col: 2 },
      { row: 2, col: 2 },
    ], {
      displayFormat: "0.00",
    });

    expect(engine.getCellData(sheetId, 1, 1)).toMatchObject({
      source: { kind: "formula" },
      format: { displayFormat: "yyyy-mm-dd" },
    });
    const resolved = engine.resolvePivotSource(createPivotRangeSource({
      id: "calculated-dates",
      sheetId,
      range: {
        start: { row: 0, col: 1 },
        end: { row: 2, col: 2 },
      },
    }));

    expect(resolved.fields).toEqual([
      {
        displayFormat: "yyyy-mm-dd",
        id: "calculated-dates:field:1",
        kind: "date",
        name: "Calculated Date",
        sourceColumn: 1,
      },
      {
        displayFormat: "0.00",
        id: "calculated-dates:field:2",
        kind: "number",
        name: "Metric",
        sourceColumn: 2,
      },
    ]);
    expect(plainRecords(resolved.records)).toEqual([
      {
        "calculated-dates:field:1": 46023,
        "calculated-dates:field:2": 2,
      },
      {
        "calculated-dates:field:1": 46024,
        "calculated-dates:field:2": 4,
      },
    ]);
  });

  it("accepts numeric and boolean range headers but rejects blank and duplicate headers", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);
    setMatrix(engine, sheetId, 0, 0, [
      ["2025", "TRUE"],
      ["1", "2"],
    ]);

    const valid = engine.resolvePivotSource(createPivotRangeSource({
      id: "typed-headers",
      sheetId,
      range: {
        start: { row: 0, col: 0 },
        end: { row: 1, col: 1 },
      },
    }));
    expect(valid.fields.map((field) => field.name)).toEqual(["2025", "TRUE"]);

    engine.setCellInput(sheetId, 4, 0, "Region");
    engine.setCellInput(sheetId, 4, 1, "region");
    expect(() => engine.resolvePivotSource(createPivotRangeSource({
      id: "duplicate-headers",
      sheetId,
      range: {
        start: { row: 4, col: 0 },
        end: { row: 5, col: 1 },
      },
    }))).toThrowError(expect.objectContaining({
      code: "duplicateHeader",
      fieldIndex: 1,
    }));

    engine.setCellInput(sheetId, 7, 0, "Region");
    expect(() => engine.resolvePivotSource(createPivotRangeSource({
      id: "blank-header",
      sheetId,
      range: {
        start: { row: 7, col: 0 },
        end: { row: 8, col: 1 },
      },
    }))).toThrowError(expect.objectContaining({
      code: "emptyHeader",
      fieldIndex: 1,
    }));
  });

  it("reports missing and malformed sources with structured errors", () => {
    const engine = createWorkbook();
    const sheetId = firstSheetId(engine);

    expect(() => engine.resolvePivotSource(createPivotTableSource({
      id: "missing-table-source",
      tableId: "missing-table",
    }))).toThrowError(expect.objectContaining({
      code: "missingTable",
    }));

    expect(() => engine.resolvePivotSource(createPivotRangeSource({
      id: "missing-sheet-source",
      sheetId: "missing-sheet",
      range: {
        start: { row: 0, col: 0 },
        end: { row: 1, col: 0 },
      },
    }))).toThrowError(expect.objectContaining({
      code: "missingSheet",
    }));

    expect(() => engine.resolvePivotSource({
      id: "bad-field-count",
      kind: "range",
      revision: 1,
      sheetId,
      range: {
        start: { row: 0, col: 0 },
        end: { row: 1, col: 1 },
      },
      fieldIds: ["only-one"],
    })).toThrowError(expect.objectContaining({
      code: "fieldCountMismatch",
    }));

    expect(() => createPivotRangeSource({
      id: "outside-grid",
      sheetId,
      range: {
        start: { row: -1, col: 0 },
        end: { row: 1, col: 1 },
      },
    })).toThrowError(PivotSourceResolutionError);
  });
});

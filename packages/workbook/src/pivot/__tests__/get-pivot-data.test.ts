import { ErrorType, SpreadsheetError } from "@msheet/core/errors";
import {
  isNumericValue,
  numberBackend,
  numericToApproxNumber,
} from "@msheet/core/numeric";
import type { CellValue } from "@msheet/core/types";
import { describe, expect, it } from "vitest";
import {
  createPivotRangeSource,
  resolvePivotDataQuery,
  SpreadsheetEngine,
  type PivotDefinition,
  type PivotResultCell,
} from "../../index";

const sourceId = "get-pivot-data-sales";
const regionFieldId = `${sourceId}:field:1`;
const productFieldId = `${sourceId}:field:2`;
const yearFieldId = `${sourceId}:field:3`;
const salesFieldId = `${sourceId}:field:4`;

function createSalesPivot() {
  const engine = new SpreadsheetEngine({
    persistence: null,
    rows: 40,
    cols: 20,
    locale: "en-US",
  });
  const sheetId = engine.getState().sheetOrder[0]!;
  [
    ["Region", "Product", "Year", "Sales"],
    ["North", "Apples", "2025", "10"],
    ["North", "Oranges", "2025", "20"],
    ["South", "Apples", "2025", "30"],
    ["South", "Oranges", "2026", "40"],
  ].forEach((row, rowIndex) => {
    row.forEach((value, colIndex) => {
      engine.setCellInput(sheetId, rowIndex, colIndex, value);
    });
  });
  engine.addPivotSource(createPivotRangeSource({
    id: sourceId,
    sheetId,
    range: {
      start: { row: 0, col: 0 },
      end: { row: 4, col: 3 },
    },
  }));

  const definition: PivotDefinition = {
    rowFieldIds: [regionFieldId, productFieldId],
    columnFieldIds: [yearFieldId],
    filters: [],
    measures: [
      {
        id: "sales-raw",
        sourceFieldId: salesFieldId,
        caption: "Sum of Sales",
        summarizeBy: "sum",
      },
      {
        id: "sales-percent",
        sourceFieldId: salesFieldId,
        caption: "% of Grand Total",
        summarizeBy: "sum",
        valueCalculation: { kind: "percentOfGrandTotal" },
      },
    ],
  };
  const created = engine.createPivotTable({
    name: "Sales Pivot",
    sourceId,
    sheetId,
    anchor: { row: 8, col: 0 },
    definition,
  });
  if (!created.ok) throw new Error(created.error.message);
  return {
    engine,
    sheetId,
    pivotTableId: created.pivotTable.id,
  };
}

function approximate(value: CellValue | undefined): number | null {
  return value && isNumericValue(value)
    ? numericToApproxNumber(value)
    : null;
}

function expectCellError(
  engine: SpreadsheetEngine,
  sheetId: string,
  row: number,
  col: number,
  type: ErrorType,
): void {
  const value = engine.getCellData(sheetId, row, col)?.value;
  expect(value).toBeInstanceOf(SpreadsheetError);
  expect((value as SpreadsheetError).type).toBe(type);
}

describe("GETPIVOTDATA semantic PivotTable queries", () => {
  it("publishes one immutable semantic index for each result revision", () => {
    const { engine, pivotTableId } = createSalesPivot();
    const firstState = engine.getPivotTableResultState(pivotTableId);
    const repeatedState = engine.getPivotTableResultState(pivotTableId);
    const firstIndex = firstState?.semanticIndex;

    expect(firstIndex).toBeTruthy();
    expect(repeatedState?.semanticIndex).toBe(firstIndex);
    expect(Object.isFrozen(firstIndex)).toBe(true);
    expect(Object.isFrozen(firstIndex?.axisFieldIds)).toBe(true);
    expect(firstIndex?.semanticCellCount).toBe(
      (firstState?.result?.cells.length ?? 0)
        + (firstState?.result?.groupCells.length ?? 0),
    );
    expect(firstIndex?.axisFieldIds).toEqual([
      regionFieldId,
      productFieldId,
      yearFieldId,
    ]);

    const refreshed = engine.refreshPivotTable(pivotTableId);
    if (!refreshed.ok) throw new Error(refreshed.error.message);
    expect(refreshed.resultState.resultRevision).toBe(
      (firstState?.resultRevision ?? 0) + 1,
    );
    expect(refreshed.resultState.semanticIndex).not.toBe(firstIndex);
  });

  it("resolves through the published index without rescanning result cells", () => {
    const { engine, pivotTableId } = createSalesPivot();
    const state = engine.getPivotTableResultState(pivotTableId);
    if (!state?.result || !state.semanticIndex) {
      throw new Error("Expected an indexed PivotTable result.");
    }
    const unreadableCells = new Proxy<readonly PivotResultCell[]>([], {
      get() {
        throw new Error("GETPIVOTDATA rescanned the semantic result cells.");
      },
    });

    const queried = resolvePivotDataQuery({
      ...state,
      result: {
        ...state.result,
        cells: unreadableCells,
        groupCells: unreadableCells,
      },
    }, {
      dataField: "Sum of Sales",
      items: [
        { field: "Region", item: "North" },
        { field: "Product", item: "Apples" },
        { field: "Year", item: numberBackend.fromNumber(2025) },
      ],
    }, {
      locale: "en-US",
      numericBackend: numberBackend,
    });

    expect(queried.ok && approximate(queried.value)).toBe(10);
  });

  it("queries details, hidden hierarchy aggregates, totals, and M4 value calculations", () => {
    const { engine, pivotTableId } = createSalesPivot();
    const detailItems = [
      { field: "Region", item: "North" },
      { field: "Product", item: "Apples" },
      { field: "Year", item: numberBackend.fromNumber(2025) },
    ];

    const detail = engine.getPivotTableData(pivotTableId, {
      dataField: "Sum of Sales",
      items: detailItems,
    });
    expect(detail.ok && approximate(detail.value)).toBe(10);
    expect(detail.ok && detail.coordinates).toMatchObject({
      measureId: "sales-raw",
      row: [{ fieldId: regionFieldId }, { fieldId: productFieldId }],
      column: [{ fieldId: yearFieldId }],
    });

    const subtotal = engine.getPivotTableData(pivotTableId, {
      dataField: "Sum of Sales",
      items: [
        { field: "Region", item: "North" },
        { field: "Year", item: numberBackend.fromNumber(2025) },
      ],
    });
    expect(subtotal.ok && approximate(subtotal.value)).toBe(30);

    const grandTotal = engine.getPivotTableData(pivotTableId, {
      dataField: "Sum of Sales",
    });
    expect(grandTotal.ok && approximate(grandTotal.value)).toBe(100);

    const percent = engine.getPivotTableData(pivotTableId, {
      dataField: "% of Grand Total",
      items: detailItems,
    });
    expect(percent.ok && approximate(percent.value)).toBeCloseTo(0.1);

    expect(engine.getPivotTableData(pivotTableId, {
      dataField: "Sales",
    })).toMatchObject({
      ok: false,
      error: { code: "ambiguousDataField" },
    });
  });

  it("evaluates formulas and maps query failures to spreadsheet errors", () => {
    const { engine, sheetId } = createSalesPivot();
    engine.setCellInput(
      sheetId,
      0,
      10,
      '=GETPIVOTDATA("Sum of Sales",A9,"Region","North","Product","Apples","Year",2025)',
    );
    expect(approximate(engine.getCellData(sheetId, 0, 10)?.value)).toBe(10);

    engine.setCellInput(
      sheetId,
      1,
      10,
      '=GETPIVOTDATA("Sum of Sales",A9,"Region","Atlantis")',
    );
    expectCellError(engine, sheetId, 1, 10, ErrorType.REF);

    engine.setCellInput(
      sheetId,
      2,
      10,
      '=GETPIVOTDATA("Sum of Sales",A9,"Unknown Field","North")',
    );
    expectCellError(engine, sheetId, 2, 10, ErrorType.VALUE);

    engine.setCellInput(
      sheetId,
      3,
      10,
      '=GETPIVOTDATA("Sum of Sales",K10)',
    );
    expectCellError(engine, sheetId, 3, 10, ErrorType.REF);
  });

  it("stays stable across sort, compact layout, and collapsed hierarchy state", () => {
    const { engine, sheetId, pivotTableId } = createSalesPivot();
    engine.setCellInput(
      sheetId,
      0,
      10,
      '=GETPIVOTDATA("Sum of Sales",A9,"Region","North","Product","Apples","Year",2025)',
    );
    const northMemberId = engine.getPivotTableResultState(pivotTableId)
      ?.result?.rowTree.find((member) => member.value === "North")?.id;
    if (!northMemberId) throw new Error("Expected the North member identity.");
    const pivotTable = engine.getPivotTable(pivotTableId)!;
    const updated = engine.updatePivotTableDefinition(pivotTableId, {
      ...pivotTable.definition,
      reportLayout: "compact",
      collapsedRowMemberIds: [northMemberId],
      sort: [{
        fieldId: regionFieldId,
        direction: "descending",
        by: { kind: "label" },
      }],
    });
    if (!updated.ok) throw new Error(updated.error.message);

    expect(approximate(engine.getCellData(sheetId, 0, 10)?.value)).toBe(10);

    const filtered = engine.updatePivotTableDefinition(pivotTableId, {
      ...updated.pivotTable.definition,
      filters: [{
        id: "only-south",
        kind: "axisItems",
        fieldId: regionFieldId,
        mode: "include",
        items: ["South"],
      }],
    });
    if (!filtered.ok) throw new Error(filtered.error.message);
    expectCellError(engine, sheetId, 0, 10, ErrorType.REF);
  });

  it("publishes refreshed PivotTable values and dependent formulas in one transaction", () => {
    const { engine, sheetId, pivotTableId } = createSalesPivot();
    engine.setCellInput(
      sheetId,
      0,
      10,
      '=GETPIVOTDATA("Sum of Sales",A9,"Region","North","Product","Apples","Year",2025)',
    );
    expect(approximate(engine.getCellData(sheetId, 0, 10)?.value)).toBe(10);

    engine.setCellInput(sheetId, 1, 3, "15");
    expect(approximate(engine.getCellData(sheetId, 0, 10)?.value)).toBe(10);

    const refreshed = engine.refreshPivotTable(pivotTableId);
    if (!refreshed.ok) throw new Error(refreshed.error.message);
    expect(approximate(engine.getCellData(sheetId, 0, 10)?.value)).toBe(15);
    const refreshedCell = refreshed.resultState.result?.cells.find((cell) => (
      cell.coordinates.measureId === "sales-raw"
      && cell.coordinates.row[cell.coordinates.row.length - 1]?.value === "Apples"
      && cell.coordinates.row[0]?.value === "North"
      && approximate(cell.coordinates.column[0]?.value) === 2025
    ));
    expect(approximate(refreshedCell?.value)).toBe(15);
  });

  it("addresses localized date-group members by their displayed labels", () => {
    const groupedSourceId = "get-pivot-data-dates";
    const dateFieldId = `${groupedSourceId}:field:1`;
    const groupedSalesFieldId = `${groupedSourceId}:field:2`;
    const engine = new SpreadsheetEngine({
      persistence: null,
      rows: 30,
      cols: 12,
      locale: "en-US",
      dateOrderPreference: "mdy",
    });
    const sheetId = engine.getState().sheetOrder[0]!;
    [
      ["Order Date", "Sales"],
      ["1/15/2025", "10"],
      ["2/20/2025", "20"],
    ].forEach((row, rowIndex) => {
      row.forEach((value, colIndex) => {
        engine.setCellInput(sheetId, rowIndex, colIndex, value);
      });
    });
    engine.addPivotSource(createPivotRangeSource({
      id: groupedSourceId,
      sheetId,
      range: {
        start: { row: 0, col: 0 },
        end: { row: 2, col: 1 },
      },
    }));
    const created = engine.createPivotTable({
      sourceId: groupedSourceId,
      sheetId,
      anchor: { row: 6, col: 0 },
      definition: {
        rowFieldIds: [dateFieldId],
        columnFieldIds: [],
        filters: [],
        measures: [{
          id: "grouped-sales",
          sourceFieldId: groupedSalesFieldId,
          caption: "Sum of Sales",
          summarizeBy: "sum",
        }],
        dateGroupings: [{
          fieldId: dateFieldId,
          levels: ["year", "month"],
        }],
      },
    });
    if (!created.ok) throw new Error(created.error.message);

    const queried = engine.getPivotTableData(created.pivotTable.id, {
      dataField: "Sum of Sales",
      items: [
        { field: "Years", item: "2025" },
        { field: "Months", item: "January" },
      ],
    });
    expect(queried.ok && approximate(queried.value)).toBe(10);
    const sourceFieldAlias = engine.getPivotTableData(created.pivotTable.id, {
      dataField: "Sales",
      items: [
        { field: "Years", item: "2025" },
        { field: "Months", item: "January" },
      ],
    });
    expect(sourceFieldAlias.ok && approximate(sourceFieldAlias.value)).toBe(10);

    engine.setCellInput(
      sheetId,
      0,
      8,
      '=GETPIVOTDATA("Sum of Sales",A7,"Years","2025","Months","January")',
    );
    expect(approximate(engine.getCellData(sheetId, 0, 8)?.value)).toBe(10);
  });
});

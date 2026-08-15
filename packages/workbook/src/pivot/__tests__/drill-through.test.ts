import {
  isNumericValue,
  numberBackend,
  numericToApproxNumber,
} from "@msheet/core/numeric";
import type { CellValue } from "@msheet/core/types";
import { describe, expect, it } from "vitest";
import {
  createPivotRangeSource,
  createPivotTableSource,
  SpreadsheetEngine,
  type PivotDefinition,
  type PivotTabularLayoutCell,
} from "../../index";

const sourceId = "drill-through-sales";
const regionFieldId = `${sourceId}:field:1`;
const productFieldId = `${sourceId}:field:2`;
const salesFieldId = `${sourceId}:field:3`;

function createFixture(filters: PivotDefinition["filters"] = []) {
  const engine = new SpreadsheetEngine({
    persistence: null,
    rows: 40,
    cols: 12,
    locale: "en-US",
  });
  const sheetId = engine.getState().sheetOrder[0]!;
  [
    ["Region", "Product", "Sales"],
    ["North", "Apples", "10"],
    ["North", "Oranges", "20"],
    ["South", "Apples", "30"],
    ["South", "Oranges", "40"],
  ].forEach((row, rowIndex) => row.forEach((value, colIndex) => {
    engine.setCellInput(sheetId, rowIndex, colIndex, value);
  }));
  engine.addPivotSource(createPivotRangeSource({
    id: sourceId,
    sheetId,
    range: {
      start: { row: 0, col: 0 },
      end: { row: 4, col: 2 },
    },
  }));
  const created = engine.createPivotTable({
    name: "Sales Pivot",
    sourceId,
    sheetId,
    anchor: { row: 8, col: 0 },
    definition: {
      rowFieldIds: [regionFieldId, productFieldId],
      columnFieldIds: [],
      filters,
      measures: [{
        id: "sales-sum",
        sourceFieldId: salesFieldId,
        caption: "Sum of Sales",
        summarizeBy: "sum",
      }],
    },
  });
  if (!created.ok) throw new Error(created.error.message);
  return { engine, sheetId, pivotTableId: created.pivotTable.id };
}

function cellPosition(
  fixture: ReturnType<typeof createFixture>,
  predicate: (cell: PivotTabularLayoutCell) => boolean,
): { row: number; col: number } {
  const state = fixture.engine.getPivotTableResultState(fixture.pivotTableId);
  const cell = state?.layout?.cells.find(predicate);
  const anchor = state?.region?.anchor;
  if (!cell || !anchor) throw new Error("Expected a matching PivotTable cell.");
  return {
    row: anchor.row + cell.offset.row,
    col: anchor.col + cell.offset.col,
  };
}

function approximate(value: CellValue): number | CellValue {
  return isNumericValue(value) ? numericToApproxNumber(value) : value;
}

describe("PivotTable Show Details lineage", () => {
  it("returns the exact source records for detail and grand-total cells", () => {
    const fixture = createFixture();
    const detailCell = cellPosition(fixture, (cell) => (
      cell.role === "value"
      && cell.coordinates?.row[0]?.value === "North"
      && cell.coordinates.row[1]?.value === "Apples"
    ));
    const detail = fixture.engine.getPivotTableDetailsAtCell(
      fixture.sheetId,
      detailCell.row,
      detailCell.col,
    );
    expect(fixture.engine.canShowPivotTableDetailsAtCell(
      fixture.sheetId,
      detailCell.row,
      detailCell.col,
    )).toBe(true);
    expect(detail).toMatchObject({
      ok: true,
      fields: [
        { name: "Region", kind: "text" },
        { name: "Product", kind: "text" },
        { name: "Sales", kind: "number" },
      ],
      records: [{ sourceRow: 1 }],
    });
    if (!detail.ok) throw new Error(detail.error.message);
    expect(detail.records[0]?.values.map(approximate))
      .toEqual(["North", "Apples", 10]);

    const totalCell = cellPosition(fixture, (cell) => cell.role === "grandTotal");
    expect(fixture.engine.canShowPivotTableDetailsAtCell(
      fixture.sheetId,
      totalCell.row,
      totalCell.col,
    )).toBe(true);
    const total = fixture.engine.getPivotTableDetailsAtCell(
      fixture.sheetId,
      totalCell.row,
      totalCell.col,
    );
    expect(total.ok && total.records.map((record) => record.sourceRow))
      .toEqual([1, 2, 3, 4]);
  });

  it("limits grand-total details to members retained by value filters", () => {
    const fixture = createFixture([{
      id: "regions-over-fifty",
      kind: "value",
      fieldId: regionFieldId,
      measureId: "sales-sum",
      operator: "greaterThan",
      value: numberBackend.fromNumber(50),
    }]);
    const totalCell = cellPosition(fixture, (cell) => cell.role === "grandTotal");
    const total = fixture.engine.getPivotTableDetailsAtCell(
      fixture.sheetId,
      totalCell.row,
      totalCell.col,
    );
    expect(total.ok && total.records.map((record) => record.sourceRow))
      .toEqual([3, 4]);
  });

  it("matches grouped semantic members while returning original source rows", () => {
    const fixture = createFixture();
    const pivotTable = fixture.engine.getPivotTable(fixture.pivotTableId)!;
    const updated = fixture.engine.updatePivotTableDefinition(
      fixture.pivotTableId,
      {
        ...pivotTable.definition,
        manualGroupings: [{
          fieldId: regionFieldId,
          fieldName: "Region Groups",
          groups: [{
            id: "all-regions",
            name: "All Regions",
            items: ["North", "South"],
          }],
        }],
      },
    );
    if (!updated.ok) throw new Error(updated.error.message);

    const apples = cellPosition(fixture, (cell) => (
      cell.role === "value"
      && cell.coordinates?.row[0]?.displayValue === "All Regions"
      && cell.coordinates.row[1]?.value === "Apples"
    ));
    const details = fixture.engine.getPivotTableDetailsAtCell(
      fixture.sheetId,
      apples.row,
      apples.col,
    );
    expect(details.ok && details.records.map((record) => record.sourceRow))
      .toEqual([1, 3]);
    if (!details.ok) throw new Error(details.error.message);
    expect(details.records.map((record) => record.values[0]))
      .toEqual(["North", "South"]);
  });

  it("uses the source snapshot consumed by the displayed result until refresh", () => {
    const fixture = createFixture();
    const totalCell = cellPosition(fixture, (cell) => cell.role === "grandTotal");

    fixture.engine.setCellInput(fixture.sheetId, 1, 2, "99");
    const beforeRefresh = fixture.engine.getPivotTableDetailsAtCell(
      fixture.sheetId,
      totalCell.row,
      totalCell.col,
    );
    if (!beforeRefresh.ok) throw new Error(beforeRefresh.error.message);
    expect(approximate(beforeRefresh.records[0]!.values[2]!)).toBe(10);

    const refreshed = fixture.engine.refreshPivotTable(fixture.pivotTableId);
    if (!refreshed.ok) throw new Error(refreshed.error.message);
    const afterRefresh = fixture.engine.getPivotTableDetailsAtCell(
      fixture.sheetId,
      totalCell.row,
      totalCell.col,
    );
    if (!afterRefresh.ok) throw new Error(afterRefresh.error.message);
    expect(approximate(afterRefresh.records[0]!.values[2]!)).toBe(99);
  });

  it("rejects PivotTable headers", () => {
    const fixture = createFixture();
    const header = cellPosition(fixture, (cell) => cell.role === "rowFieldHeader");
    expect(fixture.engine.getPivotTableDetailsAtCell(
      fixture.sheetId,
      header.row,
      header.col,
    )).toMatchObject({ ok: false, error: { code: "notValueCell" } });
    expect(fixture.engine.canShowPivotTableDetailsAtCell(
      fixture.sheetId,
      header.row,
      header.col,
    )).toBe(false);
  });

  it("returns original rows from table-backed local sources", () => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 20, cols: 8 });
    const sourceSheetId = engine.getState().sheetOrder[0]!;
    const destinationSheetId = engine.addSheet();
    [["Region", "Sales"], ["East", "10"], ["West", "20"]]
      .forEach((row, rowIndex) => row.forEach((value, colIndex) => {
        engine.setCellInput(sourceSheetId, rowIndex, colIndex, value);
      }));
    const table = engine.createTable({
      sheetId: sourceSheetId,
      start: { row: 0, col: 0 },
      end: { row: 2, col: 1 },
      name: "LocalSales",
      hasHeaders: true,
    });
    if (!table) throw new Error("Expected a source table.");
    engine.addPivotSource(createPivotTableSource({
      id: "table-drill-source",
      tableId: table.id,
    }));
    const created = engine.createPivotTable({
      sourceId: "table-drill-source",
      sheetId: destinationSheetId,
      anchor: { row: 0, col: 0 },
      definition: {
        rowFieldIds: [table.columns[0]!.id],
        columnFieldIds: [],
        filters: [],
        measures: [{
          id: "table-sales",
          sourceFieldId: table.columns[1]!.id,
          caption: "Sum of Sales",
          summarizeBy: "sum",
        }],
      },
    });
    if (!created.ok) throw new Error(created.error.message);
    const fixture = {
      engine,
      sheetId: destinationSheetId,
      pivotTableId: created.pivotTable.id,
    };
    const totalCell = cellPosition(fixture, (cell) => cell.role === "grandTotal");
    const details = engine.getPivotTableDetailsAtCell(
      destinationSheetId,
      totalCell.row,
      totalCell.col,
    );
    expect(details).toMatchObject({
      ok: true,
      fields: [{ name: "Region" }, { name: "Sales" }],
      records: [{ sourceRow: 1 }, { sourceRow: 2 }],
    });
  });
});

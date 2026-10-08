import {describe, expect, it} from "vitest";
import {numberBackend} from "@msheet/core/numeric";
import {ErrorType, SpreadsheetError} from "@msheet/core/errors";
import {
  canResolvePivotDrillThrough, resolvePivotDrillThrough, computePivotResult,
  computePivotTabularLayout, preparePivotComputationInput,
  type PivotDefinition, type PivotTabularLayoutCell, type PivotTableSourceSnapshot,
} from "../index";
import {createPivotAllocationTracker, PivotAllocationLimitError} from "../allocation";

const options = {numericBackend: numberBackend, locale: "en-US"};
function fixture(overrides: Partial<PivotDefinition> = {}) {
  const snapshot: PivotTableSourceSnapshot = {
    sheetId: "source",
    fields: [
      {id: "region", name: "Region", kind: "text", sourceColumn: 0},
      {id: "product", name: "Product", kind: "text", sourceColumn: 1},
      {id: "sales", name: "Sales", kind: "number", sourceColumn: 2},
    ],
    records: [
      {region: "North", product: "Apples", sales: numberBackend.fromNumber(10)},
      {region: "North", product: "Oranges", sales: numberBackend.fromNumber(20)},
      {region: "South", product: "Apples", sales: numberBackend.fromNumber(30)},
      {region: "South", product: "Oranges", sales: numberBackend.fromNumber(40)},
    ],
    sourceRows: [1, 2, 3, 4],
  };
  const definition: PivotDefinition = {
    rowFieldIds: ["region", "product"], columnFieldIds: [], filters: [],
    subtotals: [{fieldId: "region", mode: "automatic"}],
    measures: [{id: "sum", sourceFieldId: "sales", caption: "Total", summarizeBy: "sum"}],
    ...overrides,
  };
  const input = {...snapshot, definition, ...options};
  const result = computePivotResult(input);
  const prepared = preparePivotComputationInput(input);
  const layout = computePivotTabularLayout({...prepared, result});
  const report = {id: "report", name: "Sales", definition};
  const cell = (predicate: (cell: PivotTabularLayoutCell) => boolean) => {
    const found = layout.cells.find(predicate);
    if (!found) throw new Error("Missing fixture cell");
    return found;
  };
  const details = (selected: PivotTabularLayoutCell) => resolvePivotDrillThrough(report, {result}, snapshot, selected, options);
  return {snapshot, report, result, cell, details};
}

describe("published pivot row lineage", () => {
  it("extracts detail, subtotal, and grand total rows with original field order", () => {
    const f = fixture();
    const detail = f.cell(cell => cell.role === "value" && cell.coordinates?.row[0]?.value === "North"
      && cell.coordinates.row[1]?.value === "Apples");
    expect(canResolvePivotDrillThrough({result: f.result}, f.snapshot, detail, numberBackend)).toBe(true);
    expect(f.details(detail)).toMatchObject({ok: true, measureId: "sum", records: [
      {sourceRow: 1, values: ["North", "Apples", numberBackend.fromNumber(10)]},
    ], fields: [{name: "Region"}, {name: "Product"}, {name: "Sales"}]});
    const total = f.details(f.cell(cell => cell.role === "grandTotal"));
    expect(total.ok && total.records.map(record => record.sourceRow)).toEqual([1, 2, 3, 4]);
    const subtotal = f.details(f.cell(cell => cell.role === "rowSubtotal" && cell.coordinates?.row[0]?.value === "North"));
    expect(subtotal.ok && subtotal.records.map(record => record.sourceRow)).toEqual([1, 2]);
  });

  it("limits totals to members retained by value filters", () => {
    const f = fixture({filters: [{id: "over-fifty", kind: "value", fieldId: "region", measureId: "sum",
      operator: "greaterThan", value: numberBackend.fromNumber(50)}]});
    const result = f.details(f.cell(cell => cell.role === "grandTotal"));
    expect(result.ok && result.records.map(record => record.sourceRow)).toEqual([3, 4]);
  });

  it("matches grouped members but returns ungrouped source values", () => {
    const f = fixture({manualGroupings: [{fieldId: "region", fieldName: "Groups", groups: [
      {id: "all", name: "All Regions", items: ["North", "South"]},
    ]}]});
    const result = f.details(f.cell(cell => cell.role === "value" && cell.coordinates?.row[0]?.displayValue === "All Regions"
      && cell.coordinates.row[1]?.value === "Apples"));
    expect(result.ok && result.records.map(record => [record.sourceRow, record.values[0]])).toEqual([[1, "North"], [3, "South"]]);
  });

  it("rejects headers, error values, and missing retained lineage", () => {
    const f = fixture(), total = f.cell(cell => cell.role === "grandTotal");
    const header = f.cell(cell => cell.role === "rowFieldHeader");
    expect(canResolvePivotDrillThrough({result: f.result}, f.snapshot, header, numberBackend)).toBe(false);
    expect(f.details(header)).toMatchObject({ok: false, error: {code: "notValueCell"}});
    expect(f.details({...total, value: new SpreadsheetError(ErrorType.VALUE)})).toMatchObject({ok: false, error: {code: "emptyValue"}});
    expect(resolvePivotDrillThrough(f.report, undefined, f.snapshot, total, options)).toMatchObject({ok: false, error: {code: "missingResult"}});
    expect(resolvePivotDrillThrough(f.report, {result: f.result}, undefined, total, options)).toMatchObject({ok: false, error: {code: "missingSourceSnapshot"}});
    expect(resolvePivotDrillThrough(f.report, {result: f.result}, {...f.snapshot, sourceRows: [1]}, total, options)).toMatchObject({ok: false, error: {code: "staleResult"}});
  });

  it("fails closed when contributing rows no longer match the result", () => {
    const f = fixture(), total = f.cell(cell => cell.role === "grandTotal");
    const snapshot = {...f.snapshot, records: f.snapshot.records.slice(1), sourceRows: f.snapshot.sourceRows.slice(1)};
    expect(resolvePivotDrillThrough(f.report, {result: f.result}, snapshot, total, options)).toMatchObject({ok: false, error: {code: "staleResult"}});
  });

  it("accounts for preparation and output allocations before returning an extract", () => {
    const f = fixture(), total = f.cell(cell => cell.role === "grandTotal");
    const tracker = createPivotAllocationTracker();
    const result = resolvePivotDrillThrough(f.report, {result: f.result}, f.snapshot, total, {...options, allocation: tracker.allocation});
    expect(result.ok).toBe(true);
    expect(tracker.used).toBeGreaterThan(f.snapshot.records.length * f.snapshot.fields.length);
    expect(() => resolvePivotDrillThrough(f.report, {result: f.result}, f.snapshot, total,
      {...options, allocation: createPivotAllocationTracker(tracker.used - 1).allocation})).toThrow(PivotAllocationLimitError);
    expect(f.details(total)).toEqual(result);
  });
});

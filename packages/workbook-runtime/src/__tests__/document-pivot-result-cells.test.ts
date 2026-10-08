import { expect, it } from "vitest";
import { computePivotOutput } from "@msheet/pivot";
import { decodeDocumentPivotTree } from "../features/document-pivot-tree";
import { decodeDocumentPivotResultCells } from "../features/document-pivot-result-cells";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
function fixture() {
  const output = computePivotOutput({fields: [{id: "region", name: "Region"}, {id: "city", name: "City"}],
    records: [{region: "North", city: "A"}, {region: "North", city: "B"}, {region: "South", city: "C"}],
    definition: {rowFieldIds: ["region", "city"], columnFieldIds: [], filters: [], measures: [{id: "count", sourceFieldId: "city", caption: "Count", summarizeBy: "count"}]}});
  const rows = decodeDocumentPivotTree(JSON.parse(JSON.stringify(output.result.rowTree)), ["region", "city"], 3, budget());
  const cells = JSON.parse(JSON.stringify(output.result.cells));
  return {output, rows, cells, decode: (input: unknown) => decodeDocumentPivotResultCells(input, rows, [], ["count"], 3, budget())};
}

it("round-trips computed result cells and hierarchy aggregates with resolved member paths", () => {
  const {output, cells, decode} = fixture();
  expect(decode(cells)).toEqual(output.result.cells);
  expect(decode(JSON.parse(JSON.stringify(output.result.groupCells)))).toEqual(output.result.groupCells);
});

it("rejects missing measures, displaced paths, altered member values and invalid counts", () => {
  for (const mutate of [
    (cell: any) => {cell.coordinates.measureId = "missing";},
    (cell: any) => {cell.coordinates.row.reverse();},
    (cell: any) => {cell.coordinates.row[0].value = "Changed";},
    (cell: any) => {cell.coordinates.row[0].memberId = "missing";},
    (cell: any) => {cell.sourceRecordCount = 4;},
    (cell: any) => {cell.numericValueCount = cell.nonBlankValueCount + 1;},
    (cell: any) => {cell.role = "unknown";},
  ]) {
    const {cells, decode} = fixture();
    const cell = cells.find((cell: any) => cell.coordinates.row.length === 2);
    mutate(cell); expect(() => decode(cells)).toThrow(TypeError);
  }
});

it("owns references and rejects duplicate cells and resource exhaustion", () => {
  const {cells, decode, rows} = fixture(), decoded = decode(cells);
  cells[0].coordinates.row[0].displayValue = "Changed";
  expect(decoded[0].coordinates.row[0].displayValue).not.toBe("Changed");
  expect(Object.isFrozen(decoded[0].coordinates.row)).toBe(true);
  const fresh = fixture().cells;
  expect(() => decode([fresh[0], fresh[0]])).toThrow("Duplicate");
  expect(() => decodeDocumentPivotResultCells(fresh, rows, [], ["count"], 3, budget({maxDependencyEdges: 1}))).toThrow("maxDependencyEdges");
});

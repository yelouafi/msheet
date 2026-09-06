import { expect, it, vi } from "vitest";
import { computePivotOutput, computePivotTabularLayout } from "@msheet/pivot";
import { storeDomainData } from "../model/domain-data";
import { decodeDocumentPivotLayout } from "../features/document-pivot-layout";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
function layout(reportLayout: "compact" | "outline" | "tabular" = "tabular") {
  const output = computePivotOutput({fields: [{id: "region", name: "Region"}, {id: "city", name: "City"}],
    records: [{region: "North", city: "A"}, {region: "North", city: "B"}, {region: "South", city: "C"}],
    definition: {rowFieldIds: ["region", "city"], columnFieldIds: [], filters: [], reportLayout,
      subtotals: [{fieldId: "region", mode: "automatic"}], measures: [{id: "count", sourceFieldId: "city", caption: "Count", summarizeBy: "count"}]}});
  return storeDomainData(computePivotTabularLayout(output));
}

it("validates derived layouts in all report modes and retains only owned output", () => {
  for (const mode of ["compact", "outline", "tabular"] as const) {
    const expected = layout(mode), input = JSON.parse(JSON.stringify(expected));
    const decoded = decodeDocumentPivotLayout(input, expected, budget());
    expect(decoded).toBe(expected);
    input.cells[0].value = "Changed";
    expect(decoded.cells[0].value).not.toBe("Changed");
  }
});

it("rejects tampered dimensions, roles, coordinates, values and expansion metadata", () => {
  const expected = layout("compact");
  for (const mutation of [
    (input: any) => {input.width++;}, (input: any) => {input.headerRowCount++;},
    (input: any) => {input.cells[0].offset.row++;}, (input: any) => {input.cells[0].role = "value";},
    (input: any) => {input.cells[0].value = "Changed";},
    (input: any) => {input.cells.find((cell: any) => cell.hasChildren).isCollapsed = true;},
    (input: any) => {input.cells.pop();},
  ]) {
    const input = JSON.parse(JSON.stringify(expected)); mutation(input);
    expect(() => decodeDocumentPivotLayout(input, expected, budget())).toThrow(TypeError);
  }
});

it("rejects hidden fields, getters and sparse arrays without invoking caller code", () => {
  const expected = layout(), getter = vi.fn(() => 0), input = JSON.parse(JSON.stringify(expected));
  Object.defineProperty(input.cells[0], "value", {get: getter});
  expect(() => decodeDocumentPivotLayout(input, expected, budget())).toThrow(TypeError); expect(getter).not.toHaveBeenCalled();
  const extra = JSON.parse(JSON.stringify(expected)); extra.cells[0].unknown = undefined;
  expect(() => decodeDocumentPivotLayout(extra, expected, budget())).toThrow(TypeError);
  const sparse = JSON.parse(JSON.stringify(expected)); delete sparse.cells[0];
  expect(() => decodeDocumentPivotLayout(sparse, expected, budget())).toThrow(TypeError);
});

it("enforces shared comparison/allocation budgets without poisoning derived output", () => {
  const expected = layout(), input = JSON.parse(JSON.stringify(expected));
  for (const options of [{maxMaterializedCells: 1}, {maxCellReads: 1}]) {
    expect(() => decodeDocumentPivotLayout(input, expected, budget(options))).toThrow("Calculation limit");
  }
  expect(decodeDocumentPivotLayout(input, expected, budget())).toBe(expected);
});

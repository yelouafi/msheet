import { expect, it } from "vitest";
import { ErrorType, SpreadsheetError } from "@msheet/core/errors";
import { numberBackend } from "@msheet/core/numeric";
import { normalizePivotDefinition, type ResolvedPivotSource } from "@msheet/pivot";
import { preparePivotCalculation } from "../features/pivot-calculation";
import { preparePivotRemoval } from "../features/pivot-removal";
import { ownData } from "../internal/owned-data";
import { storeDomainData } from "../model/domain-data";
import type { AuthoredPivot } from "../model/workbook";

function fixture() {
  const error = new SpreadsheetError(ErrorType.NA, "Unknown region");
  const source: ResolvedPivotSource = {
    source: {id: "source", kind: "range", revision: 1, sheetId: "data", range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["region", "sales"]},
    sheetId: "data", fields: [{id: "region", name: "Region", kind: "mixed", sourceColumn: 0}, {id: "sales", name: "Sales", kind: "number", sourceColumn: 1}],
    records: [{region: error, sales: numberBackend.fromNumber(3)}, {region: "West", sales: numberBackend.fromNumber(7)}],
    sourceRows: [1, 2], headerRow: 0, dataRange: {start: {row: 1, col: 0}, end: {row: 2, col: 1}},
  };
  const definition = normalizePivotDefinition({
    rowFieldIds: ["region"], columnFieldIds: [],
    filters: [{id: "selection", kind: "slicerItems", slicerId: "slicer", fieldId: "region", mode: "include", items: [error]}],
    measures: [{id: "total", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}],
  });
  return {source: storeDomainData(source), definition: storeDomainData(definition), locale: "en-US"};
}

it("derives sealed Pivot results and layouts from captured source values, including errors", () => {
  const input = fixture();
  const output = preparePivotCalculation(input);
  expect(output.result.includedRecordCount).toBe(1);
  expect(output.result.rowTree[0].value).toEqual({kind: "error", type: ErrorType.NA, message: "Unknown region"});
  expect(output.result.cells.some(cell => cell.value && typeof cell.value === "object" && cell.value.kind === "number" && cell.value.value === 3)).toBe(true);
  expect(output.layout.cells.some(cell => cell.value && typeof cell.value === "object" && cell.value.kind === "error")).toBe(true);
  expect(Object.isFrozen(output.result.rowTree[0].value)).toBe(true);
  expect(Object.isFrozen(output.layout.cells)).toBe(true);
  expect(output.sourceSnapshot).toBe(input.source);
  expect(preparePivotCalculation(input)).toEqual(output);
});

it("fulfills a removed slicer's calculation obligation without changing the previous result", () => {
  const input = fixture();
  const previous = preparePivotCalculation(input);
  const pivot = ownData<AuthoredPivot>({id: "pivot", name: "Pivot", sourceId: "source", sheetId: "report", anchor: {row: 0, col: 0}, definition: input.definition});
  const removal = preparePivotRemoval({pivot}, [], ["slicer"]);
  expect(removal.refreshPivotIds).toEqual(["pivot"]);
  const next = preparePivotCalculation({...input, definition: removal.pivots.pivot.definition});
  expect(next.result.includedRecordCount).toBe(2);
  expect(next.result.rowTree).toHaveLength(2);
  expect(next.layout.height).toBeGreaterThan(previous.layout.height);
  expect(previous.result.includedRecordCount).toBe(1);
  expect(input.definition.filters).toHaveLength(1);
});

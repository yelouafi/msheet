import {expect, it} from "vitest";
import {numberBackend} from "@msheet/core/numeric";
import {createPivotCellValueKey, formatPivotMemberValue, createPivotRangeSource, resolvePivotSource, computePivotResult} from "../index";
it("retains canonical numeric pivot identities, labels and source headers", () => {
 const large = numberBackend.fromNumber(1E20), small = numberBackend.fromNumber(1E-7);
 expect(createPivotCellValueKey(large, numberBackend)).toBe("number:1e20");
 expect(createPivotCellValueKey(small, numberBackend)).toBe("number:1e-7");
 expect(formatPivotMemberValue(large, numberBackend, undefined)).toBe("1e20");
 expect(formatPivotMemberValue(small, numberBackend, undefined)).toBe("1e-7");
 const source = createPivotRangeSource({id: "s", sheetId: "sheet", range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, fieldIds: ["large", "small"]});
 const result = resolvePivotSource(source, {grid: {rows: 10, cols: 10}, hasSheet: () => true, getTable: () => undefined,
  getCellData: (_id, row, col) => ({input: "", value: row === 0 ? col === 0 ? large : small : numberBackend.fromNumber(1)})});
 expect(result.fields).toHaveLength(2);
 expect(result.fields.map(field => field.name)).toEqual(["1e20", "1e-7"]);
 expect(result.records).toEqual([{large: {kind: "number", value: 1}, small: {kind: "number", value: 1}}]);
});

it("keeps numeric grouping labels canonical through the pivot pipeline", () => {
 const result = computePivotResult({fields: [{id: "n", name: "Number", kind: "number"}],
  records: [{n: numberBackend.fromNumber(-1)}, {n: numberBackend.fromNumber(0)}, {n: numberBackend.fromNumber(2E20)}],
  definition: {rowFieldIds: ["n"], columnFieldIds: [], filters: [],
   measures: [{id: "count", sourceFieldId: "n", caption: "Count", summarizeBy: "count"}],
   numericGroupings: [{fieldId: "n", start: numberBackend.fromNumber(0), end: numberBackend.fromNumber(1E20), step: numberBackend.fromNumber(1E20)}]}});
 expect(result.sourceRecordCount).toBe(3);
 expect(result.includedRecordCount).toBe(3);
 expect(result.rowTree).toHaveLength(3);
 expect(result.rowTree.map(member => member.value)).toEqual(["<0", "0–1e20", ">1e20"]);
 expect(result.cells.map(cell => cell.value)).toEqual([
  {kind: "number", value: 1}, {kind: "number", value: 1}, {kind: "number", value: 1}, {kind: "number", value: 3},
 ]);
});

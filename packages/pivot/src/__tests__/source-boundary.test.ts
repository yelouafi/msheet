import { expect, it } from "vitest";
import { createPivotRangeSource, resolvePivotSource } from "../index";

it("rejects noninteger and unsafe source coordinates before reading cells", () => {
  for (const row of [NaN, Infinity, -1, 0.5, Number.MAX_SAFE_INTEGER]) {
    const input = {id: "source", sheetId: "sheet", range: {start: {row, col: 0}, end: {row, col: 0}}, fieldIds: ["field"]};
    expect(() => createPivotRangeSource(input)).toThrow("safe integer");
    let reads = 0;
    expect(() => resolvePivotSource({...input, kind: "range", revision: 1}, {
      grid: {rows: 10, cols: 10}, hasSheet: () => true, getTable: () => undefined,
      getCellData: () => {reads++; return undefined;},
    })).toThrow("outside the workbook grid");
    expect(reads).toBe(0);
  }
});

it("materializes special field IDs as own record values", () => {
  const source = createPivotRangeSource({id: "source", sheetId: "sheet", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["__proto__"]});
  const result = resolvePivotSource(source, {grid: {rows: 10, cols: 10}, hasSheet: () => true, getTable: () => undefined,
    getCellData: (_id, row) => ({input: row === 0 ? "Header" : "Value", value: row === 0 ? "Header" : "Value"})});
  expect(Object.hasOwn(result.records[0], "__proto__")).toBe(true);
  expect(result.records[0].__proto__).toBe("Value");
  expect(Object.getPrototypeOf(result.records[0])).toBeNull();
});

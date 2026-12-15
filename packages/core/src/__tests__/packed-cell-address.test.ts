import {expect, it} from "vitest";
import {packCellKey, cellKeyRow, cellKeyCol, packWorkbookCellKey, workbookCellKeySheet, workbookCellKeyCell, type CellKey, type WorkbookCellKey} from "../cell-address";

it("packs literal cell and worksheet boundaries without 32-bit truncation", () => {
  expect(packCellKey(0, 0)).toBe(0);
  expect(packCellKey(0, 1)).toBe(1);
  expect(packCellKey(1, 0)).toBe(16384);
  expect(packCellKey(262144, 0)).toBe(4294967296);
  expect(packCellKey(1048575, 16383)).toBe(17179869183);
  expect(packWorkbookCellKey(1, 0, 0)).toBe(17179869184);
  expect(packWorkbookCellKey(524287, 1048575, 16383)).toBe(9007199254740991);
  expect(workbookCellKeySheet(9007199254740991 as WorkbookCellKey)).toBe(524287);
  const cell = workbookCellKeyCell(9007199254740991 as WorkbookCellKey);
  expect(cell).toBe(17179869183); expect(cellKeyRow(cell)).toBe(1048575); expect(cellKeyCol(cell)).toBe(16383);
  for (const row of [0, 7, 262144, 1048575]) for (const col of [0, 1, 16383]) {
    const key = packCellKey(row, col); expect(cellKeyRow(key)).toBe(row); expect(cellKeyCol(key)).toBe(col);
  }
});

it("rejects noninteger and overflowing keys and coordinates before collision", () => {
  for (const value of [-1, 0.5, NaN, Infinity, -Infinity, Number.MAX_SAFE_INTEGER + 1]) {
    expect(() => packCellKey(value, 0)).toThrow(); expect(() => packCellKey(0, value)).toThrow();
    expect(() => packWorkbookCellKey(value, 0, 0)).toThrow();
    expect(() => cellKeyRow(value as CellKey)).toThrow(); expect(() => workbookCellKeySheet(value as WorkbookCellKey)).toThrow();
  }
  expect(() => packCellKey(1048576, 0)).toThrow(); expect(() => packCellKey(0, 16384)).toThrow();
  expect(() => cellKeyCol(17179869184 as CellKey)).toThrow(); expect(() => packWorkbookCellKey(524288, 0, 0)).toThrow();
});

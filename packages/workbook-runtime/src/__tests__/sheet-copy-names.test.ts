import { expect, it } from "vitest";
import { prepareSheetCopyNames, type SheetCopyNameCatalog } from "../features/sheet-copy-names";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

const budget = () => createCalculationBudget(resolveCalculationLimits());
const catalog = (): SheetCopyNameCatalog => ({sheets: [{id: "s", name: "Data"}],
  tables: [{id: "t", name: "Sales"}, {id: "t2", name: "Sales_2"}], pivots: [{id: "p", name: "Summary", sheetId: "s"}], objects: []});

it("allocates unique copied object names even when valid original objects share a name", () => {
  const copied = {...catalog(), objects: [{id: "chart", name: "Sales"}, {id: "image", name: "Sales"}]};
  const occupied = {...copied, objects: [...copied.objects, {id: "slicer", name: "sales (2)"}]};
  expect(prepareSheetCopyNames(copied, occupied, [], budget()).objects).toEqual({chart: "Sales (3)", image: "Sales (4)"});
});

it("reserves source names, defined names and earlier copies without mutating catalogs", () => {
  const copied = catalog();
  const occupied = {...copied, sheets: [...copied.sheets, {id: "s2", name: "data (2)"}],
    pivots: [...copied.pivots, {id: "p2", name: "SUMMARY_2", sheetId: "s"}]};
  const before = JSON.stringify(occupied);
  const result = prepareSheetCopyNames(copied, occupied, ["sales_3", "Sales_2_2"], budget());
  expect(result).toEqual({sheets: {s: "Data (3)"}, tables: {t: "Sales_4", t2: "Sales_2_3"}, pivots: {p: "Summary"}, objects: {}});
  expect(Object.isFrozen(result.tables)).toBe(true);
  expect(JSON.stringify(occupied)).toBe(before);
  expect(prepareSheetCopyNames(copied, occupied, ["sales_3", "Sales_2_2"], budget())).toEqual(result);
  expect(prepareSheetCopyNames(copied, occupied, [], budget(), ["DATA (3)"]).sheets.s).toBe("Data (4)");
});

it("clips maximum-length names and handles collisions between clipped stems", () => {
  const copied: SheetCopyNameCatalog = {sheets: [{id: "s", name: "a".repeat(26) + "😀xyz"}],
    tables: [{id: "t", name: "T".repeat(255)}, {id: "t2", name: "T".repeat(254) + "X"}], pivots: [], objects: []};
  const result = prepareSheetCopyNames(copied, copied, [], budget());
  expect(result.sheets.s).toBe("a".repeat(26) + " (2)");
  expect(result.tables.t).toBe("T".repeat(253) + "_2");
  expect(result.tables.t2).toBe("T".repeat(253) + "_3");
});

it("rejects missing or duplicate owners and bounds a dense suffix search", () => {
  const copied = catalog();
  expect(() => prepareSheetCopyNames({...copied, sheets: [{id: "missing", name: "Data"}]}, copied, [], budget())).toThrow("copied");
  expect(() => prepareSheetCopyNames({...copied, tables: [...copied.tables, copied.tables[0]!] }, copied, [], budget())).toThrow("copied");
  const occupied = {...copied, sheets: [...copied.sheets, ...Array.from({length: 100}, (_, index) => ({id: `s${index}`, name: `Data (${index + 2})`}))]};
  const before = JSON.stringify(occupied);
  expect(() => prepareSheetCopyNames(copied, occupied, [],
    createCalculationBudget(resolveCalculationLimits({maxExpressionSteps: 1800})))).toThrow("maxExpressionSteps");
  expect(JSON.stringify(occupied)).toBe(before);
});

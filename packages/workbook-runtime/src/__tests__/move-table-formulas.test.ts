import {expect, it} from "vitest";
import {moveTableFormulas} from "../features/move-table-formulas";
import {CellEditor, readStoredCell} from "../internal/cell-store";
import {ownData} from "../internal/owned-data";
import type {AuthoredCell, AuthoredTable} from "../model/workbook";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
const host = {id: "h", name: "Host"};
const move = {sourceSheetName: "Source", targetSheetName: "Target", sourceStart: {row: 0, col: 0}, sourceEnd: {row: 0, col: 0}, targetStart: {row: 5, col: 2}};
const table = (): AuthoredTable => ({id: "table", name: "Sales", sheetId: "h", hasHeaders: true, showTotals: true,
  range: {start: {row: 0, col: 3}, end: {row: 3, col: 3}}, columns: [{id: "amount", name: "Amount", index: 0,
    calculatedFormula: "=Source!A1+1", total: {function: "none", customFormula: "=Source!$A$1+10"},
    totalOverride: {kind: "formula", formula: "=Source!A1+100"}}]});
function cells(first = "=Target!C6+1", second = "=Source!A2+1") {
  const editor = new CellEditor<AuthoredCell>(null);
  editor.set(1, 3, {content: {kind: "formula", formula: first}, note: {author: "Author", text: "Keep"}});
  editor.set(2, 3, {content: {kind: "formula", formula: second}});
  return editor.finish().cells;
}

it("rewrites definitions and totals and marks unchanged cells that diverge from the new template", () => {
  const original = ownData(table()), finalCells = cells(), next = moveTableFormulas(original, host, move, finalCells, budget());
  expect(next.columns[0]).toMatchObject({calculatedFormula: "=Target!C6+1", calculatedFormulaOverrides: {2: true},
    total: {function: "none", customFormula: "=Target!$C$6+10"}, totalOverride: {kind: "formula", formula: "=Target!C6+100"}});
  expect(next.range).toBe(original.range); expect(next.name).toBe("Sales");
  expect(readStoredCell(finalCells, 2, 3)).toMatchObject({present: true, value: {content: {formula: "=Source!A2+1"}}});
  expect(readStoredCell(finalCells, 1, 3)).toMatchObject({present: true, value: {note: {author: "Author", text: "Keep"}}});
  expect(original.columns[0].calculatedFormulaOverrides).toBeUndefined();
});

it("removes obsolete overrides and retains blanks as authoritative overrides", () => {
  const original = ownData<AuthoredTable>({...table(), columns: [{...table().columns[0], calculatedFormulaOverrides: {1: true, 2: true}}]});
  const matching = moveTableFormulas(original, host, move, cells("=Target!C6+1", "=Target!C7+1"), budget());
  expect(matching.columns[0].calculatedFormulaOverrides).toBeUndefined();
  const blank = new CellEditor<AuthoredCell>(cells());
  blank.set(1, 3, {content: {kind: "literal", value: null, input: ""}});
  expect(moveTableFormulas(original, host, move, blank.finish().cells, budget()).columns[0].calculatedFormulaOverrides).toEqual({1: true, 2: true});
});

it("keeps unrelated definitions and literal total overrides unchanged", () => {
  const original = ownData({...table(), columns: [{...table().columns[0], calculatedFormula: "=A1+1",
    total: {function: "sum" as const}, totalOverride: {kind: "literal" as const, value: {kind: "number" as const, value: 7}, input: "7"}}]});
  expect(moveTableFormulas(original, host, move, cells("=A1+1", "=A2+1"), budget())).toBe(original);
});

it("rejects partial references, wrong hosts and exhausted reconciliation without publishing changes", () => {
  const original = ownData(table()), finalCells = cells();
  const partial = ownData({...original, columns: [{...original.columns[0], total: {function: "none" as const, customFormula: "=SUM(Source!A1:A2)"}}]});
  expect(() => moveTableFormulas(partial, host, move, finalCells, budget())).toThrow(/partial/i);
  expect(() => moveTableFormulas(original, {...host, id: "wrong"}, move, finalCells, budget())).toThrow(/owner/);
  expect(() => moveTableFormulas(original, host, move, finalCells, budget({maxCellReads: 4}))).toThrow(/maxCellReads/);
  expect(original.columns[0].calculatedFormula).toBe("=Source!A1+1");
});

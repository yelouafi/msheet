import { expect, it } from "vitest";
import type { AuthoredCell, AuthoredTable } from "../model/workbook";
import { ownData } from "../internal/owned-data";
import { AxisSplice } from "../internal/axis-splice";
import { CellEditor, readStoredCell } from "../internal/cell-store";
import { prepareStructuralCellPositions } from "../features/structural-cell-positions";
import { prepareStructuralCellFormulas } from "../features/structural-cell-formulas";
import { prepareStructuralTable } from "../features/structural-table";
import { prepareStructuralTableFormulas } from "../features/structural-table-formulas";
import { prepareStructuralTableCells } from "../features/structural-table-cells";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const host = {id: "s", name: "Sheet1"};
const table = ownData<AuthoredTable>({id: "t", sheetId: "s", name: "T", hasHeaders: true,
  range: {start: {row: 0, col: 1}, end: {row: 8, col: 1}}, columns: [{id: "c", index: 0, name: "C", calculatedFormula: "=A6"}]});
function fixture() {
  const editor = new CellEditor<AuthoredCell>(null);
  for (let row = 1; row <= 8; row++) editor.set(row, 1, {content: {kind: "formula", formula: `=A${row + 5}`}, format: {bold: true}});
  return editor.finish().cells;
}
it("preserves structurally transformed instances across a reference discontinuity and fills only the inserted row", () => {
  const cells = fixture(), splice = new AxisSplice("insert", 30, 5, 1);
  const relocated = prepareStructuralCellPositions(cells, "row", splice, budget()).cells;
  const rewritten = prepareStructuralCellFormulas(relocated, host.name, host.name, "row", splice, budget()).cells;
  const geometry = prepareStructuralTable(table, "row", splice, [], budget()).table!;
  const formulas = prepareStructuralTableFormulas(table, geometry, host, host, "row", splice, budget());
  const result = prepareStructuralTableCells(formulas, rewritten, host.id, "row", splice, budget());
  expect(formulas.columns[0].calculatedFormula).toBe("=A7");
  expect(readStoredCell(result.cells, 6, 1)).toEqual(readStoredCell(rewritten, 6, 1));
  expect(readStoredCell(result.cells, 6, 1)).toMatchObject({value: {content: {formula: "=A11"}, format: {bold: true}}});
  expect(readStoredCell(result.cells, 5, 1)).toMatchObject({value: {content: {formula: "=A11"}}});
  expect(result.table.columns[0].calculatedFormulaOverrides).toEqual({6: true, 7: true, 8: true, 9: true});
  expect(result.changes).toHaveLength(1);
  expect(readStoredCell(cells, 5, 1)).toMatchObject({value: {content: {formula: "=A10"}}});
});
it("retains surviving blanks as overrides and retires stale override flags", () => {
  const editor = new CellEditor<AuthoredCell>(fixture()); editor.delete(3, 1);
  const source = editor.finish().cells;
  const stale = ownData({...table, columns: [{...table.columns[0], calculatedFormulaOverrides: {2: true as const, 20: true as const}}]});
  const result = prepareStructuralTableCells(stale, source, "other", "row", new AxisSplice("insert", 30, 3, 1), budget());
  expect(result.cells).toBe(source);
  expect(result.table.columns[0].calculatedFormulaOverrides).toEqual({3: true});
  expect(result.changes).toEqual([]);
});
it("rejects conflicting inserted content and resource exhaustion without changing the source", () => {
  const cells = fixture(), splice = new AxisSplice("insert", 30, 5, 1);
  expect(() => prepareStructuralTableCells(table, cells, host.id, "row", splice, budget())).not.toThrow();
  const editor = new CellEditor<AuthoredCell>(cells);
  editor.set(5, 1, {content: {kind: "literal", input: "x", value: "x"}});
  expect(() => prepareStructuralTableCells(table, editor.finish().cells, host.id, "row", splice, budget())).toThrow("authored content");
  expect(() => prepareStructuralTableCells(table, cells, "other", "row", splice,
    createCalculationBudget(resolveCalculationLimits({maxCellReads: 2})))).toThrow("limit");
  expect(readStoredCell(cells, 5, 1)).toMatchObject({value: {content: {formula: "=A10"}}});
});

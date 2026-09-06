import { expect, it } from "vitest";
import type { SpreadsheetTable } from "@msheet/core/types";
import { ownData } from "../internal/owned-data";
import { prepareTableRangeReferences } from "../features/table-range-references";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import { translateFormulaReferences } from "@msheet/formula-language";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { FORMULA_FUNCTION_PACK as aggregates } from "@msheet/formula-pack-aggregates";
import { prepareFormulaRewrite } from "../features/sheet-references";
import { prepareCalculatedState } from "../prepare-calculated-state";
import { createFormulaEnvironment } from "../formula-environment";
import { CellEditor, readStoredCell } from "../internal/cell-store";
import type { AuthoredCell } from "../model/workbook";
import { isCoordInBounds, normalizeBounds } from "@msheet/core/bounds";

const table = ownData<SpreadsheetTable>({id: "t", sheetId: "s", name: "Sales", hasHeaders: true, showTotals: true,
  range: {start: {row: 2, col: 1}, end: {row: 6, col: 3}},
  columns: [{id: "a", index: 0, name: "Amount"}, {id: "b", index: 1, name: "Tax"}, {id: "c", index: 2, name: "Result"}]});
const budget = () => createCalculationBudget(resolveCalculationLimits());

it("binds every table area with escaped sheet names and keeps current-row copy semantics", () => {
  const formula = "=SUM([Amount])+[@Tax]+SUM(Sales[#All])+SUM(Sales[#Headers])+Sales[[#Totals],[Result]]";
  const result = prepareTableRangeReferences(formula, table, "Data's Q1", {sheetId: "s", cell: {row: 4, col: 3}, includeImplicit: true}, budget());
  expect(result).toBe("=SUM('Data''s Q1'!$B$4:$B$6)+'Data''s Q1'!$C5+SUM('Data''s Q1'!$B$3:$D$7)+SUM('Data''s Q1'!$B$3:$D$3)+'Data''s Q1'!$D$7");
  expect(translateFormulaReferences(result, 1, 2)).toBe(result.replace("!$C5", "!$C6"));
});

it("converts explicit references across sheets without capturing unrelated implicit references or text", () => {
  expect(prepareTableRangeReferences("=SUM([Amount])", table, "Data", {includeImplicit: true}, budget())).toBe("=SUM(Data!$B$4:$B$6)");
  const input = '=SUM(sALES[[Amount]:[Tax]])+SUM([Amount])+SUM(Other[Amount])+N("Sales[Amount]")';
  expect(prepareTableRangeReferences(input, table, "Data", {sheetId: "other", includeImplicit: false}, budget()))
    .toBe('=SUM(Data!$B$4:$C$6)+SUM([Amount])+SUM(Other[Amount])+N("Sales[Amount]")');
  expect(prepareTableRangeReferences("=1+SUM(Other[Amount])", table, "Data", {includeImplicit: false}, budget())).toBe("=1+SUM(Other[Amount])");
});

it("preserves invalid reference errors and refuses to invent an anchor for contextual names", () => {
  expect(prepareTableRangeReferences("=Sales[Missing]+Sales[@Amount]", table, "Data", {cell: {row: 0, col: 0}, includeImplicit: false}, budget())).toBe("=#REF!+#REF!");
  expect(() => prepareTableRangeReferences("=Sales[@Amount]", table, "Data", {includeImplicit: false}, budget())).toThrow("anchor");
  const empty = ownData({...table, showTotals: false, range: {start: {row: 2, col: 1}, end: {row: 2, col: 3}}});
  expect(prepareTableRangeReferences("=SUM(Sales[Amount])+SUM(Sales[#Totals])", empty, "Data", {includeImplicit: false}, budget())).toBe("=SUM(#REF!)+SUM(#REF!)");
  expect(() => prepareTableRangeReferences("=Sales[Amount]+Sales[Tax]", table, "Data", {includeImplicit: false},
    createCalculationBudget(resolveCalculationLimits({maxDependencyEdges: 1})))).toThrow("limit");
});

it("retains values and live worksheet dependencies after the table owner is removed", async () => {
  const runtime = new WorkbookRuntime({formulaFunctionPacks: [aggregates]}, () => {});
  expect(await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 0, col: 1, input: "Product"},
      {row: 1, col: 0, input: "9"}, {row: 2, col: 0, input: "3"}, {row: 0, col: 4, input: "=SUM(Sales[Product])"}]},
    {kind: "table.create", sheetId: "sheet-1", name: "Sales", start: {row: 0, col: 0}, end: {row: 2, col: 1}},
    {kind: "table.setColumnFormula", tableId: "table-1", columnId: "column_2", formula: "=[@Amount]+SUM([Amount])", overridePolicy: "replace"},
  ]})).toMatchObject({status: "committed"});
  const before = runtime.read().state, source = before.document.tables["table-1"], sheet = before.document.sheets["sheet-1"];
  const rewritten = prepareFormulaRewrite({sheets: before.document.sheets, tables: {}, names: before.document.namedRanges,
    programs: before.calculation.programs, budget: budget(), rewrite: (formula, owner) => prepareTableRangeReferences(formula, source, sheet.name,
      {...owner, includeImplicit: owner.sheetId === sheet.id && owner.cell !== undefined && isCoordInBounds(normalizeBounds(source.range), owner.cell)}, budget())});
  const candidate = ownData({...before, document: {...before.document, tables: {}, sheets: rewritten.sheets, namedRanges: rewritten.names}});
  const registry = createFormulaEnvironment([aggregates]), limits = resolveCalculationLimits();
  const converted = prepareCalculatedState(candidate, rewritten.changes, registry, limits, new Date(0), budget(), true);
  expect(converted.status).toBe("prepared"); if (converted.status !== "prepared") return;
  for (const [row, col] of [[1, 1], [2, 1], [0, 4]])
    expect(readStoredCell(converted.state.calculation.cells[sheet.id], row, col)).toEqual(readStoredCell(before.calculation.cells[sheet.id], row, col));
  expect(readStoredCell(converted.state.calculation.cells[sheet.id], 0, 4)).toMatchObject({value: {value: {value: 36}}});
  const editor = new CellEditor<AuthoredCell>(converted.state.document.sheets[sheet.id].cells);
  editor.set(1, 0, {content: {kind: "literal", input: "10", value: {kind: "number", value: 10}}});
  const edit = editor.finish();
  const updated = ownData({...converted.state, document: {...converted.state.document, sheets: {...converted.state.document.sheets,
    [sheet.id]: {...converted.state.document.sheets[sheet.id], cells: edit.cells}}}});
  const recalculated = prepareCalculatedState(updated, {[sheet.id]: edit.changes}, registry, limits, new Date(0), budget(), true);
  expect(recalculated.status).toBe("prepared"); if (recalculated.status !== "prepared") return;
  expect(readStoredCell(recalculated.state.calculation.cells[sheet.id], 0, 4)).toMatchObject({value: {value: {value: 39}}});
  expect(readStoredCell(before.document.sheets[sheet.id].cells, 1, 1)).toMatchObject({value: {content: {formula: "=[@Amount]+SUM([Amount])"}}});
});

import { expect, it } from "vitest";
import type {AuthoredTable as SpreadsheetTable} from "../model/workbook";
import { prepareTableColumnFormula } from "../features/table-column-formula";
import { CellEditor, readStoredCell } from "../internal/cell-store";
import { ownData } from "../internal/owned-data";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import type { AuthoredCell, WorkbookState } from "../model/workbook";
import type { WorkbookCommand } from "../commands";
import { CommandCoordinator } from "../internal/command-coordinator";
import { createFormulaEnvironment } from "../formula-environment";
import { prepareWorkbookCommand } from "../prepare-command";
import { WorkbookRuntime } from "../WorkbookRuntime";

const budget = () => createCalculationBudget(resolveCalculationLimits());
const table: SpreadsheetTable = {id: "t", name: "T", sheetId: "sheet-1", hasHeaders: true, showTotals: true,
  range: {start: {row: 0, col: 0}, end: {row: 3, col: 0}}, columns: [{id: "c", name: "Value", index: 0}]};

it("preserves headers, totals, and blank exceptions while materializing only managed body rows", () => {
  const editor = new CellEditor<AuthoredCell>(null);
  for (const [row, input] of [[0, "Header"], [3, "Total"]] as const) editor.set(row, 0, {content: {kind: "literal", input, value: input}});
  const cells = editor.finish().cells;
  const current = ownData({...table, columns: [{...table.columns[0], calculatedFormulaOverrides: {2: true as const}}]});
  const result = prepareTableColumnFormula(current, cells, "c", "=B2+$D$1", "preserve", budget());
  expect(result.changes.map(change => [change.row, change.col])).toEqual([[1, 0]]);
  expect(readStoredCell(result.cells, 1, 0)).toMatchObject({value: {content: {formula: "=B2+$D$1"}}});
  expect(readStoredCell(result.cells, 2, 0)).toEqual({present: false});
  expect(readStoredCell(result.cells, 0, 0)).toEqual(readStoredCell(cells, 0, 0));
  expect(readStoredCell(result.cells, 3, 0)).toEqual(readStoredCell(cells, 3, 0));
  const replaced = prepareTableColumnFormula(result.table, result.cells, "c", "=B2+$D$1", "replace", budget());
  expect(replaced.changes.map(change => change.row)).toEqual([2]);
  expect(readStoredCell(replaced.cells, 2, 0)).toMatchObject({value: {content: {formula: "=B3+$D$1"}}});
});

it("stores empty-body definitions without touching headers or totals, and handles headerless first-row formulas", async () => {
  for (const hasHeaders of [true, false]) {
    const current = ownData({...table, hasHeaders, showTotals: !hasHeaders, range: {start: {row: 0, col: 0}, end: {row: 0, col: 0}}});
    const result = prepareTableColumnFormula(current, null, "c", "=B1", "replace", budget());
    expect(result.table.columns[0].calculatedFormula).toBe("=B1");
    expect(result.cells).toBeNull(); expect(result.changes).toEqual([]);
  }
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 1, input: "4"}, {row: 1, col: 1, input: "7"}]});
  await runtime.execute({kind: "table.create", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 1, col: 1}, hasHeaders: false});
  expect(await runtime.execute({kind: "table.setColumnFormula", tableId: "table-1", columnId: "column_1", formula: "=B1*2", overridePolicy: "replace"})).toMatchObject({status: "committed"});
  expect(readStoredCell(runtime.read().state.calculation.cells["sheet-1"], 0, 0)).toMatchObject({value: {value: {value: 8}}});
  expect(readStoredCell(runtime.read().state.calculation.cells["sheet-1"], 1, 0)).toMatchObject({value: {value: {value: 14}}});
});

it("discards already materialized rows on budget exhaustion without publication and recovers the queue", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "table.create", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 5, col: 0}});
  const state = runtime.read().state, registry = createFormulaEnvironment([]);
  const coordinator = new CommandCoordinator<WorkbookState, WorkbookCommand>(state,
    (base, command) => prepareWorkbookCommand(base, command, registry, resolveCalculationLimits({maxMaterializedCells: 2})), () => {});
  let publications = 0; coordinator.subscribe(() => publications++);
  expect(await coordinator.execute({kind: "table.setColumnFormula", tableId: "table-1", columnId: "column_1", formula: "=1", overridePolicy: "replace"}))
    .toMatchObject({status: "rejected", code: "calculationLimit"});
  expect(coordinator.read().state).toBe(state); expect(publications).toBe(0);
  expect(await coordinator.execute({kind: "sheet.setGridlines", sheetId: "sheet-1", visible: false})).toMatchObject({status: "committed"});
  expect(coordinator.read().state.document.tables["table-1"].columns[0].calculatedFormula).toBeUndefined();
});

it("validates column geometry even when an empty body would otherwise bypass row preparation", () => {
  const invalid = ownData({...table, range: {start: {row: 0, col: 0}, end: {row: 0, col: 0}}, columns: [{...table.columns[0], index: 1}]});
  expect(() => prepareTableColumnFormula(invalid, null, "c", "=1", "replace", budget())).toThrow("geometry");
  expect(() => prepareTableColumnFormula(invalid, null, "c", null, "replace", budget())).toThrow("geometry");
});

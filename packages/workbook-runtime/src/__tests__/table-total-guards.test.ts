import { expect, it } from "vitest";
import type {AuthoredTable as SpreadsheetTable} from "../model/workbook";
import { prepareTableTotalGeometry } from "../features/table-total-geometry";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import { createEmptyWorkbook } from "../model/create-workbook";
import { CellEditor } from "../internal/cell-store";
import type { AuthoredCell, CalculatedCell, WorkbookState } from "../model/workbook";
import { ownData } from "../internal/owned-data";
import { CommandCoordinator } from "../internal/command-coordinator";
import type { WorkbookCommand } from "../commands";
import { prepareWorkbookCommand } from "../prepare-command";
import { createFormulaEnvironment } from "../formula-environment";

const budget = () => createCalculationBudget(resolveCalculationLimits());
const state = createEmptyWorkbook();
const sheet = state.document.sheets["sheet-1"];
const table = ownData<SpreadsheetTable>({id: "t", name: "T", sheetId: sheet.id, hasHeaders: true,
  range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}},
  columns: [{id: "a", index: 0, name: "A"}, {id: "b", index: 1, name: "B", total: {function: "sum"}}]});
const input = {sheet, tables: [table], calculated: null};

it("protects merges and blank generated cells when claiming a totals row", () => {
  const range = {start: {row: 3, col: 1}, end: {row: 4, col: 2}};
  expect(() => prepareTableTotalGeometry(table, true, {...input, sheet: {...sheet, merges: {m: range}}}, budget())).toThrow("merged or generated");
  expect(() => prepareTableTotalGeometry(table, true, {...input, generated: {cells: null,
    regions: [{sheetId: sheet.id, anchor: range.start, range, width: 2, height: 2}]}}, budget())).toThrow("merged or generated");
  expect(() => prepareTableTotalGeometry(table, true, {...input, sheet: {...sheet, merges: {m: {start: {row: 4, col: 0}, end: {row: 4, col: 1}}}}}, budget())).not.toThrow();
});

it("protects spill children and formula inputs whose calculated display is blank", () => {
  const calculated = new CellEditor<CalculatedCell>(null);
  calculated.set(3, 1, {value: null, spill: {kind: "child", anchor: {row: 3, col: 2}}});
  expect(() => prepareTableTotalGeometry(table, true, {...input, calculated: calculated.finish().cells}, budget())).toThrow("spilled");
  const authored = new CellEditor<AuthoredCell>(null);
  authored.set(3, 1, {content: {kind: "formula", formula: '=IF(TRUE,"",1)'}});
  const cells = authored.finish().cells;
  expect(() => prepareTableTotalGeometry(table, true, {...input, sheet: {...sheet, cells}}, budget())).toThrow("authored content");
});

it("rejects exhaustion after total content preparation without exposing geometry or losing existing formatting", async () => {
  const editor = new CellEditor<AuthoredCell>(null);
  editor.set(3, 1, {content: {kind: "literal", input: "", value: null}, format: {bold: true}});
  const initial = ownData({...state, document: {...state.document, tables: {t: table}, sheets: {...state.document.sheets, [sheet.id]: {...sheet, cells: editor.finish().cells}}}});
  const registry = createFormulaEnvironment([]);
  const coordinator = new CommandCoordinator<WorkbookState, WorkbookCommand>(initial,
    (base, command) => prepareWorkbookCommand(base, command, registry, resolveCalculationLimits({maxMaterializedCells: 1})), () => {});
  let publications = 0; coordinator.subscribe(() => publications++);
  expect(await coordinator.execute({kind: "table.setTotalsVisible", tableId: "t", visible: true})).toMatchObject({status: "rejected", code: "calculationLimit"});
  expect(coordinator.read().state).toBe(initial); expect(publications).toBe(0);
  expect(await coordinator.execute({kind: "sheet.setGridlines", sheetId: sheet.id, visible: false})).toMatchObject({status: "committed"});
  expect(coordinator.read().state.document.tables.t.showTotals).toBeUndefined();
});

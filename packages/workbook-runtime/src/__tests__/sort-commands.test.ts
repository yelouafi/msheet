import {readSheetFilteredRows} from "../read-sheet-filtered-rows";
import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { FORMULA_FUNCTION_PACK as aggregates } from "@msheet/formula-pack-aggregates";
import { FORMULA_FUNCTION_PACK as reference } from "@msheet/formula-pack-reference";
import { readStoredCell } from "../internal/cell-store";
import type { CalculatedCell } from "../model/workbook";
import type { WorkbookCommand } from "../commands";
import type { WorkbookState } from "../model/workbook";
import { ownData } from "../internal/owned-data";
import { CommandCoordinator } from "../internal/command-coordinator";
import { prepareWorkbookCommand } from "../prepare-command";
import { createFormulaEnvironment } from "../formula-environment";
import { resolveCalculationLimits } from "../model/calculation-limits";

const range = {start: {row: 0, col: 0}, end: {row: 3, col: 1}};
const sort = {kind: "range.sort" as const, sheetId: "sheet-1", range, hasHeaders: true,
  keys: [{kind: "value" as const, col: 0, order: "asc" as const}]};
const cell = (runtime: WorkbookRuntime, row: number, col = 0) => readStoredCell<CalculatedCell>(runtime.read().state.calculation.cells["sheet-1"], row, col);
async function fixture() {
  const runtime = new WorkbookRuntime({formulaFunctionPacks: [aggregates, reference]}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "Amount"}, {row: 0, col: 1, input: "Double"},
    {row: 1, col: 0, input: "9"}, {row: 2, col: 0, input: "3"}, {row: 3, col: 0, input: "6"},
    {row: 1, col: 1, input: "=A2*2"}, {row: 2, col: 1, input: "=A3*2"}, {row: 3, col: 1, input: "=A4*2"},
    {row: 0, col: 4, input: "=B2+1"},
  ]});
  return runtime;
}

it("owns the submitted sort and publishes translated cells, borders, dependents and exact history together", async () => {
  const runtime = await fixture();
  await runtime.execute({kind: "cells.borders", sheetId: "sheet-1", writes: [{row: 1, col: 0, side: "left", style: {color: "#ff0000"}}]});
  const before = runtime.read().state;
  const observed: unknown[] = []; const unsubscribe = runtime.subscribe(() => observed.push(cell(runtime, 0, 4)));
  const command = {...sort, range: {...range, end: {...range.end}}, keys: [...sort.keys]};
  const pending = runtime.execute(command); command.range.end.row = 1; command.keys.length = 0;
  const result = await pending;
  expect(result.status).toBe("committed"); if (result.status !== "committed") return;
  const after = runtime.read().state;
  expect([1, 2, 3].map(row => cell(runtime, row))).toMatchObject([{value: {value: {value: 3}}}, {value: {value: {value: 6}}}, {value: {value: {value: 9}}}]);
  expect(observed).toMatchObject([{value: {value: {value: 7}}}]);
  expect(readStoredCell(after.document.sheets["sheet-1"].cells, 1, 1)).toMatchObject({value: {content: {formula: "=A2*2"}}});
  expect(after.document.sheets["sheet-1"].borderEdges["v:0:3"]).toBeDefined();
  expect(after.document.sheets["sheet-1"].borderEdges["v:0:1"]).toBeUndefined();
  expect(readStoredCell(before.document.sheets["sheet-1"].cells, 1, 0)).toMatchObject({value: {content: {input: "9"}}});
  unsubscribe();
  await runtime.restore(result.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.read().state).toBe(after);
  expect(await runtime.execute(sort)).toMatchObject({status: "unchanged"});
});

it("settles moved filter visibility and subtotal dependencies in the same publication", async () => {
  const runtime = await fixture();
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 4, input: "=SUBTOTAL(9,A2:A4)"}]});
  await runtime.execute({kind: "filter.set", target: {kind: "range", sheetId: "sheet-1"}, range,
    criteria: {0: {type: "greaterThan", value: 4}}});
  const observed: unknown[] = [];
  runtime.subscribe(() => observed.push({hidden: readSheetFilteredRows(runtime.read().state.document, "sheet-1"), subtotal: cell(runtime, 1, 4)}));
  expect(await runtime.execute(sort)).toMatchObject({status: "committed"});
  expect(observed).toMatchObject([{hidden: {2: true}, subtotal: {value: {value: {value: 15}}}}]);
  expect(runtime.read().state.document.sheets["sheet-1"].filters?.default.sort).toEqual(sort.keys[0]);
});

it("sorts headerless tables and records primary sort metadata even if rows are already ordered", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "2"}, {row: 1, col: 0, input: "1"}]});
  await runtime.execute({kind: "table.create", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 1, col: 0}, hasHeaders: false});
  const command = {kind: "table.sort" as const, tableId: "table-1", keys: sort.keys};
  expect(await runtime.execute(command)).toMatchObject({status: "committed"});
  expect(cell(runtime, 0)).toMatchObject({value: {value: {value: 1}}});
  expect(runtime.read().state.document.tables["table-1"].filter).toEqual({hiddenRows: {}, criteria: {}, sort: sort.keys[0]});
  expect(await runtime.execute(command)).toMatchObject({status: "unchanged"});
  const ordered = await fixture();
  await ordered.execute(sort);
  await ordered.execute({kind: "table.create", sheetId: "sheet-1", ...range});
  const beforeCells = ordered.read().state.document.sheets["sheet-1"].cells;
  expect(await ordered.execute(command)).toMatchObject({status: "committed"});
  expect(ordered.read().state.document.sheets["sheet-1"].cells).toBe(beforeCells);
});

it("rejects partial table records, spill children, malformed keys and late batch failures without publication", async () => {
  const runtime = await fixture();
  await runtime.execute({kind: "table.create", sheetId: "sheet-1", ...range});
  const before = runtime.read().state;
  let publications = 0; runtime.subscribe(() => publications++);
  expect(await runtime.execute({...sort, range: {...range, end: {row: 3, col: 0}}})).toMatchObject({status: "rejected"});
  expect(await runtime.execute({...sort, keys: []})).toMatchObject({status: "rejected"});
  expect(await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "table.sort", tableId: "table-1", keys: sort.keys},
    {kind: "table.sort", tableId: "missing", keys: sort.keys},
  ]})).toMatchObject({status: "rejected"});
  expect(runtime.read().state).toBe(before); expect(publications).toBe(0);
  expect(await runtime.execute({kind: "table.sort", tableId: "table-1", keys: sort.keys})).toMatchObject({status: "committed"});
  const spill = new WorkbookRuntime({formulaFunctionPacks: [reference]}, () => {});
  await spill.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "={1;2;3}"}]});
  const spillBefore = spill.read().state;
  expect(await spill.execute({...sort, range: {start: {row: 1, col: 0}, end: {row: 2, col: 0}}, hasHeaders: false})).toMatchObject({status: "rejected"});
  expect(spill.read().state).toBe(spillBefore);
  expect(await spill.execute({...sort, hasHeaders: undefined} as unknown as WorkbookCommand)).toMatchObject({status: "rejected"});
});

it("composes validation, conditional formats and table overrides, and rolls back a budget failure after provisional cell writes", async () => {
  const runtime = await fixture();
  await runtime.execute({kind: "table.create", sheetId: "sheet-1", ...range});
  const state = runtime.read().state, sheet = state.document.sheets["sheet-1"], table = state.document.tables["table-1"];
  const coverage = [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}];
  const seeded = ownData({...state, document: {...state.document,
    tables: {...state.document.tables, [table.id]: {...table, columns: table.columns.map((column, index) => index === 0
      ? {...column, calculatedFormulaOverrides: {1: true as const}} : column)}},
    sheets: {...state.document.sheets, [sheet.id]: {...sheet,
      dataValidationRules: [{id: "dv", ranges: coverage, condition: {kind: "customFormula" as const, formula: "=A2>0", formulaAnchor: {row: 1, col: 0}}, allowBlank: true, invalidBehavior: "reject" as const}],
      conditionalFormats: [{id: "cf", ranges: coverage, priority: 0, condition: {type: "formula" as const, formula: "=A2>0"}, format: {bgColor: "#ff0000"}}],
    }},
  }});
  const registry = createFormulaEnvironment([aggregates, reference]);
  const coordinator = new CommandCoordinator<WorkbookState, WorkbookCommand>(seeded, (base, command) => prepareWorkbookCommand(base, command, registry), () => {});
  let publications = 0; coordinator.subscribe(() => publications++);
  const outcome = await coordinator.execute({kind: "table.sort", tableId: table.id, keys: sort.keys});
  expect(outcome.status).toBe("committed"); if (outcome.status !== "committed") return;
  const after = coordinator.read().state, next = after.document.sheets[sheet.id];
  expect(next.dataValidationRules).toBe(seeded.document.sheets[sheet.id].dataValidationRules);
  expect(next.dataValidationRules).toHaveLength(1);
  expect(next.dataValidationRules?.[0]).toMatchObject({ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}], condition: {formula: "=A2>0", formulaAnchor: {row: 1, col: 0}}});
  expect(next.conditionalFormats).toBe(seeded.document.sheets[sheet.id].conditionalFormats);
  expect(next.conditionalFormats).toHaveLength(1);
  expect(next.conditionalFormats?.[0]).toMatchObject({ranges: coverage, condition: {formula: "=A2>0"}});
  expect(after.document.tables[table.id].columns[0].calculatedFormulaOverrides).toEqual({3: true});
  expect(publications).toBe(1);
  await coordinator.restore(outcome.commit.history, "undo"); expect(coordinator.read().state).toBe(seeded);
  await coordinator.restore(outcome.commit.history, "redo"); expect(coordinator.read().state).toBe(after);
  const limited = new CommandCoordinator<WorkbookState, WorkbookCommand>(seeded,
    (base, command) => prepareWorkbookCommand(base, command, registry, resolveCalculationLimits({maxMaterializedCells: 10})), () => {});
  let failedPublications = 0; limited.subscribe(() => failedPublications++);
  expect(await limited.execute(sort)).toMatchObject({status: "rejected", code: "calculationLimit"});
  expect(limited.read().state).toBe(seeded); expect(failedPublications).toBe(0);
});

it("refreshes an automatic table source capture in the same sort commit even when aggregates are unchanged", async () => {
  const runtime = await fixture();
  await runtime.execute({kind: "table.create", sheetId: "sheet-1", ...range});
  await runtime.execute({kind: "sheet.create", name: "Report"});
  expect(await runtime.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-2", anchor: {row: 0, col: 0},
    source: {kind: "table", tableId: "table-1", refreshPolicy: "onSourceChange"},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "column_1", caption: "Sum", summarizeBy: "sum"}]},
  })).toMatchObject({status: "committed"});
  const before = runtime.read().state;
  const observed: unknown[] = [];
  runtime.subscribe(() => observed.push(runtime.read().state.calculation.pivots["pivot-1"]));
  expect(await runtime.execute({kind: "table.sort", tableId: "table-1", keys: sort.keys})).toMatchObject({status: "committed"});
  expect(observed).toHaveLength(1);
  expect(observed[0]).toMatchObject({sourceRevision: 2, resultRevision: 2,
    sourceSnapshot: {records: [{column_1: {value: 3}}, {column_1: {value: 6}}, {column_1: {value: 9}}]}});
  expect(before.calculation.pivots["pivot-1"].sourceSnapshot.records[0]).toMatchObject({column_1: {value: 9}});
});

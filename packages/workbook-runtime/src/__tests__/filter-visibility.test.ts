import { expect, it } from "vitest";
import { FORMULA_FUNCTION_PACK as aggregates } from "@msheet/formula-pack-aggregates";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculatedCell, WorkbookState } from "../model/workbook";
import type { WorkbookCommand } from "../commands";
import { prepareWorkbookCommand } from "../prepare-command";
import { createFormulaEnvironment } from "../formula-environment";
import { createUnmeteredBudget, resolveCalculationLimits } from "../model/calculation-limits";
import { exportWorkbookDocument } from "../export-workbook-document";
import { loadWorkbookRuntime } from "../index";
import { readStoredCell, storedCells } from "../internal/cell-store";
import type { GeneratedCell } from "../model/generated-sheet";
import { CommandCoordinator } from "../internal/command-coordinator";
import { activeFilterRegions } from "../features/filter-visibility";

// Public filter commands reject out-of-range criteria. Pin the shared predicate
// directly so neither visibility settlement nor copy treats such a region as active.
it.each([0, 3])("criterion column %s outside the filter region is not filter mode", col => {
  const sheet = {id: "sheet-1", filters: {filter: {
    range: {start: {row: 0, col: 1}, end: {row: 5, col: 2}}, hasHeaders: true, hasTotals: false,
    criteria: {[col]: {type: "notEquals" as const, value: "zzz"}},
  }}};
  expect(activeFilterRegions(sheet, [], createUnmeteredBudget())).toEqual([]);
  expect(activeFilterRegions({...sheet, filters: {filter: {...sheet.filters.filter,
    criteria: {1: {type: "notEquals", value: "zzz"}},
  }}}, [], createUnmeteredBudget())).toEqual([
    {top: 1, bottom: 5, left: 1, right: 2, criteria: [[1, {type: "notEquals", value: "zzz"}]]},
  ]);
});

const registry = createFormulaEnvironment([aggregates]);
const range = {start: {row: 0, col: 0}, end: {row: 3, col: 1}};
async function fixture() {
  const runtime = new WorkbookRuntime({formulaFunctionPacks: [aggregates]}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "=2+3"}, {row: 2, col: 0, input: "9"},
  ]});
  await runtime.execute({kind: "table.create", sheetId: "sheet-1", ...range});
  const initial = runtime.read().state;
  return ownData({...initial, document: {...initial.document, tables: {...initial.document.tables,
    "table-1": {...initial.document.tables["table-1"], filter: {criteria: {0: {type: "greaterThan" as const, value: 6}}}},
  }}});
}
function command(state: Immutable<WorkbookState>, command: WorkbookCommand) {
  const result = prepareWorkbookCommand({revision: 0, state}, ownData(command), registry);
  expect(result.status).toBe("prepared"); if (result.status !== "prepared") throw new Error("Expected prepared state");
  return ownData(result.state);
}
const recalculate = {kind: "workbook.recalculate" as const, mode: "all" as const};

function conditionalColorFilter(initial: Immutable<WorkbookState>, formula: string) {
  return ownData({...initial, document: {...initial.document,
    sheets: {...initial.document.sheets, "sheet-1": {...initial.document.sheets["sheet-1"], conditionalFormats: [{
      id: "color", priority: 0, ranges: [{start: {row: 1, col: 0}, end: {row: 3, col: 0}}],
      condition: {type: "formula" as const, formula}, format: {bgColor: "#0000ff"},
    }]}},
    tables: {...initial.document.tables, "table-1": {...initial.document.tables["table-1"],
      filter: {criteria: {0: {type: "color" as const, target: "bgColor" as const, color: "#0000ff"}}},
    }},
  }});
}

it("filters on conditional colors and refreshes the snapshot after a value edit", async () => {
  const state = conditionalColorFilter(await fixture(), "=A2>6");
  const filtered = command(state, recalculate);
  expect(filtered.calculation.filteredRows["sheet-1"]).toEqual({1: true, 3: true});
  const edited = command(filtered, {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "8"}]});
  expect(edited.calculation.filteredRows["sheet-1"]).toEqual({3: true});
  expect(filtered.calculation.filteredRows["sheet-1"]).toEqual({1: true, 3: true});
  const authored = command(edited, {kind: "cells.format", sheetId: "sheet-1", writes: [{row: 1, col: 0, format: {bgColor: "#ff0000"}}]});
  expect(authored.calculation.filteredRows["sheet-1"]).toEqual({3: true});
});

it("rejects conditional-color visibility feedback that does not settle", async () => {
  const state = conditionalColorFilter(await fixture(), "=SUBTOTAL(109,$A$2:$A$2)=0");
  const before = state.calculation.filteredRows;
  const result = prepareWorkbookCommand({revision: 0, state}, ownData(recalculate), registry,
    resolveCalculationLimits({maxDynamicDepth: 4}));
  expect(result).toMatchObject({status: "rejected", code: "filterCalculationDidNotSettle"});
  expect(state.calculation.filteredRows).toBe(before);
});

it("rejects conditional formula resource failure during filter preparation", async () => {
  const state = conditionalColorFilter(await fixture(), "=1+2+3+4+5>0");
  const result = prepareWorkbookCommand({revision: 0, state}, ownData(recalculate), registry,
    resolveCalculationLimits({maxExpressionSteps: 5}));
  expect(result).toMatchObject({status: "rejected", code: "calculationLimit", message: expect.stringContaining("maxExpressionSteps")});
});

// Each conditional-format evaluation behind a colour filter is one computation with the full limits, so several cells that
// each fit (10 reads of 20) never lock out an unrelated edit, which re-derives the filter on every command.
it("does not refuse an unrelated edit because the colour filter's format reads together exceed the read limit", async () => {
  const limits = resolveCalculationLimits({maxCellReads: 20});
  const seeded = command(await fixture(), {kind: "cells.write", sheetId: "sheet-1", writes: Array.from({length: 10}, (_, row) => ({row, col: 3, input: "1"}))});
  const state = command(conditionalColorFilter(seeded, "=SUM($D$1:$D$10)>0"), recalculate);
  expect(state.calculation.filteredRows["sheet-1"]).toEqual({});
  const edit = prepareWorkbookCommand({revision: 0, state}, ownData({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 20, col: 7, input: "x"}]}), registry, limits);
  expect(edit.status).toBe("prepared");
  if (edit.status === "prepared") expect(readStoredCell<CalculatedCell>(edit.state.calculation.cells["sheet-1"], 20, 7)).toMatchObject({present: true});
  // The same document loads strictly under those limits, and an unrelated write to the loaded runtime commits.
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(exportWorkbookDocument(state, createUnmeteredBudget()))),
    {formulaFunctionPacks: [aggregates], calculationLimits: {maxCellReads: 20}}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") return;
  try {
    expect((await loaded.runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 20, col: 7, input: "x"}]})).status).toBe("committed");
  } finally { loaded.runtime.dispose(); }
});

// A conditional-format statistic (here the duplicate counts of a rule's range) is built once and reused by later reads of
// the same preparation, but every read is charged what building it cost: whether a read fits its limit must not depend on
// which cell was filtered before it.
it.each([
  ["A2:A3 filtered together", 0],
  ["A3 alone", 1],
])("charges a reused conditional-format statistic to every read that uses it (%s)", async (_, firstRow) => {
  const seeded = command(await fixture(), {kind: "cells.write", sheetId: "sheet-1", writes: Array.from({length: 11}, (_, row) => ({row: row + 1, col: 0, input: "1"}))});
  const duplicateRule = (id: string, top: number, bottom: number) => ({id, priority: 0, ranges: [{start: {row: top, col: 0}, end: {row: bottom, col: 0}}],
    condition: {type: "duplicateValues" as const, operator: "duplicate" as const}, format: {bgColor: "#ff0000"}});
  const table = seeded.document.tables["table-1"];
  const state = ownData({...seeded, document: {...seeded.document,
    sheets: {...seeded.document.sheets, "sheet-1": {...seeded.document.sheets["sheet-1"], conditionalFormats: [duplicateRule("a", 1, 10), duplicateRule("b", 2, 11)]}},
    tables: {...seeded.document.tables, "table-1": {...table, range: {start: {row: firstRow, col: 0}, end: {row: 2, col: 1}},
      filter: {criteria: {0: {type: "color" as const, target: "bgColor" as const, color: "#ff0000"}}}}}}});
  const limits = resolveCalculationLimits({maxCellReads: 20});
  // Both rules cover A3, so reading it costs both statistics (about 10 reads each) whatever was read before it.
  expect(prepareWorkbookCommand({revision: 0, state}, ownData(recalculate), registry, limits))
    .toMatchObject({status: "rejected", code: "calculationLimit"});
  // Control: A2 alone sees only the first rule, which fits.
  const single = ownData({...state, document: {...state.document, tables: {...state.document.tables, "table-1": {...state.document.tables["table-1"],
    range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}}}}});
  expect(prepareWorkbookCommand({revision: 0, state: single}, ownData(recalculate), registry, limits).status).toBe("prepared");
});

it("publishes conditional color filtering with its edit and restores exact history", async () => {
  const initial = command(conditionalColorFilter(await fixture(), "=A2>6"), recalculate);
  const coordinator = new CommandCoordinator<WorkbookState, WorkbookCommand>(initial,
    (base, input) => prepareWorkbookCommand(base, input, registry), () => {});
  let publications = 0;
  coordinator.subscribe(() => publications++);
  const result = await coordinator.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "8"}]});
  expect(result.status).toBe("committed");
  if (result.status !== "committed") throw new Error("Expected commit");
  const edited = coordinator.read().state;
  expect(edited.calculation.filteredRows["sheet-1"]).toEqual({3: true});
  expect(publications).toBe(1);
  expect((await coordinator.restore(result.commit.history, "undo")).status).toBe("committed");
  expect(coordinator.read().state).toBe(initial);
  expect((await coordinator.restore(result.commit.history, "redo")).status).toBe("committed");
  expect(coordinator.read().state).toBe(edited);
});

it("discards the edit and emits no publication when conditional color feedback oscillates", async () => {
  const initial = conditionalColorFilter(await fixture(), "=SUBTOTAL(109,$A$2:$A$2)=0");
  const coordinator = new CommandCoordinator<WorkbookState, WorkbookCommand>(initial,
    (base, input) => prepareWorkbookCommand(base, input, registry, resolveCalculationLimits({maxDynamicDepth: 4})), () => {});
  let publications = 0;
  coordinator.subscribe(() => publications++);
  expect(await coordinator.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "8"}]}))
    .toMatchObject({status: "rejected", code: "filterCalculationDidNotSettle"});
  expect(coordinator.read().state).toBe(initial);
  expect(publications).toBe(0);
  expect((await coordinator.execute({kind: "filter.remove", target: {kind: "table", sheetId: "sheet-1", tableId: "table-1"}})).status).toBe("committed");
  expect(publications).toBe(1);
});

it("removes conditional rules and settles color filters in one reversible publication", async () => {
  const initial = command(conditionalColorFilter(await fixture(), "=A2>6"), recalculate);
  const coordinator = new CommandCoordinator<WorkbookState, WorkbookCommand>(initial,
    (base, input) => prepareWorkbookCommand(base, input, registry), () => {});
  let publications = 0; coordinator.subscribe(() => publications++);
  const ruleIds = ["color"];
  const pending = coordinator.execute({kind: "conditionalFormat.remove", sheetId: "sheet-1", ruleIds});
  ruleIds[0] = "changed-after-submission";
  const result = await pending;
  expect(result.status).toBe("committed");
  if (result.status !== "committed") throw new Error("Expected commit");
  const removed = coordinator.read().state;
  expect(removed.document.sheets["sheet-1"].conditionalFormats).toEqual([]);
  expect(removed.calculation.filteredRows["sheet-1"]).toEqual({1: true, 2: true, 3: true});
  expect(publications).toBe(1);
  expect((await coordinator.restore(result.commit.history, "undo")).status).toBe("committed");
  expect(coordinator.read().state).toBe(initial);
  expect((await coordinator.restore(result.commit.history, "redo")).status).toBe("committed");
  expect(coordinator.read().state).toBe(removed);
});

it("rolls back rule removal when a later batch member rejects", async () => {
  const initial = command(conditionalColorFilter(await fixture(), "=A2>6"), recalculate);
  const coordinator = new CommandCoordinator<WorkbookState, WorkbookCommand>(initial,
    (base, input) => prepareWorkbookCommand(base, input, registry), () => {});
  let publications = 0; coordinator.subscribe(() => publications++);
  expect(await coordinator.execute({kind: "workbook.batch", commands: [
    {kind: "conditionalFormat.remove", sheetId: "sheet-1", ruleIds: ["color"]},
    {kind: "conditionalFormat.remove", sheetId: "sheet-1", ruleIds: ["missing"]},
  ]})).toMatchObject({status: "rejected", code: "invalidConditionalFormat"});
  expect(coordinator.read().state).toBe(initial);
  expect(publications).toBe(0);
  expect((await coordinator.execute({kind: "conditionalFormat.remove", sheetId: "sheet-1", ruleIds: []})).status).toBe("unchanged");
  expect((await coordinator.execute({kind: "conditionalFormat.remove", sheetId: "sheet-1", ruleIds: ["color", "color"]})).status).toBe("committed");
  expect(publications).toBe(1);
});

it("settles priority and stop-if-true changes with filters in one reversible command", async () => {
  const source = conditionalColorFilter(await fixture(), "=A2>6");
  const sheet = source.document.sheets["sheet-1"], blue = {...sheet.conditionalFormats![0], stopIfTrue: true};
  const initial = command(ownData({...source, document: {...source.document, sheets: {...source.document.sheets,
    "sheet-1": {...sheet, conditionalFormats: [blue, {...blue, id: "red", priority: 1,
      condition: {type: "formula" as const, formula: "=1=1"}, format: {bgColor: "#ff0000"}}]},
  }}}), recalculate);
  expect(initial.calculation.filteredRows["sheet-1"]).toEqual({1: true, 3: true});
  const coordinator = new CommandCoordinator<WorkbookState, WorkbookCommand>(initial,
    (base, input) => prepareWorkbookCommand(base, input, registry), () => {});
  let publications = 0; coordinator.subscribe(() => publications++);
  const ruleIds = ["red", "color"];
  const pending = coordinator.execute({kind: "conditionalFormat.reorder", sheetId: "sheet-1", ruleIds});
  ruleIds.reverse();
  const result = await pending;
  expect(result.status).toBe("committed");
  if (result.status !== "committed") throw new Error("Expected commit");
  const ordered = coordinator.read().state;
  expect(ordered.document.sheets["sheet-1"].conditionalFormats!.map(rule => [rule.id, rule.priority])).toEqual([["red", 0], ["color", 1]]);
  expect(ordered.calculation.filteredRows["sheet-1"]).toEqual({1: true, 2: true, 3: true});
  expect(publications).toBe(1);
  expect((await coordinator.restore(result.commit.history, "undo")).status).toBe("committed");
  expect(coordinator.read().state).toBe(initial);
  expect((await coordinator.restore(result.commit.history, "redo")).status).toBe("committed");
  expect(coordinator.read().state).toBe(ordered);
  expect((await coordinator.execute({kind: "conditionalFormat.reorder", sheetId: "sheet-1", ruleIds: ["red", "color"]})).status).toBe("unchanged");
  expect(publications).toBe(3);
});

it("derives filters from current formula/literal results and clears them with table deletion", async () => {
  const initial = await fixture();
  const filtered = command(initial, recalculate);
  expect(filtered.calculation.filteredRows["sheet-1"]).toEqual({1: true, 3: true});
  const updated = command(filtered, {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "=7+1"}]});
  expect(updated.calculation.filteredRows["sheet-1"]).toEqual({3: true});
  expect(filtered.calculation.filteredRows["sheet-1"]).toEqual({1: true, 3: true});
  const deleted = command(updated, {kind: "table.delete", tableIds: ["table-1"]});
  expect(deleted.calculation.filteredRows["sheet-1"]).toEqual({});
});

it("combines independent filter regions and excludes table totals", async () => {
  const initial = await fixture(), sheet = initial.document.sheets["sheet-1"];
  const state = ownData({...initial, document: {...initial.document,
    sheets: {...initial.document.sheets, "sheet-1": {...sheet, filters: {default: {hasHeaders: true, hasTotals: false, range, criteria: {0: {type: "lessThan" as const, value: 8}}}}}},
    tables: {...initial.document.tables, "table-1": {...initial.document.tables["table-1"], showTotals: true}},
  }});
  // Table excludes row 1, range excludes rows 2 and 3. The table-only case
  // below verifies that its totals row is excluded from filtering.
  expect(command(state, recalculate).calculation.filteredRows["sheet-1"]).toEqual({1: true, 2: true, 3: true});
  const tableOnly = ownData({...state, document: {...state.document, sheets: {...state.document.sheets, "sheet-1": sheet}}});
  expect(command(tableOnly, recalculate).calculation.filteredRows["sheet-1"]).toEqual({1: true});
});

it("reapplies color criteria after formatting-only commands and keeps unchanged visibility identity", async () => {
  const initial = await fixture();
  const state = ownData({...initial, document: {...initial.document, tables: {...initial.document.tables, "table-1": {...initial.document.tables["table-1"],
    filter: {criteria: {0: {type: "color" as const, target: "bgColor" as const, color: "#FF0000"}}},
  }}}});
  const filtered = command(state, recalculate);
  const formatted = command(filtered, {kind: "cells.format", sheetId: "sheet-1", writes: [{row: 1, col: 0, format: {bgColor: "#FF0000"}}]});
  expect(formatted.calculation.filteredRows["sheet-1"]).toEqual({2: true, 3: true});
  const unchanged = command(formatted, {kind: "sheet.setGridlines", sheetId: "sheet-1", visible: false});
  expect(unchanged.calculation.filteredRows["sheet-1"]).toBe(formatted.calculation.filteredRows["sheet-1"]);
});

it("settles batched values before filtering and rejects late visibility budget exhaustion", async () => {
  const initial = await fixture();
  const updated = command(initial, {kind: "workbook.batch", commands: [
    {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "2"}]},
    {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "8"}]},
  ]});
  expect(updated.calculation.filteredRows["sheet-1"]).toEqual({3: true});
  const rejected = prepareWorkbookCommand({revision: 0, state: initial}, {kind: "sheet.setGridlines", sheetId: "sheet-1", visible: false}, registry,
    resolveCalculationLimits({maxMaterializedCells: 1}));
  expect(rejected).toMatchObject({status: "rejected", code: "calculationLimit"});
  expect(initial.calculation.filteredRows["sheet-1"]).toEqual({});
});

it("filters generated Pivot values after automatic refresh has settled", async () => {
  let state = command(await fixture(), {kind: "sheet.create", name: "Report"});
  state = command(state, {kind: "pivot.create", name: "Report", sheetId: "sheet-2", anchor: {row: 0, col: 0},
    source: {kind: "table", tableId: "table-1", refreshPolicy: "onSourceChange"},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "column_1", caption: "Sum", summarizeBy: "sum"}]}});
  const numeric = [...storedCells<GeneratedCell>(state.calculation.generated["sheet-2"].cells)].find(([, , cell]) => typeof cell.value === "object" && cell.value?.kind === "number");
  if (!numeric || numeric[0] < 1) throw new Error("Expected a Pivot value beneath its header");
  const [row, col] = numeric;
  state = ownData({...state, document: {...state.document, sheets: {...state.document.sheets, "sheet-2": {...state.document.sheets["sheet-2"],
    filters: {default: {hasHeaders: true, hasTotals: false, range: {start: {row: row - 1, col}, end: {row, col}}, criteria: {[col]: {type: "greaterThan" as const, value: 20}}}},
  }}}});
  const filtered = command(state, recalculate);
  expect(filtered.calculation.filteredRows["sheet-2"]).toEqual({[row]: true});
  const updated = command(filtered, {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 2, col: 0, input: "30"}]});
  expect(updated.calculation.filteredRows["sheet-2"]).toEqual({});
  expect(filtered.calculation.filteredRows["sheet-2"]).toEqual({[row]: true});
});

it("settles SUBTOTAL and its dependents after filter changes and table deletion", async () => {
  const initial = await fixture();
  const filtered = command(initial, {kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 5, input: "=SUBTOTAL(9,A2:A4)"}, {row: 0, col: 6, input: "=F1*2"}, {row: 0, col: 7, input: "=1+2"},
  ]});
  const cell = (state: Immutable<WorkbookState>, col: number) => readStoredCell<CalculatedCell>(state.calculation.cells["sheet-1"], 0, col);
  expect(cell(filtered, 5)).toMatchObject({value: {value: {kind: "number", value: 9}}});
  expect(cell(filtered, 6)).toMatchObject({value: {value: {kind: "number", value: 18}}});
  const changed = command(filtered, {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "8"}]});
  expect(cell(changed, 5)).toMatchObject({value: {value: {kind: "number", value: 17}}});
  expect(cell(changed, 6)).toMatchObject({value: {value: {kind: "number", value: 34}}});
  const unchanged = cell(changed, 7), previous = cell(filtered, 7);
  if (!unchanged.present || !previous.present) throw new Error("Expected unrelated result");
  expect(unchanged.value).toBe(previous.value);
  const deleted = command(filtered, {kind: "table.delete", tableIds: ["table-1"]});
  expect(cell(deleted, 5)).toMatchObject({value: {value: {kind: "number", value: 14}}});
});

it("distinguishes filtered rows from manually hidden rows for aggregate options", async () => {
  const initial = await fixture();
  const state = ownData({...initial, document: {...initial.document, sheets: {...initial.document.sheets, "sheet-1": {...initial.document.sheets["sheet-1"], hiddenRows: {2: true}}}}});
  const result = command(state, {kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 5, input: "=SUBTOTAL(9,A2:A4)"}, {row: 0, col: 6, input: "=SUBTOTAL(109,A2:A4)"}, {row: 0, col: 7, input: "=AGGREGATE(9,5,A2:A4)"},
  ]});
  for (const [col, value] of [[5, 9], [6, 0], [7, 0]]) expect(readStoredCell<CalculatedCell>(result.calculation.cells["sheet-1"], 0, col)).toMatchObject({value: {value: {kind: "number", value}}});
});

it("rejects oscillating filter/formula feedback without publishing an intermediate state", async () => {
  const initial = await fixture();
  const state = ownData({...initial, document: {...initial.document, tables: {}, sheets: {...initial.document.sheets, "sheet-1": {...initial.document.sheets["sheet-1"],
    filters: {default: {hasHeaders: true, hasTotals: false, range: {start: {row: 0, col: 1}, end: {row: 1, col: 1}}, criteria: {1: {type: "greaterThan" as const, value: 0}}}},
  }}}});
  // Visible row -> subtotal 5 -> criterion -5 hides it; hidden row -> subtotal
  // zero -> criterion 5 shows it again. Neither candidate can be committed.
  const result = prepareWorkbookCommand({revision: 0, state}, {kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 1, col: 1, input: "=5-2*SUBTOTAL(9,A2:A2)"},
  ]}, registry, resolveCalculationLimits({maxDynamicDepth: 8}));
  expect(result).toMatchObject({status: "rejected", code: "filterCalculationDidNotSettle"});
  expect(state.calculation.filteredRows["sheet-1"]).toEqual({});
});

it("refreshes a Pivot consuming a settled subtotal with one result revision per command", async () => {
  let state = command(await fixture(), {kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 2, input: "Visible amount"}, {row: 1, col: 2, input: "=SUBTOTAL(9,A2:A4)"},
  ]});
  state = command(state, {kind: "sheet.create", name: "Report"});
  state = command(state, {kind: "pivot.create", name: "Report", sheetId: "sheet-2", anchor: {row: 0, col: 0},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 2}, end: {row: 1, col: 2}}, fieldIds: ["visible"], refreshPolicy: "onSourceChange"},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "visible", caption: "Sum", summarizeBy: "sum"}]}});
  expect(state.calculation.pivots["pivot-1"]).toMatchObject({resultRevision: 1, sourceSnapshot: {records: [{visible: {kind: "number", value: 9}}]}});
  const updated = command(state, {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "8"}]});
  expect(updated.calculation.pivots["pivot-1"]).toMatchObject({resultRevision: 2, sourceRevision: 2, sourceSnapshot: {records: [{visible: {kind: "number", value: 17}}]}});
  expect(state.calculation.pivots["pivot-1"].resultRevision).toBe(1);
});

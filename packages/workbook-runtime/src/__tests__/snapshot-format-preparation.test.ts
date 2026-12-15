import {expect, it, vi} from "vitest";
import * as conditionalFormatting from "@msheet/conditional-formatting";
import type {ConditionalFormatRule} from "@msheet/core/types";
import {WorkbookRuntime} from "../WorkbookRuntime";
import type {WorkbookCommand} from "../commands";
import {createWorkbookSnapshot, type WorkbookSnapshot} from "../create-workbook-snapshot";
import {createFormulaEnvironment} from "../formula-environment";
import {ownData} from "../internal/owned-data";
import {CalculationLimitError, resolveCalculationLimits, type CalculationLimits} from "../model/calculation-limits";
import type {AuthoredConditionalFormatRule} from "../model/workbook";

const sheetId = "sheet-1", coord = {row: 0, col: 0};
const registry = createFormulaEnvironment([]);
const plain = {hidden: false, textColorAutomatic: true, textColorSource: "default", format: {textColor: {hex: "#000000"}}};
const bold = {...plain, format: {...plain.format, bold: true}};
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  expect((await runtime.execute(command)).status).toBe("committed");
}
function snapshot(runtime: WorkbookRuntime, limits: Partial<CalculationLimits> = {}) {
  return createWorkbookSnapshot(runtime.read(), resolveCalculationLimits(limits), registry);
}
function withRules(runtime: WorkbookRuntime, rules: AuthoredConditionalFormatRule[], limits: Partial<CalculationLimits> = {}) {
  const version = runtime.read(), state = version.state;
  return createWorkbookSnapshot({revision: version.revision, state: ownData({...state, document: {...state.document,
    sheets: {...state.document.sheets, [sheetId]: {...state.document.sheets[sheetId], conditionalFormats: rules}}}})},
  resolveCalculationLimits(limits), registry);
}
function rule(condition: ConditionalFormatRule["condition"]): AuthoredConditionalFormatRule {
  return {id: "rule", priority: 0, ranges: [{start: coord, end: {row: 2, col: 0}}], condition, format: {bold: true}};
}
function repeatedAndRegion(view: WorkbookSnapshot, id: string, startRow: number, col: number, expected: unknown[]) {
  const first = expected.map((oracle, offset) => {
    const result = view.format(id, {row: startRow + offset, col});
    expect(result).toEqual(oracle);
    return result;
  });
  expect(first).toHaveLength(expected.length);
  for (let attempt = 0; attempt < 4; attempt++) {
    expect(expected.map((_, offset) => view.format(id, {row: startRow + offset, col}))).toEqual(first);
  }
  const entries = view.formats(id, {start: {row: startRow, col}, end: {row: startRow + expected.length - 1, col}});
  expect(entries).toHaveLength(expected.length);
  expect(entries.map(({row, col: column, ...format}) => ({row, col: column, format}))).toEqual(
    first.map((format, offset) => ({row: startRow + offset, col, format})));
}

it.each([
  {type: "rankedValues", direction: "top", mode: "count", value: 1},
  {type: "averageValues", operator: "aboveAverage"},
] satisfies ConditionalFormatRule["condition"][])("keeps first, later and region statistic formats equal for %j", async condition => {
  const runtime = new WorkbookRuntime({}, () => {});
  await commit(runtime, {kind: "cells.write", sheetId, writes: ["2", "4", "9"].map((input, row) => ({row, col: 0, input}))});
  const view = withRules(runtime, [rule(condition)]);
  repeatedAndRegion(view, sheetId, 0, 0, [plain, plain, bold]);
  expect(runtime.snapshot().sheet(sheetId).conditionalFormats).toEqual([]);
});

async function bindingFixture() {
  const runtime = new WorkbookRuntime({}, () => {});
  await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "2"}, {row: 1, col: 1, input: "9"}]});
  const formula = "=B1>3", host = {id: sheetId, name: "Sheet1"};
  const bound = {...rule({type: "formula", formula}), ranges: [{start: coord, end: {row: 1, col: 0}}],
    formulaAnchor: coord, formulaBindings: [{formula, bindings: [{range: {start: coord, end: {row: 1, col: 0}},
      basis: {formula, anchor: coord, host, target: host}, transforms: []}]}]};
  return {runtime, bound};
}
it("keeps first, later and region binding formula formats equal", async () => {
  const {runtime, bound} = await bindingFixture();
  repeatedAndRegion(withRules(runtime, [bound]), sheetId, 0, 0, [plain, bold]);
});

async function pivotFixture() {
  const runtime = new WorkbookRuntime({rows: 20, cols: 10}, () => {});
  await commit(runtime, {kind: "sheet.create", name: "Report"});
  await commit(runtime, {kind: "cells.write", sheetId, writes: [["Group", "Amount"], ["East", "3"], ["West", "7"]]
    .flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
  await commit(runtime, {kind: "pivot.create", name: "Sales", sheetId: "sheet-2", anchor: coord,
    source: {kind: "range", sheetId, range: {start: coord, end: {row: 2, col: 1}}, fieldIds: ["group", "amount"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["group"], columnFieldIds: [], filters: [], grandTotalMode: "off",
      measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}});
  await commit(runtime, {kind: "conditionalFormat.create", sheetId: "sheet-2", definition: {ranges: [],
    scope: {kind: "pivotTableValues", pivotTableId: "pivot-1", measureId: "sum"},
    condition: {type: "formula", formula: "=B2>5"}, format: {bold: true}}});
  return runtime;
}
it("keeps first, later and region pivot-scoped formula formats equal", async () => {
  const runtime = await pivotFixture();
  expect(runtime.snapshot().sheet("sheet-2").conditionalFormats).toHaveLength(1);
  repeatedAndRegion(snapshot(runtime), "sheet-2", 1, 1, [plain, bold]);
});

it("keeps first, later and region structured-reference formula formats equal", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await commit(runtime, {kind: "cells.write", sheetId, writes: ["Amount", "2", "9"].map((input, row) => ({row, col: 0, input}))});
  await commit(runtime, {kind: "table.create", sheetId, name: "Sales", start: coord, end: {row: 2, col: 0}});
  await commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {
    ranges: [{start: {row: 1, col: 1}, end: {row: 2, col: 1}}], formulaAnchor: {row: 1, col: 1},
    condition: {type: "formula", formula: "=Sales[@Amount]>3"}, format: {bold: true}}});
  repeatedAndRegion(snapshot(runtime), sheetId, 1, 1, [plain, bold]);
});

it("retries construction over maxMaterializedCells on every call with the same limit", () => {
  const runtime = new WorkbookRuntime({}, () => {});
  const view = withRules(runtime, [rule({type: "formula", formula: "=1=1"})], {maxMaterializedCells: 2});
  for (let attempt = 0; attempt < 3; attempt++) {
    expect(() => view.format(sheetId, coord)).toThrow(new CalculationLimitError("maxMaterializedCells"));
  }
  expect(runtime.read().revision).toBe(0);
});

it("replays construction totals before cumulative read allocation on every call", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "5"}, {row: 1, col: 0, input: "5"}]});
  const view = withRules(runtime, [rule({type: "duplicateValues", operator: "duplicate"})], {maxMaterializedCells: 5});
  for (let attempt = 0; attempt < 3; attempt++) {
    expect(() => view.format(sheetId, coord)).toThrow(new CalculationLimitError("maxMaterializedCells"));
  }
});

it("replays binding construction expression steps on both format calls", async () => {
  const {runtime, bound} = await bindingFixture();
  const view = withRules(runtime, [bound], {maxExpressionSteps: 28});
  // Construction uses 21 steps; the read needs another 8, including on cache reuse.
  for (let attempt = 0; attempt < 2; attempt++) {
    expect(() => view.format(sheetId, coord)).toThrow(new CalculationLimitError("maxExpressionSteps"));
  }
});

it("keeps region allocation charged with cold and populated format preparation caches", () => {
  const runtime = new WorkbookRuntime({}, () => {});
  const view = snapshot(runtime, {maxMaterializedCells: 2});
  const range = {start: coord, end: {row: 1, col: 0}};
  // The two region entries fit alone, but preparing the blank sheet costs one more.
  for (let attempt = 0; attempt < 2; attempt++) {
    expect(() => view.formats(sheetId, range)).toThrow(new CalculationLimitError("maxMaterializedCells"));
  }
  expect(view.format(sheetId, coord)).toEqual(plain);
  for (let attempt = 0; attempt < 2; attempt++) {
    expect(() => view.formats(sheetId, range)).toThrow(new CalculationLimitError("maxMaterializedCells"));
  }
  expect(view.format(sheetId, coord)).toEqual(plain);
  expect(runtime.read().revision).toBe(0);
});

it("discards failed format construction so a single-cell read can recover", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await commit(runtime, {kind: "sheet.create", name: "Second"});
  const view = snapshot(runtime, {maxMaterializedCells: 4});
  expect(view.sheets.map(sheet => sheet.id)).toEqual(["sheet-1", "sheet-2"]);
  // Three region entries leave room for the first sheet, but not the second.
  expect(() => view.formats(sheetId, {start: coord, end: {row: 2, col: 0}}))
    .toThrow(new CalculationLimitError("maxMaterializedCells"));
  expect(view.format(sheetId, coord)).toEqual(plain);
  expect(view.format("sheet-2", coord)).toEqual(plain);
  expect(runtime.read().revision).toBe(1);
});

it("uses fresh budgets for binding resolves and repeats read-time limit failures", async () => {
  const {runtime, bound} = await bindingFixture();
  const fitting = withRules(runtime, [bound], {maxCellReads: 4});
  for (let attempt = 0; attempt < 3; attempt++) {
    expect(fitting.format(sheetId, coord)).toEqual(plain);
    expect(fitting.format(sheetId, {row: 1, col: 0})).toEqual(bold);
  }
  // Base cell + conditional target fit; membership scanning in binding.resolve does not.
  const limited = withRules(runtime, [bound], {maxCellReads: 2});
  for (let attempt = 0; attempt < 2; attempt++) {
    expect(() => limited.format(sheetId, coord)).toThrow(new CalculationLimitError("maxCellReads"));
  }
  expect(fitting.format(sheetId, {row: 1, col: 0})).toEqual(bold);
});

it("uses fresh budgets for pivot resolves and repeats read-time limit failures", async () => {
  const runtime = await pivotFixture();
  // Six layout cells are read during construction; each formula read needs four more.
  expect(runtime.read().state.calculation.pivots["pivot-1"].layout.cells).toHaveLength(6);
  const fitting = snapshot(runtime, {maxCellReads: 10});
  for (let attempt = 0; attempt < 3; attempt++) {
    expect(fitting.format("sheet-2", {row: 1, col: 1})).toEqual(plain);
    expect(fitting.format("sheet-2", {row: 2, col: 1})).toEqual(bold);
  }
  // Construction + base cell + conditional target fit; pivot.resolve membership does not.
  const limited = snapshot(runtime, {maxCellReads: 8});
  for (let attempt = 0; attempt < 2; attempt++) {
    expect(() => limited.format("sheet-2", {row: 1, col: 1})).toThrow(new CalculationLimitError("maxCellReads"));
  }
  expect(fitting.format("sheet-2", {row: 2, col: 1})).toEqual(bold);
});

it("lazily prepares many rules across sheets once for 1000 snapshot format calls", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  for (const name of ["Second", "Third", "Fourth"]) await commit(runtime, {kind: "sheet.create", name});
  const version = runtime.read(), state = version.state;
  const sheets = Object.fromEntries(Object.entries(state.document.sheets).map(([id, sheet]) => [id, {...sheet,
    conditionalFormats: Array.from({length: 40}, (_, index) => ({...rule({type: "formula", formula: "=1=1"}), id: `${id}-rule-${index}`, priority: index}))}]));
  expect(Object.keys(sheets)).toEqual(["sheet-1", "sheet-2", "sheet-3", "sheet-4"]);
  for (const sheet of Object.values(sheets)) expect(sheet.conditionalFormats).toHaveLength(40);
  const view = createWorkbookSnapshot({revision: version.revision, state: ownData({...state, document: {...state.document, sheets}})}, resolveCalculationLimits(), registry);
  const prepare = vi.spyOn(conditionalFormatting, "prepareConditionalFormatRules");
  try {
    expect(prepare).toHaveBeenCalledTimes(0);
    for (let index = 0; index < 1000; index++) expect(view.format(`sheet-${index % 4 + 1}`, coord)).toEqual(bold);
    expect(prepare).toHaveBeenCalledTimes(4);
    expect(view.formats(sheetId, {start: coord, end: coord})).toEqual([{row: 0, col: 0, ...bold}]);
    expect(prepare).toHaveBeenCalledTimes(4);
  } finally {prepare.mockRestore();}
});

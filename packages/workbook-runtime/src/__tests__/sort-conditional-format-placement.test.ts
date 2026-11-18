import {afterEach, expect, it} from "vitest";
import type {CellRange, ConditionalFormatCondition} from "@msheet/core/types";
import {resolvedColorHex} from "@msheet/core/colors";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime, type WorkbookCommand} from "../index";

const sheetId = "sheet-1", runtimes: WorkbookRuntime[] = [];
const area = (row: number, endRow = row, col = 0, endCol = col): CellRange =>
  ({start: {row, col}, end: {row: endRow, col: endCol}});
const options = {rows: 20, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
const sort = {kind: "range.sort" as const, sheetId, range: area(0, 3), hasHeaders: false,
  keys: [{kind: "value" as const, col: 0, order: "asc" as const}]};
afterEach(() => {for (const runtime of runtimes.splice(0)) runtime.dispose();});
function fixture() {const runtime = createWorkbookRuntime(options, () => {}); runtimes.push(runtime); return runtime;}
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const result = await runtime.execute(command);
  expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result));
  return result;
}
async function write(runtime: WorkbookRuntime, inputs: string[], col = 0) {
  await commit(runtime, {kind: "cells.write", sheetId, writes: inputs.map((input, row) => ({row, col, input}))});
}
async function cf(runtime: WorkbookRuntime, ranges: CellRange[], condition: ConditionalFormatCondition, formulaAnchor?: {row: number; col: number}) {
  await commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {ranges, condition,
    format: {italic: true}, ...(formulaAnchor ? {formulaAnchor} : {})}});
}
const rules = (runtime: WorkbookRuntime) => runtime.snapshot().document().sheets[sheetId].conditionalFormats;
const values = (runtime: WorkbookRuntime, rows = [0, 1, 2, 3]) => rows.map(row => runtime.snapshot().cell(sheetId, {row, col: 0})?.input);
const matches = (runtime: WorkbookRuntime, col = 0, rows = [0, 1, 2, 3]) => rows.map(row => runtime.snapshot().format(sheetId, {row, col}).format?.italic === true);
async function sortAndReplay(runtime: WorkbookRuntime, count: number, expected: (string | undefined)[], command: WorkbookCommand = sort) {
  // Ordinary rules retain identity; Pivot-scoped coverage may change on automatic refresh.
  const before = runtime.snapshot(), original = rules(runtime), bytes = JSON.stringify(original);
  const beforeFormats = before.formats(sheetId, area(0, 5, 0, 3));
  expect(beforeFormats).toHaveLength(24);
  expect(original).toHaveLength(count);
  const result = await commit(runtime, command), after = runtime.snapshot();
  expect(values(runtime, expected.map((_, row) => row))).toEqual(expected);
  expect(rules(runtime)).toBe(original);
  expect(JSON.stringify(rules(runtime))).toBe(bytes); // Includes ranges, condition, bindings, anchor and priority.
  const afterFormats = after.formats(sheetId, area(0, 5, 0, 3));
  expect(afterFormats).toHaveLength(24);
  await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
  expect(runtime.snapshot().formats(sheetId, area(0, 5, 0, 3))).toEqual(beforeFormats);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after.document());
  expect(runtime.snapshot().formats(sheetId, area(0, 5, 0, 3))).toEqual(afterFormats);
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after.document())), options, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  runtimes.push(loaded.runtime);
  expect(loaded.runtime.snapshot().document()).toEqual(after.document());
  expect(values(loaded.runtime, expected.map((_, row) => row))).toEqual(expected);
  expect(loaded.runtime.snapshot().formats(sheetId, area(0, 5, 0, 3))).toEqual(afterFormats);
}

it("cfsort P1 keeps the two Excel expression rules at A1 and A3 through history and native reload", async () => {
  const runtime = fixture(); await write(runtime, ["c", "d", "b", "e"]);
  await cf(runtime, [area(0)], {type: "formula", formula: "=LEN(A1)>0"});
  await cf(runtime, [area(2)], {type: "formula", formula: '=A3<>""'});
  await sortAndReplay(runtime, 2, ["b", "c", "d", "e"]);
  expect(rules(runtime)?.map(rule => ({ranges: rule.ranges, condition: rule.condition, formulaAnchor: rule.formulaAnchor}))).toEqual([
    {ranges: [area(0)], condition: {type: "formula", formula: "=LEN(A1)>0"}, formulaAnchor: {row: 0, col: 0}},
    {ranges: [area(2)], condition: {type: "formula", formula: '=A3<>""'}, formulaAnchor: {row: 2, col: 0}},
  ]);
  expect(matches(runtime)).toEqual([true, false, true, false]);
});

it("cfsort P2 retains =B1>0 over A1:A4 and evaluates against stationary B values", async () => {
  const runtime = fixture(); await write(runtime, ["d", "c", "b", "a"]);
  // Only A sorts: B1:B4 stays 1,0,-1,2, so A1 and A4 match both before and after.
  await write(runtime, ["1", "0", "-1", "2"], 1);
  await cf(runtime, [area(0, 3)], {type: "formula", formula: "=B1>0"});
  expect(matches(runtime)).toEqual([true, false, false, true]);
  await sortAndReplay(runtime, 1, ["a", "b", "c", "d"]);
  expect(matches(runtime)).toEqual([true, false, false, true]);
});

it("cfsort P3 moves direct bold with c to A2 while the LEN rule stays at A1", async () => {
  const runtime = fixture(); await write(runtime, ["c", "d", "b", "e"]);
  await commit(runtime, {kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {bold: true}}]});
  await cf(runtime, [area(0)], {type: "formula", formula: "=LEN(A1)>0"});
  await sortAndReplay(runtime, 1, ["b", "c", "d", "e"]);
  expect([0, 1, 2, 3].map(row => runtime.snapshot().cell(sheetId, {row, col: 0})?.format?.bold)).toEqual([undefined, true, undefined, undefined]);
  expect(matches(runtime)).toEqual([true, false, false, false]);
});

it("cfsort B retains extending, crossing, outside relative and absolute Excel rules", async () => {
  const runtime = fixture(); await write(runtime, ["c", "d", "b", "e"]);
  await commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {ranges: [area(0, 5)],
    condition: {type: "formula", formula: "=LEN(A1)>0"}, format: {bold: true}}});
  await cf(runtime, [area(0, 3, 2)], {type: "formula", formula: '=A1="b"'});
  await cf(runtime, [area(0, 0, 3)], {type: "formula", formula: '=$A$1="b"'});
  await commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {ranges: [area(2, 4, 0, 1)],
    condition: {type: "formula", formula: "=TRUE"}, format: {underline: true}}});
  expect(matches(runtime, 2)).toEqual([false, false, true, false]);
  expect(matches(runtime, 3)).toEqual([false, false, false, false]);
  await sortAndReplay(runtime, 4, ["b", "c", "d", "e"]);
  expect(matches(runtime, 2)).toEqual([true, false, false, false]);
  expect(matches(runtime, 3)).toEqual([true, false, false, false]);
  expect([0, 1, 2, 3, 4, 5].map(row => runtime.snapshot().format(sheetId, {row, col: 0}).format?.bold === true)).toEqual([true, true, true, true, false, false]);
  expect([0, 1, 2, 3, 4, 5].map(row => runtime.snapshot().format(sheetId, {row, col: 1}).format?.underline === true)).toEqual([false, false, true, true, true, false]);
});

it("table.sort retains a structurally bound [@Amount] rule by reference while moving body values", async () => {
  const runtime = fixture(); await write(runtime, ["Amount", "3", "9", "1", "7"]);
  await commit(runtime, {kind: "table.create", sheetId, ...area(0, 4), name: "Amounts"});
  await write(runtime, ["Threshold", "5", "5", "5", "5", "5"], 1);
  await cf(runtime, [area(1, 4)], {type: "formula", formula: "=[@Amount]>B2"});
  // Shifting only B materializes nonuniform programs without changing the table.
  await commit(runtime, {kind: "range.shiftCells", sheetId, axis: "row", operation: "insert", range: area(2, 2, 1)});
  expect(rules(runtime)).toHaveLength(1);
  expect(rules(runtime)![0].formulaBindings).toHaveLength(1);
  expect(rules(runtime)![0].formulaBindings![0].bindings).toHaveLength(2);
  await sortAndReplay(runtime, 1, ["Amount", "1", "3", "7", "9"], {kind: "table.sort", tableId: "table-1", keys: sort.keys});
  expect(matches(runtime, 0, [1, 2, 3, 4])).toEqual([false, false, true, true]);
});

it("filter-header range sort retains distinct body-cell rules when it updates filter metadata", async () => {
  const runtime = fixture(); await write(runtime, ["Header", "c", "a", "b"]);
  await cf(runtime, [area(1)], {type: "formula", formula: "=LEN(A2)>0"});
  await cf(runtime, [area(3)], {type: "formula", formula: "=LEN(A4)>0"});
  await commit(runtime, {kind: "filter.set", target: {kind: "range", sheetId}, range: area(0, 3), hasHeaders: true, criteria: {}});
  await sortAndReplay(runtime, 2, ["Header", "a", "b", "c"], {...sort, hasHeaders: true});
  expect(Object.values(runtime.snapshot().document().sheets[sheetId].filters!)).toHaveLength(1);
  expect(Object.values(runtime.snapshot().document().sheets[sheetId].filters!)[0].sort).toEqual({kind: "value", col: 0, order: "asc"});
  expect(matches(runtime)).toEqual([false, true, false, true]);
});

it("already sorted values with distinct per-row CF return unchanged without history", async () => {
  const runtime = fixture(); await write(runtime, ["a", "b", "c", "d"]);
  await cf(runtime, [area(0)], {type: "formula", formula: "=LEN(A1)>0"});
  await cf(runtime, [area(2)], {type: "formula", formula: '=A3<>""'});
  const before = runtime.snapshot(); expect(rules(runtime)).toHaveLength(2);
  const result = await runtime.execute(sort);
  expect(result.status).toBe("unchanged"); expect(result).not.toHaveProperty("commit");
  expect(runtime.snapshot()).toBe(before);
});

it("conditional red-first sort of identical x values returns unchanged without history", async () => {
  const runtime = fixture(); await write(runtime, ["x", "x", "x", "x"]);
  await commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {ranges: [area(2)],
    condition: {type: "formula", formula: '=A3<>""'}, format: {bgColor: "#ff0000"}}});
  const before = runtime.snapshot(); expect(rules(runtime)).toHaveLength(1);
  const result = await runtime.execute({...sort, keys: [{kind: "color", col: 0, target: "bgColor", color: "#ff0000"}]});
  expect(result.status).toBe("unchanged");
  expect(result).not.toHaveProperty("commit");
  expect(runtime.snapshot()).toBe(before);
  expect(values(runtime)).toEqual(["x", "x", "x", "x"]);
});

it("filter-header value sort settles active conditional red filtering at the unchanged rule position", async () => {
  const runtime = fixture(); await write(runtime, ["Header", "c", "d", "b", "e"]);
  await commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {ranges: [area(3)],
    condition: {type: "formula", formula: '=A4="b"'}, format: {bgColor: "#ff0000"}}});
  const criteria = {0: {type: "color" as const, target: "bgColor" as const, color: "#ff0000"}};
  await commit(runtime, {kind: "filter.set", target: {kind: "range", sheetId}, range: area(0, 4), hasHeaders: true, criteria});
  expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual({1: true, 2: true, 4: true});
  const original = rules(runtime); expect(original).toHaveLength(1);
  await commit(runtime, {...sort, range: area(0, 4), hasHeaders: true});
  expect(values(runtime, [0, 1, 2, 3, 4])).toEqual(["Header", "c", "d", "b", "e"]);
  expect(rules(runtime)).toBe(original);
  const filters = Object.values(runtime.snapshot().sheet(sheetId).filters);
  expect(filters).toHaveLength(1);
  expect(filters[0].criteria).toEqual(criteria);
  expect(filters[0].sort).toEqual({kind: "value", col: 0, order: "asc"});
  // Only A4 is visible; b and its red rule stay at A4.
  expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual({1: true, 2: true, 4: true});
});

it("sort refresh merges same-sheet Pivot groups and rederives scoped G2:G3 coverage while ordinary rules keep their bytes", async () => {
  const runtime = fixture();
  await write(runtime, ["Group", "=D1", "1"]);
  await write(runtime, ["Amount", "3", "7"], 1);
  await write(runtime, ["2", "1"], 3);
  await commit(runtime, {kind: "pivot.create", name: "Sales", sheetId, anchor: {row: 0, col: 5},
    source: {kind: "range", sheetId, range: area(0, 2, 0, 1), fieldIds: ["group", "amount"], refreshPolicy: "onSourceChange"},
    definition: {rowFieldIds: ["group"], columnFieldIds: [], filters: [],
      measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}});
  await cf(runtime, [area(0, 1, 3)], {type: "formula", formula: "=D1>0"});
  await cf(runtime, [area(2)], {type: "cellValue", operator: "greaterThan", value: 0});
  const scope = {kind: "pivotTableValues" as const, pivotTableId: "pivot-1", measureId: "sum"};
  await commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {ranges: [], scope,
    condition: {type: "cellValue", operator: "greaterThan", value: 0}, format: {bold: true}}});
  const original = rules(runtime)!; expect(original).toHaveLength(3);
  const ordinaryBytes = JSON.stringify(original.slice(0, 2));
  expect(original[2].scope).toEqual(scope);
  expect(original[2].ranges).toEqual([area(1, 3, 6)]);
  expect([1, 2, 3].map(row => runtime.snapshot().cell(sheetId, {row, col: 6})?.value)).toEqual([
    {kind: "number", value: 3}, {kind: "number", value: 7}, {kind: "number", value: 10},
  ]);
  await commit(runtime, {...sort, range: area(0, 1, 3), keys: [{kind: "value", col: 3, order: "asc"}]});
  expect([0, 1].map(row => runtime.snapshot().cell(sheetId, {row, col: 3})?.input)).toEqual(["1", "2"]);
  const after = rules(runtime)!; expect(after).toHaveLength(3);
  expect(JSON.stringify(after.slice(0, 2))).toBe(ordinaryBytes);
  expect(after[2].scope).toEqual(scope);
  // =D1 and literal 1 now form one group: sum 10 at G2, grand total 10 at G3.
  // These are the refreshed Pivot's only measure cells, deriving coverage G2:G3.
  expect([1, 2, 3].map(row => runtime.snapshot().cell(sheetId, {row, col: 6})?.value)).toEqual([
    {kind: "number", value: 10}, {kind: "number", value: 10}, undefined,
  ]);
  expect(after[2].ranges).toEqual([area(1, 2, 6)]);
});

const families: {name: string; ranges: CellRange[]; condition: ConditionalFormatCondition; anchor?: {row: number; col: number}; expected: boolean[]}[] = [
  {name: "cfsort c cell-value greater than 5 at A3", ranges: [area(2)], condition: {type: "cellValue", operator: "greaterThan", value: 5}, expected: [false, false, true, false]},
  // Range-statistic and color-scale placement is inferred from range-level CF ownership, not an Excel literal.
  {name: "inferred top values extending past sort", ranges: [area(0, 5)], condition: {type: "rankedValues", direction: "top", mode: "count", value: 2}, expected: [false, false, true, true]},
  {name: "relative expression with explicit anchor", ranges: [area(2, 3)], condition: {type: "formula", formula: "=A3>5"}, anchor: {row: 2, col: 0}, expected: [false, false, true, true]},
  {name: "whole column A:A", ranges: [area(0, 1048575)], condition: {type: "cellValue", operator: "greaterThan", value: 5}, expected: [false, false, true, true]},
  {name: "whole row 3:3 inside sorted body", ranges: [area(2, 2, 0, 16383)], condition: {type: "cellValue", operator: "greaterThan", value: 5}, expected: [false, false, true, false]},
];
it.each(families)("retains $name byte-identically and evaluates at its position", async ({ranges, condition, anchor, expected}) => {
  const runtime = fixture(); await write(runtime, ["3", "9", "1", "7"]);
  await cf(runtime, ranges, condition, anchor);
  await sortAndReplay(runtime, 1, ["1", "3", "7", "9"]);
  expect(matches(runtime)).toEqual(expected);
});

it("inferred color-scale placement invalidates cached colors even with the same rules reference", async () => {
  const runtime = fixture(); await write(runtime, ["3", "9", "1", "7"]);
  await cf(runtime, [area(0, 3)], {type: "colorScale", minColor: "#ff0000", maxColor: "#00ff00"});
  const colors = () => [0, 1, 2, 3].map(row => resolvedColorHex(runtime.snapshot().format(sheetId, {row, col: 0}).format!.bgColor!));
  expect(colors()).toEqual(["#bf4000", "#00ff00", "#ff0000", "#40bf00"]);
  await sortAndReplay(runtime, 1, ["1", "3", "7", "9"]);
  expect(colors()).toEqual(["#ff0000", "#bf4000", "#40bf00", "#00ff00"]);
});

it("sort by conditional red reads pre-sort keys, moves b to A1 and leaves red on A3 with exact undo", async () => {
  const runtime = fixture(); await write(runtime, ["c", "d", "b", "e"]);
  await commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {ranges: [area(2)],
    condition: {type: "formula", formula: '=A3<>""'}, format: {bgColor: "#ff0000"}}});
  const colors = () => [0, 1, 2, 3].map(row => {
    const color = runtime.snapshot().format(sheetId, {row, col: 0}).format?.bgColor;
    return color ? resolvedColorHex(color) : null;
  });
  expect(colors()).toEqual([null, null, "#ff0000", null]);
  await sortAndReplay(runtime, 1, ["b", "c", "d", "e"], {...sort, keys: [{kind: "color", col: 0, target: "bgColor", color: "#ff0000"}]});
  expect(colors()).toEqual([null, null, "#ff0000", null]);
});

it("sort by conditional red font moves b to A1 while the same rules leave red font on A3", async () => {
  const runtime = fixture(); await write(runtime, ["c", "d", "b", "e"]);
  await commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {ranges: [area(2)],
    condition: {type: "formula", formula: '=A3<>""'}, format: {textColor: "#ff0000"}}});
  const colors = () => [0, 1, 2, 3].map(row => {
    const color = runtime.snapshot().format(sheetId, {row, col: 0}).format?.textColor;
    return color ? resolvedColorHex(color) : null;
  });
  expect(colors()).toEqual(["#000000", "#000000", "#ff0000", "#000000"]);
  await sortAndReplay(runtime, 1, ["b", "c", "d", "e"], {...sort, keys: [{kind: "color", col: 0, target: "textColor", color: "#ff0000"}]});
  expect(colors()).toEqual(["#000000", "#000000", "#ff0000", "#000000"]);
});


it("afsort publishes changed conditional filter membership and SUBTOTAL together after the permutation", async () => {
  const runtime = fixture();
  await write(runtime, ["Header", "e", "c", "a", "b"]);
  await write(runtime, ["Amount", "10", "20", "30", "40"], 1);
  await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 0, col: 3, input: "=SUBTOTAL(9,B2:B5)"}]});
  await commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {
    ranges: [area(1), area(3)], condition: {type: "formula", formula: '=$A$2="e"'}, format: {bgColor: "#ff0000"},
  }});
  await commit(runtime, {kind: "filter.set", target: {kind: "range", sheetId}, range: area(0, 4, 0, 1), hasHeaders: true,
    criteria: {0: {type: "color", target: "bgColor", color: "#ff0000"}}});
  expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual({2: true, 4: true});
  expect(runtime.snapshot().cell(sheetId, {row: 0, col: 3})?.value).toEqual({kind: "number", value: 40});
  const observed: unknown[] = [];
  runtime.subscribe(() => observed.push({
    inputs: values(runtime, [0, 1, 2, 3, 4]),
    amounts: [1, 2, 3, 4].map(row => runtime.snapshot().cell(sheetId, {row, col: 1})?.value),
    filtered: runtime.snapshot().sheet(sheetId).filteredRows,
    subtotal: runtime.snapshot().cell(sheetId, {row: 0, col: 3})?.value,
  }));
  await commit(runtime, {...sort, range: area(0, 4, 0, 1), hasHeaders: true});
  // Visible e/10 and a/30 swap; A2=a disables both stationary red rules.
  expect(observed).toEqual([{inputs: ["Header", "a", "c", "e", "b"], amounts: [
    {kind: "number", value: 30}, {kind: "number", value: 20}, {kind: "number", value: 10}, {kind: "number", value: 40},
  ], filtered: {1: true, 2: true, 3: true, 4: true}, subtotal: {kind: "number", value: 0}}]);
});

import type {WorksheetFilterCriterion} from "@msheet/core/types";
import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";

const sheetId = "sheet-1", plainId = "sheet-2";
const range = {start: {row: 0, col: 0}, end: {row: 5, col: 1}};
const target = {kind: "range" as const, sheetId};
const x = {1: {type: "equals" as const, value: "x"}};
const all = {1: {type: "notEquals" as const, value: "zz"}};
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const result = await runtime.execute(command);
  expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result));
  return result.commit.history;
}
const hide = (runtime: WorkbookRuntime, rows: number[], id = sheetId, hidden = true) =>
  commit(runtime, {kind: "sheet.setAxisVisibility", sheetId: id, axis: "row", writes: rows.map(index => ({index, hidden}))});
const filter = (runtime: WorkbookRuntime, criteria: Record<number, WorksheetFilterCriterion> = x, table = false) => commit(runtime, {kind: "filter.set",
  target: table ? {kind: "table", sheetId, tableId: "table-1"} : target, ...(table ? {} : {range, hasHeaders: true}), criteria});
function values(runtime: WorkbookRuntime, expected: number[], id = sheetId, startCol = 3) {
  expect(expected).toHaveLength(2);
  expect([startCol, startCol + 1].map(col => runtime.snapshot().cell(id, {row: 0, col})?.value))
    .toEqual(expected.map(value => ({kind: "number", value})));
}
async function fixture() {
  const runtime = createWorkbookRuntime({rows: 30, cols: 12, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  await commit(runtime, {kind: "sheet.rename", sheetId, name: "Filtered"});
  await commit(runtime, {kind: "cells.write", sheetId, writes: [
    ...[["K", "T"], ["1", "x"], ["2", "y"], ["4", "x"], ["8", "y"], ["16", "x"]]
      .flatMap((row, r) => row.map((input, col) => ({row: r, col, input}))),
    {row: 7, col: 0, input: "100"},
    {row: 0, col: 3, input: "=SUBTOTAL(9,A2:A6)"}, {row: 0, col: 4, input: "=SUBTOTAL(9,A2:A8)"},
    {row: 0, col: 5, input: "=SUBTOTAL(109,A2:A6)"}, {row: 0, col: 6, input: "=AGGREGATE(9,4,A2:A8)"},
  ]});
  return runtime;
}
function reload(runtime: WorkbookRuntime, expected: number[], id = sheetId, startCol = 3) {
  const document = runtime.snapshot().document();
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(document)), {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(loaded.message);
  try {expect(loaded.runtime.snapshot().document()).toEqual(document); values(loaded.runtime, expected, id, startCol);}
  finally {loaded.runtime.dispose();}
}
async function transition(runtime: WorkbookRuntime, command: WorkbookCommand, before: number[], after: number[], id = sheetId, startCol = 3) {
  values(runtime, before, id, startCol);
  const previous = runtime.snapshot().document();
  const history = await commit(runtime, command), next = runtime.snapshot().document();
  values(runtime, after, id, startCol); reload(runtime, after, id, startCol);
  expect((await runtime.restore(history, "undo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(previous); values(runtime, before, id, startCol); reload(runtime, before, id, startCol);
  expect((await runtime.restore(history, "redo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(next); values(runtime, after, id, startCol); reload(runtime, after, id, startCol);
}

it("S0-S3 and T1-T3: active criteria govern every hidden row, including outside the body", async () => {
  const runtime = await fixture();
  try {
    values(runtime, [31, 131]); // S0
    await hide(runtime, [3]); values(runtime, [31, 131]); // S1
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 5})?.value).toEqual({kind: "number", value: 27});
    await hide(runtime, [3], sheetId, false);
    await filter(runtime); values(runtime, [21, 121]); // S2; E additionally contains A8=100.
    await hide(runtime, [3]); values(runtime, [17, 117]); // S3
    await filter(runtime, all); await hide(runtime, [3]); values(runtime, [27, 127]); // T1
    expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual({});
    await filter(runtime, {}); await hide(runtime, [3, 7]); values(runtime, [31, 131]); // T2
    await filter(runtime); await hide(runtime, [3]); values(runtime, [17, 17]); reload(runtime, [17, 17]); // T3
    expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual({2: true, 4: true});
    expect(runtime.snapshot().sheet(sheetId).hiddenRows).toEqual({3: true, 7: true});
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 6})?.value).toEqual({kind: "number", value: 131});
  } finally {runtime.dispose();}
});

it("T5-T9: table criteria, removal, prior hiding and criteria clearing use the same rule", async () => {
  const runtime = await fixture();
  try {
    await commit(runtime, {kind: "table.create", sheetId, ...range});
    await filter(runtime, x, true); await hide(runtime, [3, 7]); values(runtime, [17, 17]); // T5
    await filter(runtime, {}, true); await hide(runtime, [3]); values(runtime, [31, 131]); // T6
    await commit(runtime, {kind: "filter.remove", target: {kind: "table", sheetId, tableId: "table-1"}});
    await filter(runtime); await commit(runtime, {kind: "filter.remove", target}); await hide(runtime, [3]); values(runtime, [31, 131]); // T7
    await hide(runtime, [3], sheetId, false);
    await filter(runtime); values(runtime, [21, 21]); // T8: row 8 was hidden before filtering.
    await filter(runtime, {}); values(runtime, [31, 131]); reload(runtime, [31, 131]); // T9
  } finally {runtime.dispose();}
});

it("T4/T4b: referenced sheet mode controls cross-sheet formulas and empty-snapshot flips recalculate", async () => {
  const runtime = await fixture();
  try {
    await commit(runtime, {kind: "sheet.create", name: "Plain"});
    await commit(runtime, {kind: "cells.write", sheetId: plainId, writes: [
      ...["1", "2", "4", "8", "16"].map((input, i) => ({row: i + 1, col: 0, input})),
      {row: 0, col: 3, input: "=SUBTOTAL(9,Filtered!A2:A6)"}, {row: 0, col: 4, input: "=SUBTOTAL(9,Filtered!A2:A8)"},
    ]});
    await hide(runtime, [3], plainId);
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 0, col: 8, input: "=SUBTOTAL(9,Plain!A2:A6)"}]});
    await filter(runtime); await hide(runtime, [3, 7]);
    values(runtime, [17, 17], plainId); // T4
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 8})?.value).toEqual({kind: "number", value: 31}); // T4b
    await filter(runtime, {}); values(runtime, [31, 131], plainId);
    await transition(runtime, {kind: "filter.set", target, criteria: all}, [31, 131], [31, 31], plainId);
    await transition(runtime, {kind: "filter.set", target, criteria: {}}, [31, 31], [31, 131], plainId);
  } finally {runtime.dispose();}
});

it.each(["clear", "remove"] as const)("empty-to-empty mode %s gives 127 → 131 with exact history and strict reload", async operation => {
  const runtime = await fixture();
  try {
    await hide(runtime, [7]);
    await transition(runtime, {kind: "filter.set", target, range, hasHeaders: true, criteria: all}, [31, 131], [31, 31]);
    await hide(runtime, [7], sheetId, false); await hide(runtime, [3]); values(runtime, [27, 127]);
    expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual({});
    await transition(runtime, operation === "clear" ? {kind: "filter.set", target, criteria: {}} : {kind: "filter.remove", target}, [27, 127], [31, 131]);
    expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual({});
  } finally {runtime.dispose();}
});

it("deleting the criterion column flips mode with an empty snapshot, history and strict reload", async () => {
  const runtime = await fixture();
  try {
    await hide(runtime, [7]); await filter(runtime, all); values(runtime, [31, 31]);
    const before = runtime.snapshot().document();
    const history = await commit(runtime, {kind: "sheet.spliceAxis", sheetId, axis: "column", operation: "delete", index: 1, count: 1});
    const after = runtime.snapshot().document();
    values(runtime, [31, 131], sheetId, 2); reload(runtime, [31, 131], sheetId, 2);
    expect((await runtime.restore(history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(before); values(runtime, [31, 31]); reload(runtime, [31, 31]);
    expect((await runtime.restore(history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(after); values(runtime, [31, 131], sheetId, 2); reload(runtime, [31, 131], sheetId, 2);
  } finally {runtime.dispose();}
});

it("hiding table headers clears empty-snapshot mode with history and strict reload", async () => {
  const runtime = await fixture();
  try {
    await commit(runtime, {kind: "table.create", sheetId, ...range}); await hide(runtime, [7]); await filter(runtime, all, true);
    await transition(runtime, {kind: "table.setStyle", tableId: "table-1", options: {showHeaderRow: false}}, [31, 31], [31, 131]);
    expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual({});
    expect(runtime.snapshot().document().tables["table-1"].filter).toBeUndefined();
  } finally {runtime.dispose();}
});

it("manual hiding outside the body recalculates only in mode; collapsed groups are skipped in mode (inferred)", async () => {
  const runtime = await fixture();
  try {
    await hide(runtime, [7]); values(runtime, [31, 131]); await hide(runtime, [7], sheetId, false);
    await filter(runtime); values(runtime, [21, 121]);
    await transition(runtime, {kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 7, hidden: true}]}, [21, 121], [21, 21]);
    await commit(runtime, {kind: "outline.create", sheetId, axis: "row", start: 3, end: 3, collapsed: true});
    expect(runtime.snapshot().sheet(sheetId).rowGroups).toHaveLength(1);
    values(runtime, [17, 17]); reload(runtime, [17, 17]);
  } finally {runtime.dispose();}
});

it("validation SUBTOTAL(9) uses T3 mode and publishes accepted/rejected edits", async () => {
  const runtime = await fixture();
  try {
    await filter(runtime); await hide(runtime, [3, 7]);
    await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {
      ranges: [{start: {row: 10, col: 0}, end: {row: 10, col: 0}}],
      condition: {kind: "customFormula", formulaAnchor: {row: 10, col: 0}, formula: "=SUBTOTAL(9,$A$2:$A$8)=A11"}, allowBlank: false, invalidBehavior: "reject",
    }});
    expect(runtime.snapshot().sheet(sheetId).dataValidationRules).toHaveLength(1);
    const before = runtime.snapshot();
    expect(await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 10, col: 0, input: "117"}]})).toMatchObject({status: "rejected", code: "dataValidation"});
    expect(runtime.snapshot()).toBe(before);
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 10, col: 0, input: "17"}]});
    expect(runtime.snapshot().cell(sheetId, {row: 10, col: 0})?.value).toEqual({kind: "number", value: 17});
    await filter(runtime, {});
    expect(runtime.snapshot().sheet(sheetId).hiddenRows).toEqual({7: true});
    expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual({});
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 10, col: 0, input: "131"}]});
    expect(runtime.snapshot().cell(sheetId, {row: 10, col: 0})?.value).toEqual({kind: "number", value: 131});
  } finally {runtime.dispose();}
});

it("CF SUBTOTAL(9) uses the different referenced sheet's T3 mode", async () => {
  const runtime = await fixture();
  try {
    await filter(runtime); await hide(runtime, [3, 7]); await commit(runtime, {kind: "sheet.create", name: "Plain"});
    await commit(runtime, {kind: "conditionalFormat.create", sheetId: plainId, definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}],
      condition: {type: "formula", formula: "=SUBTOTAL(9,Filtered!$A$2:$A$8)=17"}, format: {bgColor: "#0000ff"},
    }});
    expect(runtime.snapshot().sheet(plainId).conditionalFormats).toHaveLength(1);
    expect(runtime.snapshot().format(plainId, {row: 0, col: 0}).format).toMatchObject({bgColor: {hex: "#0000ff"}});
    await filter(runtime, {});
    expect(runtime.snapshot().sheet(sheetId).hiddenRows).toEqual({7: true});
    expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual({});
    values(runtime, [31, 131]);
    expect(runtime.snapshot().sheet(plainId).conditionalFormats).toHaveLength(1);
    expect(runtime.snapshot().format(plainId, {row: 0, col: 0}).format?.bgColor).toBeUndefined();
  } finally {runtime.dispose();}
});

it("CF SUBTOTAL(9) stops matching when empty-snapshot criteria clear with row 8 still hidden", async () => {
  const runtime = await fixture();
  try {
    await hide(runtime, [7]); await filter(runtime, all);
    await commit(runtime, {kind: "sheet.create", name: "Plain"});
    await commit(runtime, {kind: "conditionalFormat.create", sheetId: plainId, definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}],
      condition: {type: "formula", formula: "=SUBTOTAL(9,Filtered!$A$2:$A$8)=31"}, format: {bgColor: "#0000ff"},
    }});
    expect(runtime.snapshot().sheet(plainId).conditionalFormats).toHaveLength(1);
    expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual({}); values(runtime, [31, 31]);
    expect(runtime.snapshot().format(plainId, {row: 0, col: 0}).format).toMatchObject({bgColor: {hex: "#0000ff"}});
    await filter(runtime, {});
    expect(runtime.snapshot().sheet(sheetId).hiddenRows).toEqual({7: true});
    expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual({}); values(runtime, [31, 131]);
    expect(runtime.snapshot().sheet(plainId).conditionalFormats).toHaveLength(1);
    expect(runtime.snapshot().format(plainId, {row: 0, col: 0}).format?.bgColor).toBeUndefined();
  } finally {runtime.dispose();}
});

it.each([false, true])("visible copy and SUBTOTAL agree through empty-snapshot mode flips (table=%s)", async table => {
  const runtime = await fixture();
  const selected = {start: {row: 1, col: 0}, end: {row: 7, col: 0}};
  try {
    if (table) await commit(runtime, {kind: "table.create", sheetId, ...range});
    await filter(runtime, {}, table); await hide(runtime, [7]);
    const plain = runtime.snapshot().captureRange(sheetId, selected, {visibleCellsInFilterMode: true});
    expect(plain.rows).toBe(7); expect(plain.visibleSource).toBeUndefined(); values(runtime, [31, 131]);
    await filter(runtime, all, table);
    const filtered = runtime.snapshot().captureRange(sheetId, selected, {visibleCellsInFilterMode: true});
    expect(filtered.rows).toBe(6); expect(filtered.cols).toBe(1); values(runtime, [31, 31]);
    await commit(runtime, {kind: "range.paste", source: filtered, targetSheetId: sheetId, targetStart: {row: 12, col: 0}});
    expect([12, 13, 14, 15, 16, 17].map(row => runtime.snapshot().cell(sheetId, {row, col: 0})?.value ?? null))
      .toEqual([{kind: "number", value: 1}, {kind: "number", value: 2}, {kind: "number", value: 4}, {kind: "number", value: 8}, {kind: "number", value: 16}, null]);
    await filter(runtime, {}, table);
    const cleared = runtime.snapshot().captureRange(sheetId, selected, {visibleCellsInFilterMode: true});
    expect(cleared.rows).toBe(7); expect(cleared.visibleSource).toBeUndefined(); values(runtime, [31, 131]);
  } finally {runtime.dispose();}
});

it.each([
  {limit: 20, nine: {kind: "error", type: "#CALC!"}},
  {limit: 21, nine: {kind: "number", value: 31}},
])("filter-mode SUBTOTAL charges hidden-row reads plus one mode query per area (maxCellReads=$limit)", async ({limit, nine}) => {
  const options = {rows: 15, cols: 8, formulaFunctionPacks: FORMULA_FUNCTION_PACKS, calculationLimits: {maxCellReads: limit}};
  const runtime = createWorkbookRuntime(options, () => {});
  try {
    await commit(runtime, {kind: "cells.write", sheetId, writes: [["K", "T"], ["1", "x"], ["2", "y"], ["4", "x"], ["8", "y"], ["16", "x"]]
      .flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
    await filter(runtime, all);
    await commit(runtime, {kind: "cells.write", sheetId, writes: [
      {row: 0, col: 3, input: "=SUBTOTAL(9,A2:A6)"}, {row: 0, col: 4, input: "=SUBTOTAL(109,A2:A6)"},
    ]});
    expect([3, 4].map(col => runtime.snapshot().cell(sheetId, {row: 0, col})?.value)).toEqual([nine, {kind: "number", value: 31}]);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(runtime.snapshot().document())), options, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    try {expect([3, 4].map(col => loaded.runtime.snapshot().cell(sheetId, {row: 0, col})?.value)).toEqual([nine, {kind: "number", value: 31}]);}
    finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

it("T1-style sheet-wide mode alone activates 131 → 127 with history and strict reload", async () => {
  const runtime = await fixture();
  try {
    await hide(runtime, [3]);
    // The criterion body ends above row 4 so applying it preserves the manual
    // hide. Only mode changes; both snapshot unions remain empty.
    await transition(runtime, {kind: "filter.set", target, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, hasHeaders: true, criteria: all}, [31, 131], [27, 127]);
    expect(runtime.snapshot().sheet(sheetId).hiddenRows).toEqual({3: true});
    expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual({});
    await transition(runtime, {kind: "filter.set", target, criteria: {}}, [27, 127], [31, 131]);
    expect(runtime.snapshot().sheet(sheetId).hiddenRows).toEqual({3: true});
    expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual({});
  } finally {runtime.dispose();}
});

it("first Apply uses pre-mode criterion values; Reapply uses published values, with exact history and strict reload", async () => {
  const runtime = createWorkbookRuntime({rows: 15, cols: 8, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  function assertState(book: WorkbookRuntime, total: number, filteredRows: Record<number, boolean>) {
    expect(book.snapshot().cell(sheetId, {row: 1, col: 1})?.value).toEqual({kind: "number", value: total});
    expect(book.snapshot().sheet(sheetId).filteredRows).toEqual(filteredRows);
    expect(book.snapshot().sheet(sheetId).hiddenRows).toEqual({7: true});
  }
  function strictReload(total: number, filteredRows: Record<number, boolean>) {
    const document = runtime.snapshot().document();
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(document)), {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {expect(loaded.runtime.snapshot().document()).toEqual(document); assertState(loaded.runtime, total, filteredRows);}
    finally {loaded.runtime.dispose();}
  }
  try {
    await commit(runtime, {kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "K"}, {row: 0, col: 1, input: "T"},
      ...["a", "b", "c", "d", "e"].map((input, i) => ({row: i + 1, col: 0, input})),
      {row: 1, col: 1, input: "=SUBTOTAL(9,A8)"},
      ...["1", "2", "3", "4"].map((input, i) => ({row: i + 2, col: 1, input})),
      {row: 7, col: 0, input: "100"},
    ]});
    await hide(runtime, [7]); assertState(runtime, 100, {}); strictReload(100, {});
    const before = runtime.snapshot().document();
    const applyHistory = await filter(runtime, {1: {type: "greaterThan", value: 0}});
    const applied = runtime.snapshot().document();
    assertState(runtime, 0, {}); strictReload(0, {});
    expect((await runtime.restore(applyHistory, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(before); assertState(runtime, 100, {}); strictReload(100, {});
    expect((await runtime.restore(applyHistory, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(applied); assertState(runtime, 0, {}); strictReload(0, {});
    const reapplyHistory = await commit(runtime, {kind: "filter.reapply", target});
    const reapplied = runtime.snapshot().document();
    assertState(runtime, 0, {1: true}); strictReload(0, {1: true});
    expect((await runtime.restore(reapplyHistory, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(applied); assertState(runtime, 0, {}); strictReload(0, {});
    expect((await runtime.restore(reapplyHistory, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(reapplied); assertState(runtime, 0, {1: true}); strictReload(0, {1: true});
  } finally {runtime.dispose();}
});

it("mixed-sheet union uses each area's mode in both orders", async () => {
  const runtime = await fixture();
  try {
    await commit(runtime, {kind: "sheet.create", name: "Plain"});
    await commit(runtime, {kind: "cells.write", sheetId: plainId, writes: [
      {row: 1, col: 0, input: "4"}, {row: 2, col: 0, input: "6"},
    ]});
    await filter(runtime, all); await hide(runtime, [2]); await hide(runtime, [2], plainId);
    await commit(runtime, {kind: "cells.write", sheetId, writes: [
      {row: 0, col: 8, input: "=SUBTOTAL(9,(Filtered!A2:A3,Plain!A2:A3))"},
      {row: 0, col: 9, input: "=SUBTOTAL(9,(Plain!A2:A3,Filtered!A2:A3))"},
    ]});
    expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual({});
    expect(runtime.snapshot().sheet(sheetId).hiddenRows).toEqual({2: true});
    expect(runtime.snapshot().sheet(plainId).hiddenRows).toEqual({2: true});
    values(runtime, [11, 11], sheetId, 8); reload(runtime, [11, 11], sheetId, 8);
  } finally {runtime.dispose();}
});

it("table-only mode memo isolates two sheets sharing empty range filters", async () => {
  const runtime = await fixture();
  try {
    await commit(runtime, {kind: "sheet.create", name: "Plain"});
    await commit(runtime, {kind: "cells.write", sheetId: plainId, writes: [
      ...["1", "2", "4", "8", "16"].map((input, i) => ({row: i + 1, col: 0, input})),
      {row: 7, col: 0, input: "100"},
      {row: 0, col: 3, input: "=SUBTOTAL(9,A2:A6)"}, {row: 0, col: 4, input: "=SUBTOTAL(9,A2:A8)"},
    ]});
    await hide(runtime, [7]); await hide(runtime, [7], plainId);
    await commit(runtime, {kind: "table.create", sheetId, ...range}); await filter(runtime, all, true);
    expect(Object.keys(runtime.snapshot().document().tables)).toEqual(["table-1"]);
    expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual({});
    expect(runtime.snapshot().sheet(plainId).filteredRows).toEqual({});
    expect(runtime.snapshot().sheet(sheetId).hiddenRows).toEqual({7: true});
    expect(runtime.snapshot().sheet(plainId).hiddenRows).toEqual({7: true});
    values(runtime, [31, 31]); values(runtime, [31, 131], plainId);
    reload(runtime, [31, 31]); reload(runtime, [31, 131], plainId);
  } finally {runtime.dispose();}
});

it("multi-area visible copy packs empty-snapshot mode and retains two areas after criteria clear", async () => {
  const runtime = await fixture();
  const blocks = [
    {start: {row: 1, col: 0}, end: {row: 2, col: 0}},
    {start: {row: 4, col: 0}, end: {row: 5, col: 0}},
  ];
  try {
    await filter(runtime, all); await hide(runtime, [3]);
    expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual({});
    values(runtime, [27, 127]);
    const packed = runtime.snapshot().captureCopyRanges(sheetId, blocks);
    expect(packed).toHaveLength(1);
    expect(packed[0]).toMatchObject({rows: 4, cols: 1, visibleSource: {
      rows: [{start: 1, end: 2}, {start: 4, end: 5}], cols: [{start: 0, end: 0}],
    }});
    await commit(runtime, {kind: "range.paste", source: packed[0], targetSheetId: sheetId, targetStart: {row: 12, col: 0}});
    expect([12, 13, 14, 15].map(row => runtime.snapshot().cell(sheetId, {row, col: 0})?.value))
      .toEqual([{kind: "number", value: 1}, {kind: "number", value: 2}, {kind: "number", value: 8}, {kind: "number", value: 16}]);
    await filter(runtime, {});
    const separate = runtime.snapshot().captureCopyRanges(sheetId, blocks);
    expect(separate).toHaveLength(2);
    expect(separate.map(source => ({range: source.range, rows: source.rows, cols: source.cols, visibleSource: source.visibleSource})))
      .toEqual([
        {range: {start: {row: 1, col: 0}, end: {row: 2, col: 0}}, rows: 2, cols: 1, visibleSource: undefined},
        {range: {start: {row: 4, col: 0}, end: {row: 5, col: 0}}, rows: 2, cols: 1, visibleSource: undefined},
      ]);
    values(runtime, [31, 131]);
  } finally {runtime.dispose();}
});

it.each([
  {limit: 10, nine: {kind: "error", type: "#CALC!"}},
  {limit: 11, nine: {kind: "number", value: 31}},
])("filter-mode SUBTOTAL charges the mode dependency edge (maxDependencyEdges=$limit)", async ({limit, nine}) => {
  const options = {rows: 15, cols: 8, formulaFunctionPacks: FORMULA_FUNCTION_PACKS, calculationLimits: {maxDependencyEdges: limit}};
  const runtime = createWorkbookRuntime(options, () => {});
  try {
    await commit(runtime, {kind: "cells.write", sheetId, writes: [["K", "T"], ["1", "x"], ["2", "y"], ["4", "x"], ["8", "y"], ["16", "x"]]
      .flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
    await filter(runtime, all);
    expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual({});
    await commit(runtime, {kind: "cells.write", sheetId, writes: [
      {row: 0, col: 3, input: "=SUBTOTAL(9,A2:A6)"}, {row: 0, col: 4, input: "=SUBTOTAL(109,A2:A6)"},
    ]});
    expect([3, 4].map(col => runtime.snapshot().cell(sheetId, {row: 0, col})?.value)).toEqual([nine, {kind: "number", value: 31}]);
    const document = runtime.snapshot().document();
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(document)), options, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(document);
      expect([3, 4].map(col => loaded.runtime.snapshot().cell(sheetId, {row: 0, col})?.value)).toEqual([nine, {kind: "number", value: 31}]);
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

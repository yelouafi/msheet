import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {expect, it, vi} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime, type SingleWorkbookCommand, type WorkbookCommand} from "../index";

const sheetId = "sheet-1";
const range = {start: {row: 0, col: 0}, end: {row: 5, col: 1}};
const keys = [{kind: "value" as const, col: 0, order: "asc" as const}];
const sort: Extract<SingleWorkbookCommand, {kind: "range.sort"}> = {kind: "range.sort", sheetId, range, hasHeaders: true, keys};
const filter = (value: string, table = false): SingleWorkbookCommand => ({kind: "filter.set",
  target: table ? {kind: "table", sheetId, tableId: "table-1"} : {kind: "range", sheetId}, ...(table ? {} : {range, hasHeaders: true}),
  criteria: {1: {type: "oneOf", values: [value]}}});
const hide = (rows: number[]): SingleWorkbookCommand => ({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: rows.map(index => ({index, hidden: true}))});
async function commit(runtime: WorkbookRuntime, command: SingleWorkbookCommand) {
  expect((await runtime.execute(command)).status).toBe("committed");
}
async function fixture() {
  const runtime = createWorkbookRuntime({rows: 12, cols: 6}, () => {});
  await commit(runtime, {kind: "cells.write", sheetId, writes: [["K", "T"], ["d", "x"], ["c", "y"], ["b", "x"], ["a", "y"], ["e", "x"]]
    .flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
  return runtime;
}
function assertRows(runtime: WorkbookRuntime, values: string[][], filteredRows: Record<number, boolean>, hiddenRows: Record<number, boolean>) {
  expect([0, 1, 2, 3, 4, 5].map(row => [0, 1].map(col => runtime.snapshot().cell(sheetId, {row, col})?.value))).toEqual(values);
  expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual(filteredRows);
  expect(runtime.snapshot().sheet(sheetId).hiddenRows).toEqual(hiddenRows);
}
async function historyAndReload(runtime: WorkbookRuntime, command: WorkbookCommand,
  check: (runtime: WorkbookRuntime) => void) {
  const before = runtime.snapshot();
  const outcome = await runtime.execute(command);
  expect(outcome.status).toBe("committed");
  if (outcome.status !== "committed") throw new Error("Expected sort commit");
  const after = runtime.snapshot();
  check(runtime);
  await runtime.restore(outcome.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
  await runtime.restore(outcome.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after.document()); check(runtime);
  const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
  const loaded = loadWorkbookRuntime(document, {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw new Error("Expected native reload");
  expect(loaded.runtime.snapshot().document()).toEqual(document);
  try {check(loaded.runtime);} finally {loaded.runtime.dispose(); runtime.dispose();}
}

it.each(["S1", "S2", "S3", "M1", "M2", "F5", "F6", "T2"])("afsort %s preserves Excel visible-row literals through exact history and native reload", async scenario => {
  const runtime = await fixture();
  if (scenario === "T2") await commit(runtime, {kind: "table.create", sheetId, ...range});
  if (scenario !== "M1") await commit(runtime, filter(scenario === "S3" ? "y" : "x", scenario === "T2"));
  if (scenario === "M1") await commit(runtime, hide([2, 4]));
  if (scenario === "M2") await commit(runtime, hide([5]));
  if (scenario === "F6") await commit(runtime, {kind: "cells.write", sheetId,
    writes: [1, 2, 3, 4, 5].map(row => ({row, col: 2, input: `=A${row + 1}&"!"`}))});
  const command: SingleWorkbookCommand = scenario === "T2" ? {kind: "table.sort", tableId: "table-1", keys}
    : scenario === "S2" ? {...sort, range: {start: {row: 1, col: 0}, end: range.end}, hasHeaders: false}
    : scenario === "F5" ? {...sort, range: {start: {row: 1, col: 0}, end: {row: 3, col: 1}}, hasHeaders: false}
    : scenario === "F6" ? {...sort, range: {...range, end: {row: 5, col: 2}}, keys: [{kind: "value", col: 0, order: "desc"}]} : sort;
  await historyAndReload(runtime, command, current => {
    assertRows(current, scenario === "S3" ? [["K", "T"], ["d", "x"], ["a", "y"], ["b", "x"], ["c", "y"], ["e", "x"]]
      : scenario === "F6" ? [["K", "T"], ["e", "x"], ["c", "y"], ["d", "x"], ["a", "y"], ["b", "x"]]
      : [["K", "T"], ["b", "x"], ["c", "y"], ["d", "x"], ["a", "y"], ["e", "x"]],
    scenario === "M1" ? {} : scenario === "S3" ? {1: true, 3: true, 5: true} : {2: true, 4: true},
    scenario === "M1" ? {2: true, 4: true} : scenario === "M2" ? {5: true} : {});
    if (scenario === "S2") expect(current.snapshot().document().sheets[sheetId].filters?.default.sort).toEqual({kind: "value", col: 0, order: "asc"});
    if (scenario === "F6") expect([1, 2, 3, 4, 5].map(row => {
      const cell = current.snapshot().cell(sheetId, {row, col: 2}); return [cell?.value, cell?.input];
    })).toEqual([["e!", '=A2&"!"'], ["c!", '=A3&"!"'], ["d!", '=A4&"!"'], ["a!", '=A5&"!"'], ["b!", '=A6&"!"']]);
  });
});

it("afsort documented batch-only limitation: filter changes earlier in a batch use published visibility", async () => {
  const runtime = await fixture();
  await historyAndReload(runtime, {kind: "workbook.batch", commands: [filter("x"), sort]}, current => {
    // All five rows sort before the new filter settles: a/y, b/x, c/y, d/x, e/x.
    assertRows(current, [["K", "T"], ["a", "y"], ["b", "x"], ["c", "y"], ["d", "x"], ["e", "x"]], {1: true, 3: true}, {});
  });
});

it("afsort keeps hidden direct formats, borders, notes and hyperlinks while visible formats move", async () => {
  const runtime = await fixture(); await commit(runtime, hide([2, 4]));
  await commit(runtime, {kind: "cells.format", sheetId, writes: [{row: 2, col: 0, format: {bold: true}}, {row: 1, col: 0, format: {italic: true}}]});
  await commit(runtime, {kind: "cells.borders", sheetId, writes: [1, 2].map(row => ({row, col: 0, side: "left", style: {color: "#ff0000"}}))});
  await commit(runtime, {kind: "cells.annotate", sheetId, writes: [{row: 2, col: 0, note: {author: "Test", text: "hidden"}, hyperlink: {kind: "external", target: "https://example.com/hidden"}}]});
  await historyAndReload(runtime, sort, current => {
    assertRows(current, [["K", "T"], ["b", "x"], ["c", "y"], ["d", "x"], ["a", "y"], ["e", "x"]], {}, {2: true, 4: true});
    expect(current.snapshot().cell(sheetId, {row: 2, col: 0})).toMatchObject({value: "c", format: {bold: true}, note: {author: "Test", text: "hidden"}, hyperlink: {kind: "external", target: "https://example.com/hidden"}});
    expect(current.snapshot().cell(sheetId, {row: 3, col: 0})).toMatchObject({value: "d", format: {italic: true}});
    const borders = current.snapshot().document().sheets[sheetId].borderEdges;
    expect(Object.keys(borders)).toEqual(["v:0:2", "v:0:3"]);
    expect(borders["v:0:2"]).toMatchObject({end: {style: {color: "#ff0000"}}});
  });
});

it("afsort keeps collapsed outline rows in place (inferred from Microsoft's hidden-row sort rule)", async () => {
  const runtime = await fixture();
  await commit(runtime, {kind: "outline.create", sheetId, axis: "row", start: 2, end: 4, collapsed: true});
  await historyAndReload(runtime, {...sort, keys: [{kind: "value", col: 0, order: "desc"}]}, current => {
    assertRows(current, [["K", "T"], ["e", "x"], ["c", "y"], ["b", "x"], ["a", "y"], ["d", "x"]], {}, {});
    expect(current.snapshot().document().sheets[sheetId].rowGroups).toEqual([{id: "outline-1", start: 2, end: 4, collapsed: true}]);
  });
});

it.each([false, true])("afsort with zero/one visible row is unchanged for an unmatched range and metadata-only for a filter header (%s)", async none => {
  const runtime = await fixture(); await commit(runtime, filter(none ? "missing" : "y"));
  if (!none) await commit(runtime, hide([4]));
  const before = runtime.snapshot();
  expect((await runtime.execute({...sort, range: {start: {row: 1, col: 0}, end: range.end}, hasHeaders: true})).status).toBe("unchanged");
  expect(runtime.snapshot()).toBe(before);
  await historyAndReload(runtime, sort, current => {
    expect(current.snapshot().document().sheets[sheetId].cells).toEqual(before.document().sheets[sheetId].cells);
    expect(current.snapshot().document().sheets[sheetId].filters?.default.sort).toEqual(keys[0]);
    assertRows(current, [["K", "T"], ["d", "x"], ["c", "y"], ["b", "x"], ["a", "y"], ["e", "x"]],
      none ? {1: true, 2: true, 3: true, 4: true, 5: true} : {1: true, 3: true, 5: true}, none ? {} : {4: true});
  });
});

it("afsort moves cells in hidden columns with their visible row, even with every body column hidden", async () => {
  const runtime = await fixture(); await commit(runtime, hide([2, 4]));
  await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "payload-d"}, {row: 3, col: 1, input: "payload-b"}]});
  await commit(runtime, {kind: "sheet.setAxisVisibility", sheetId, axis: "column", writes: [0, 1].map(index => ({index, hidden: true}))});
  await historyAndReload(runtime, sort, current => {
    assertRows(current, [["K", "T"], ["b", "payload-b"], ["c", "y"], ["d", "payload-d"], ["a", "y"], ["e", "x"]], {}, {2: true, 4: true});
    expect(current.snapshot().document().sheets[sheetId].hiddenColumns).toEqual({0: true, 1: true});
  });
});

it("afsort multi-key ordering keeps a hidden row and equal visible ties stable across it", async () => {
  const runtime = await fixture(); await commit(runtime, hide([2]));
  await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "b"}, {row: 1, col: 1, input: "z"}, {row: 5, col: 0, input: "b"}, {row: 5, col: 1, input: "z"}]});
  await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 1, col: 2, input: "first"}, {row: 5, col: 2, input: "second"}]});
  await historyAndReload(runtime, {...sort, range: {...range, end: {row: 5, col: 2}}, keys: [keys[0], {kind: "value", col: 1, order: "asc"}]}, current => {
    assertRows(current, [["K", "T"], ["a", "y"], ["c", "y"], ["b", "x"], ["b", "z"], ["b", "z"]], {}, {2: true});
    expect([4, 5].map(row => current.snapshot().cell(sheetId, {row, col: 2})?.value)).toEqual(["first", "second"]);
  });
});

it("afsort color ordering keeps a hidden row fixed", async () => {
  const runtime = await fixture(); await commit(runtime, hide([2]));
  await commit(runtime, {kind: "cells.format", sheetId, writes: [2, 3].map(row => ({row, col: 0, format: {bgColor: "#ff0000"}}))});
  await historyAndReload(runtime, {...sort, keys: [{kind: "color", col: 0, target: "bgColor", color: "#ff0000"}]}, current => {
    assertRows(current, [["K", "T"], ["b", "x"], ["c", "y"], ["d", "x"], ["a", "y"], ["e", "x"]], {}, {2: true});
  });
});

it("afsort validates an earlier batch write at its final coordinate across a hidden row", async () => {
  const runtime = await fixture(); await commit(runtime, hide([2]));
  await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}],
    condition: {kind: "number", mode: "decimal", operator: "lessThan", operand: {kind: "literal", value: 8}}, allowBlank: false, invalidBehavior: "reject"}});
  const before = runtime.snapshot();
  const result = await runtime.execute({kind: "workbook.batch", commands: [{kind: "cells.write", sheetId, writes: [{row: 3, col: 0, input: "10"}]}, sort]});
  expect(result).toMatchObject({status: "rejected", code: "dataValidation", validation: [{sheetId, row: 1, col: 0}]});
  expect(result.validation).toHaveLength(1); expect(runtime.snapshot()).toBe(before); runtime.dispose();
});

it("afsort still requires hidden body cells to be editable", async () => {
  const runtime = await fixture(); await commit(runtime, hide([2]));
  await commit(runtime, {kind: "cells.format", sheetId, writes: [1, 3, 4, 5].flatMap(row => [0, 1].map(col => ({row, col, format: {locked: false}})))});
  await commit(runtime, {kind: "sheet.protect", sheetId, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, sort: true}}});
  const before = runtime.snapshot();
  expect(await runtime.execute(sort)).toMatchObject({status: "rejected", code: "worksheetProtected"});
  expect(runtime.snapshot()).toBe(before); runtime.dispose();
});


it("afsort sees a manual row 3 hide earlier in the same batch", async () => {
  const runtime = await fixture();
  await historyAndReload(runtime, {kind: "workbook.batch", commands: [hide([2]), sort]}, current => {
    assertRows(current, [["K", "T"], ["a", "y"], ["c", "y"], ["b", "x"], ["d", "x"], ["e", "x"]], {}, {2: true});
  });
});

it("afsort sees collapsed groups created earlier in the same batch", async () => {
  const runtime = await fixture();
  await historyAndReload(runtime, {kind: "workbook.batch", commands: [
    {kind: "outline.create", sheetId, axis: "row", start: 2, end: 4, collapsed: true}, sort,
  ]}, current => {
    assertRows(current, [["K", "T"], ["d", "x"], ["c", "y"], ["b", "x"], ["a", "y"], ["e", "x"]], {}, {});
    expect(current.snapshot().document().sheets[sheetId].rowGroups).toEqual([{id: "outline-1", start: 2, end: 4, collapsed: true}]);
  });
});

it("afsort F5 companion keeps aa at A6 and leaves the filter sort metadata unchanged", async () => {
  const runtime = await fixture();
  await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 5, col: 0, input: "aa"}]});
  await commit(runtime, filter("x"));
  // Record a distinct primary key first; the partial body must retain it.
  const metadata = {kind: "value" as const, col: 1, order: "desc" as const};
  await commit(runtime, {...sort, keys: [metadata]});
  await historyAndReload(runtime, {...sort, range: {start: {row: 1, col: 0}, end: {row: 3, col: 1}}, hasHeaders: false}, current => {
    assertRows(current, [["K", "T"], ["b", "x"], ["c", "y"], ["d", "x"], ["a", "y"], ["aa", "x"]], {2: true, 4: true}, {});
    expect(current.snapshot().document().sheets[sheetId].filters?.default.sort).toEqual(metadata);
  });
});

it("afsort adjacent C-only range respects the A:B table's published hidden rows", async () => {
  const runtime = await fixture();
  await commit(runtime, {kind: "table.create", sheetId, ...range});
  await commit(runtime, filter("x", true));
  await commit(runtime, {kind: "cells.write", sheetId, writes: ["d", "c", "b", "a", "e"].map((input, index) => ({row: index + 1, col: 2, input}))});
  await historyAndReload(runtime, {...sort, range: {start: {row: 1, col: 2}, end: {row: 5, col: 2}}, hasHeaders: false,
    keys: [{kind: "value", col: 2, order: "asc"}]}, current => {
    assertRows(current, [["K", "T"], ["d", "x"], ["c", "y"], ["b", "x"], ["a", "y"], ["e", "x"]], {2: true, 4: true}, {});
    expect([1, 2, 3, 4, 5].map(row => current.snapshot().cell(sheetId, {row, col: 2})?.value)).toEqual(["b", "c", "d", "a", "e"]);
  });
});

it("afsort TODAY filter sorts day-1 visible rows on day 2 and publishes day-2 visibility", async () => {
  vi.useFakeTimers({toFake: ["Date"]}); vi.setSystemTime(new Date(2024, 0, 1, 12));
  const runtime = createWorkbookRuntime({rows: 12, cols: 6, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  try {
    await commit(runtime, {kind: "cells.write", sheetId, writes: [["K", "Day"], ["d", "2"], ["c", "1"], ["b", "2"], ["a", "1"], ["e", "2"]]
      .flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
    await commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {
      ranges: [{start: {row: 1, col: 0}, end: {row: 5, col: 0}}],
      condition: {type: "formula", formula: "=B2=DAY(TODAY())"}, format: {bgColor: "#ff0000"},
    }});
    await commit(runtime, {kind: "filter.set", target: {kind: "range", sheetId}, range, hasHeaders: true,
      criteria: {0: {type: "color", target: "bgColor", color: "#ff0000"}}});
    expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual({1: true, 3: true, 5: true});
    vi.setSystemTime(new Date(2024, 0, 2, 12));
    const observed: unknown[] = [];
    runtime.subscribe(() => observed.push({
      values: [1, 2, 3, 4, 5].map(row => runtime.snapshot().cell(sheetId, {row, col: 0})?.value),
      days: [1, 2, 3, 4, 5].map(row => runtime.snapshot().cell(sheetId, {row, col: 1})?.value),
      filtered: runtime.snapshot().sheet(sheetId).filteredRows,
    }));
    await commit(runtime, sort);
    // Only c/1 and a/1 were visible: exchange them, then hide both on day 2.
    expect(observed).toEqual([{values: ["d", "a", "b", "c", "e"], days: [
      {kind: "number", value: 2}, {kind: "number", value: 1}, {kind: "number", value: 2}, {kind: "number", value: 1}, {kind: "number", value: 2},
    ], filtered: {2: true, 4: true}}]);
  } finally {runtime.dispose(); vi.useRealTimers();}
});

it("afsort unrelated two-cell value sort commits under a conditional filter's per-read expression budget", async () => {
  const runtime = createWorkbookRuntime({rows: 30, cols: 6, calculationLimits: {maxExpressionSteps: 200}}, () => {});
  try {
    await commit(runtime, {kind: "cells.write", sheetId, writes: [
      ...Array.from({length: 20}, (_, index) => [{row: index + 1, col: 0, input: "x"}, {row: index + 1, col: 1, input: "1"}]).flat(),
      {row: 1, col: 3, input: "2"}, {row: 2, col: 3, input: "1"},
    ]});
    await commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {
      ranges: [{start: {row: 1, col: 0}, end: {row: 20, col: 0}}],
      condition: {type: "formula", formula: "=B2+B2+B2+B2+B2+B2>0"}, format: {bgColor: "#ff0000"},
    }});
    await commit(runtime, {kind: "filter.set", target: {kind: "range", sheetId},
      range: {start: {row: 0, col: 0}, end: {row: 20, col: 1}}, hasHeaders: true,
      criteria: {0: {type: "color", target: "bgColor", color: "#ff0000"}}});
    expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual({});
    const observed: unknown[] = [];
    runtime.subscribe(() => observed.push({values: [1, 2].map(row => runtime.snapshot().cell(sheetId, {row, col: 3})?.value),
      filtered: runtime.snapshot().sheet(sheetId).filteredRows}));
    await commit(runtime, {...sort, range: {start: {row: 1, col: 3}, end: {row: 2, col: 3}}, hasHeaders: false,
      keys: [{kind: "value", col: 3, order: "asc"}]});
    expect(observed).toEqual([{values: [{kind: "number", value: 1}, {kind: "number", value: 2}], filtered: {}}]);
  } finally {runtime.dispose();}
});

it("afsort visible-row materialization alone crosses the limit and rejects atomically without publication", async () => {
  // Four empty rows: 3 visible-range records + 8 key/map slots + 12 destination
  // slots = 23. The 4 materialized visible row numbers raise the total to 27.
  const runtime = createWorkbookRuntime({rows: 4, cols: 1, calculationLimits: {maxMaterializedCells: 23}}, () => {});
  const before = runtime.snapshot(), observed: unknown[] = [];
  runtime.subscribe(commit => observed.push(commit));
  expect(await runtime.execute({...sort, range: {start: {row: 0, col: 0}, end: {row: 3, col: 0}}, hasHeaders: false}))
    .toMatchObject({status: "rejected", code: "calculationLimit", message: "Calculation limit exceeded: maxMaterializedCells"});
  expect(runtime.snapshot()).toBe(before); expect(observed).toEqual([]); runtime.dispose();
});

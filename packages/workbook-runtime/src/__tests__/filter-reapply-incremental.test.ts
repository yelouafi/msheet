import {WorkbookRuntime as HeadlessRuntime} from "../WorkbookRuntime";
import {classifyCriteriaChange} from "../prepare-filter-snapshot";
import {prepareWorkbookCommand} from "../prepare-command";
import {createWorkbookFormulaEnvironment} from "../captured-formula-function-packs";
import {ownData} from "../internal/owned-data";
import {expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {loadWorkbookRuntime, type SingleWorkbookCommand, type WorkbookCommand, type WorkbookRuntime} from "../index";

const sheetId = "sheet-1", range = {start: {row: 0, col: 0}, end: {row: 5, col: 2}};
const target = {kind: "range" as const, sheetId};
const tableTarget = {kind: "table" as const, sheetId, tableId: "table-1"};
const x = {type: "equals" as const, value: "x"}, all = {type: "notEquals" as const, value: "zz"};
const base = [["d", "x"], ["c", "y"], ["b", "x"], ["a", "y"], ["e", "x"]];
const sortedX = [["b", "x", "x"], ["c", "y", "x"], ["d", "x", "x"], ["a", "y", "x"], ["e", "x", "x"]];
const sortedZ = [["b", "x", "z"], ["c", "y", "z"], ["d", "x", "z"], ["a", "y", "z"], ["e", "x", "z"]];
const set = (criteria: Extract<WorkbookCommand, {kind: "filter.set"}>["criteria"], table = false): WorkbookCommand =>
  ({kind: "filter.set", target: table ? tableTarget : target, ...(table ? {} : {range}), criteria});
const reapply = (table = false): SingleWorkbookCommand => ({kind: "filter.reapply", target: table ? tableTarget : target});
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const result = await runtime.execute(command);
  expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error("Expected commit");
  return result;
}
async function fixture(formula?: "x" | "z", table = false) {
  const runtime = new HeadlessRuntime({rows: 10, cols: 5, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  await commit(runtime, {kind: "cells.write", sheetId, writes: [
    ...["K", "T", "F"].map((input, col) => ({row: 0, col, input})),
    ...base.flatMap((values, i) => values.map((input, col) => ({row: i + 1, col, input}))),
    ...(formula ? [1, 2, 3, 4, 5].map(row => ({row, col: 2, input: `=IF($A$2="d",B${row + 1},"${formula}")`})) : []),
  ]});
  if (table) await commit(runtime, {kind: "table.create", sheetId, ...range});
  return runtime;
}
function state(runtime: WorkbookRuntime, values: string[][], rows: Record<number, true>, manual: Record<number, boolean> = {}, table = false,
  other: Record<string, Record<number, true>> = {}, ownerRows = rows) {
  const snapshot = runtime.snapshot(), doc = snapshot.document();
  expect([1, 2, 3, 4, 5].map(row => values[0].map((_, col) => snapshot.cell(sheetId, {row, col})?.value))).toEqual(values);
  expect(snapshot.sheet(sheetId).filteredRows).toEqual(rows);
  expect(snapshot.sheet(sheetId).hiddenRows).toEqual(manual);
  expect(Object.fromEntries(Object.entries(doc.sheets[sheetId].filters ?? {}).map(([id, f]) => [id, f.hiddenRows])))
    .toEqual(table ? other : {default: ownerRows, ...other});
  expect(Object.fromEntries(Object.entries(doc.tables).map(([id, t]) => [id, t.filter?.hiddenRows ?? null])))
    .toEqual(table ? {"table-1": rows} : {});
}
async function history(runtime: WorkbookRuntime, command: WorkbookCommand, check: (r: WorkbookRuntime) => void) {
  const before = runtime.snapshot(), result = await commit(runtime, command), after = runtime.snapshot();
  check(runtime);
  expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(before.document());
  expect(runtime.snapshot().cells(sheetId, range)).toEqual(before.cells(sheetId, range));
  expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(after.document());
  expect(runtime.snapshot().cells(sheetId, range)).toEqual(after.cells(sheetId, range));
  check(runtime);
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after.document())), {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  try {expect(loaded.runtime.snapshot().document()).toEqual(after.document()); check(loaded.runtime);} finally {loaded.runtime.dispose();}
}
async function stale(formula: "x" | "z", criterion = x) {
  const runtime = await fixture(formula);
  await commit(runtime, set({2: criterion}));
  await history(runtime, {kind: "range.sort", sheetId, range: {...range, end: {row: 5, col: 1}}, hasHeaders: true,
    keys: [{kind: "value", col: 0, order: "asc"}]}, r => state(r, formula === "x" ? sortedX : sortedZ, {2: true, 4: true}));
  return runtime;
}
it.each(["sheet.spliceAxis", "table.spliceRows", "range.shiftCells"] as const)("%s drops the complete filter when deleting a table header", async kind => {
  const runtime = new HeadlessRuntime({rows: 10, cols: 5}, () => {});
  const header = kind === "table.spliceRows" ? 1 : 0;
  const tableRange = {start: {row: header, col: 0}, end: {row: header + 3, col: 1}};
  try {
    await commit(runtime, {kind: "cells.write", sheetId, writes: [["K", "T"], ["a", "x"], ["b", "y"], ["c", "x"]]
      .flatMap((values, row) => values.map((input, col) => ({row: header + row, col, input})))});
    await commit(runtime, {kind: "table.create", sheetId, ...tableRange});
    if (kind === "table.spliceRows")
      await commit(runtime, {kind: "table.create", sheetId, start: {row: 0, col: 3}, end: {row: 3, col: 4}});
    await commit(runtime, {kind: "table.sort", tableId: "table-1", keys: [{kind: "value", col: 0, order: "asc"}]});
    await commit(runtime, {kind: "filter.set", target: tableTarget, criteria: {1: x}});
    await commit(runtime, {kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [
      {index: header + 1, hidden: true}, {index: header + 3, hidden: true}, {index: header + 4, hidden: true},
    ]});
    expect(runtime.snapshot().document().tables["table-1"].filter).toEqual({criteria: {1: x},
      sort: {kind: "value", col: 0, order: "asc"}, hiddenRows: header ? {3: true} : {2: true}});
    expect(runtime.snapshot().sheet(sheetId).hiddenRows).toEqual(header ? {2: true, 4: true, 5: true} : {1: true, 3: true, 4: true});
    const command: WorkbookCommand = kind === "table.spliceRows"
      ? {kind, tableId: "table-2", operation: "delete", index: 0, count: 1}
      : kind === "sheet.spliceAxis" ? {kind, sheetId, axis: "row", operation: "delete", index: header, count: 1}
        : {kind, sheetId, axis: "row", operation: "delete", range: {start: tableRange.start, end: {row: header, col: 1}}};
    await history(runtime, command, r => {
      expect(Object.keys(r.snapshot().document().tables)).toEqual(kind === "table.spliceRows" ? ["table-1", "table-2"] : ["table-1"]);
      expect(r.snapshot().document().tables["table-1"].hasHeaders).toBe(false);
      expect(r.snapshot().document().tables["table-1"].filter).toBeUndefined();
      expect(r.snapshot().sheet(sheetId).filteredRows).toEqual({});
      expect(r.snapshot().sheet(sheetId).hiddenRows).toEqual(kind === "range.shiftCells" ? {4: true} : header ? {4: true} : {3: true});
    });
  } finally {runtime.dispose();}
});
it.each([false, true])("Q1-via-Reapply clears manual body hides and replaces only its snapshot (table=%s)", async table => {
  const runtime = await fixture(undefined, table);
  try {
    await commit(runtime, set({1: x}, table));
    await commit(runtime, {kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 1, hidden: true}, {index: 2, hidden: false}]});
    state(runtime, base, {4: true}, {1: true}, table);
    await history(runtime, reapply(table), r => state(r, base, {2: true, 4: true}, {}, table));
  } finally {runtime.dispose();}
});
it("Q4b new column preserves stale rows; clearing it and identical original criteria each fully re-evaluate", async () => {
  const runtime = await stale("x");
  try {
    await history(runtime, set({2: x, 0: all}), r => state(r, sortedX, {2: true, 4: true}));
    await history(runtime, set({2: x}), r => state(r, sortedX, {}));
  } finally {runtime.dispose();}
  const identical = await stale("x");
  try {await history(identical, set({2: x}), r => state(r, sortedX, {}));} finally {identical.dispose();}
});
it("Q4c evaluates only the added criterion on currently visible owner rows", async () => {
  const runtime = await stale("z");
  try {await history(runtime, set({2: x, 0: {type: "notEquals", value: "b"}}), r => state(r, sortedZ, {1: true, 2: true, 4: true}));}
  finally {runtime.dispose();}
});
it("P7 narrowing an existing column fully re-evaluates", async () => {
  const runtime = await fixture("x");
  try {
    await commit(runtime, set({2: {type: "oneOf", values: ["x", "q"]}}));
    await commit(runtime, {kind: "range.sort", sheetId, range: {...range, end: {row: 5, col: 1}}, hasHeaders: true, keys: [{kind: "value", col: 0, order: "asc"}]});
    state(runtime, sortedX, {2: true, 4: true});
    await history(runtime, set({2: x}), r => state(r, sortedX, {}));
  } finally {runtime.dispose();}
});
it("R1 Reapply hides every stale nonmatching row", async () => {
  const runtime = await stale("z");
  try {await history(runtime, reapply(), r => state(r, sortedZ, {1: true, 2: true, 3: true, 4: true, 5: true}));} finally {runtime.dispose();}
});
it.each([false, true])("incremental keeps manual hides; full clears them (table=%s)", async table => {
  const runtime = await fixture(undefined, table);
  try {
    await commit(runtime, set({1: x}, table));
    await commit(runtime, {kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 1, hidden: true}, {index: 2, hidden: false}]});
    await history(runtime, set({1: x, 0: all}, table), r => state(r, base, {4: true}, {1: true}, table));
    await history(runtime, set({1: x}, table), r => state(r, base, {2: true, 4: true}, {}, table));
  } finally {runtime.dispose();}
});
it("incremental colour criterion preserves manually unhidden old-criterion failures", async () => {
  const runtime = await fixture();
  try {
    await commit(runtime, {kind: "cells.format", sheetId, writes: [{row: 1, col: 0, format: {bgColor: "#ff0000"}}, {row: 2, col: 0, format: {bgColor: "#ff0000"}}]});
    await commit(runtime, set({1: x}));
    await commit(runtime, {kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 2, hidden: false}]});
    await history(runtime, set({1: x, 0: {type: "color", target: "bgColor", color: "#ff0000"}}), r => state(r, base, {3: true, 4: true, 5: true}));
  } finally {runtime.dispose();}
});
it("incremental owner A ignores owner B snapshot but skips collapsed groups and manual hides", async () => {
  const runtime = await fixture();
  try {
    await commit(runtime, set({1: x}));
    await commit(runtime, {...set({0: {type: "notEquals", value: "d"}}), target: {...target, filterId: "B"}} as WorkbookCommand);
    await commit(runtime, {kind: "outline.create", sheetId, axis: "row", start: 3, end: 3, collapsed: true});
    await commit(runtime, {kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 5, hidden: true}]});
    await history(runtime, set({1: x, 0: {type: "equals", value: "zz"}}), r => state(r, base, {1: true, 2: true, 4: true}, {5: true}, false, {B: {1: true}}));
    expect(runtime.snapshot().sheet(sheetId).rowGroups).toEqual([{id: "outline-1", start: 3, end: 3, collapsed: true}]);
  } finally {runtime.dispose();}
});
it.each([false, true])("Reapply unchanged preserves criteria sort geometry and published snapshot (table=%s)", async table => {
  const runtime = await fixture(undefined, table);
  try {
    await commit(runtime, set({1: x}, table));
    const before = runtime.snapshot();
    expect((await runtime.execute(reapply(table))).status).toBe("unchanged");
    expect(runtime.snapshot()).toBe(before);
    state(runtime, base, {2: true, 4: true}, {}, table);
  } finally {runtime.dispose();}
});
it("Reapply rejects missing sheet range table filter and hidden table headers without publication", async () => {
  const runtime = await fixture(undefined, true);
  try {
    for (const target of [{kind: "range", sheetId: "missing"}, {kind: "range", sheetId}, {kind: "range", sheetId, filterId: "missing"},
      {kind: "table", sheetId, tableId: "missing"}]) {
      const before = runtime.snapshot();
      expect(await runtime.execute({kind: "filter.reapply", target} as WorkbookCommand)).toMatchObject({status: "rejected", code: "invalidFilterTarget"});
      expect(runtime.snapshot()).toBe(before);
    }
    const withoutFilter = runtime.snapshot();
    expect(await runtime.execute(reapply(true))).toMatchObject({status: "rejected", code: "noActiveFilterCriteria"});
    expect(runtime.snapshot()).toBe(withoutFilter);
    await commit(runtime, set({1: x}, true));
    await commit(runtime, {kind: "table.setStyle", tableId: "table-1", options: {showHeaderRow: false}});
    const before = runtime.snapshot();
    expect(await runtime.execute(reapply(true))).toMatchObject({status: "rejected", code: "noActiveFilterCriteria"});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
it.each(["empty", "body"])("Reapply rejects no active criteria: %s", async scenario => {
  const runtime = await fixture();
  try {
    await commit(runtime, set(scenario === "empty" ? {} : {1: x}));
    const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    if (scenario === "body") document.sheets[sheetId].filters.default.range.end.row = 0;
    document.sheets[sheetId].filters.default.hiddenRows = {};
    const loaded = loadWorkbookRuntime(document, {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      const before = loaded.runtime.snapshot();
      expect(await loaded.runtime.execute(reapply())).toMatchObject({status: "rejected", code: "noActiveFilterCriteria"});
      expect(loaded.runtime.snapshot()).toBe(before);
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
it.each([[false, false], [false, true], [true, false], [true, true]])("Reapply respects AutoFilter permission (table=%s allowed=%s)", async (table, allowed) => {
  const runtime = await fixture(undefined, table);
  try {
    await commit(runtime, set({1: x}, table));
    await commit(runtime, {kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 2, hidden: false}]});
    await commit(runtime, {kind: "sheet.protect", sheetId, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, autoFilter: allowed}}});
    if (allowed) await history(runtime, reapply(table), r => state(r, base, {2: true, 4: true}, {}, table));
    else {
      const before = runtime.snapshot();
      expect(await runtime.execute(reapply(table))).toMatchObject({status: "rejected", code: "worksheetProtected"});
      expect(runtime.snapshot()).toBe(before);
    }
  } finally {runtime.dispose();}
});
it("batch cell edit then Reapply equals sequential commands using current values", async () => {
  const batched = await fixture(), sequential = await fixture();
  try {
    await commit(batched, set({1: x})); await commit(sequential, set({1: x}));
    const edit: WorkbookCommand = {kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "y"}]};
    await commit(sequential, edit); await commit(sequential, reapply());
    await history(batched, {kind: "workbook.batch", commands: [edit, reapply()]}, r => {
      state(r, [["d", "y"], ["c", "y"], ["b", "x"], ["a", "y"], ["e", "x"]], {1: true, 2: true, 4: true});
      const {results: batchResults, ...batchDocument} = r.snapshot().document();
      const {results: sequentialResults, ...sequentialDocument} = sequential.snapshot().document();
      const {evaluation: _batchClock, ...batchValues} = batchResults;
      const {evaluation: _sequentialClock, ...sequentialValues} = sequentialResults;
      expect(batchDocument).toEqual(sequentialDocument);
      expect(batchValues).toEqual(sequentialValues);
    });
  } finally {batched.dispose(); sequential.dispose();}
});
it("Reapply rejects unexpected command and target fields", async () => {
  const runtime = await fixture();
  try {
    await commit(runtime, set({1: x}));
    for (const command of [{...reapply(), criteria: {}}, {...reapply(), range}, {kind: "filter.reapply", target: {...target, extra: true}}]) {
      const before = runtime.snapshot();
      expect(await runtime.execute(command as WorkbookCommand)).toMatchObject({status: "rejected", code: "invalidFilterTarget"});
      expect(runtime.snapshot()).toBe(before);
    }
  } finally {runtime.dispose();}
});

it("Reapply rejects an authored region with only out-of-region criteria", async () => {
  const runtime = await fixture();
  try {
    await commit(runtime, set({1: x}));
    const before = runtime.read(), sheet = before.state.document.sheets[sheetId];
    // Native decode rejects out-of-range keys; exercise the dispatch guard with
    // a generated authored candidate, without publishing or relaxing that boundary.
    const base = {...before, state: ownData({...before.state, document: {...before.state.document,
      sheets: {...before.state.document.sheets, [sheetId]: {...sheet, filters: {default: {...sheet.filters!.default,
        range: {...range, end: {row: 5, col: 0}}, hiddenRows: {}}}}}}})};
    expect(prepareWorkbookCommand(base, ownData(reapply()), createWorkbookFormulaEnvironment({formulaFunctionPacks: FORMULA_FUNCTION_PACKS})))
      .toMatchObject({status: "rejected", code: "noActiveFilterCriteria"});
    state(runtime, [["d", "x"], ["c", "y"], ["b", "x"], ["a", "y"], ["e", "x"]], {2: true, 4: true});
  } finally {runtime.dispose();}
});
it("classifier distinguishes additions from changed removed identical inactive and changed geometry definitions", () => {
  const previous = {range, hasHeaders: true, hasTotals: false, criteria: {1: x}, hiddenRows: {}};
  const classify = (criteria: typeof previous.criteria | Record<number, typeof all>, geometry = range) =>
    classifyCriteriaChange({range: previous}, {range: {...previous, range: geometry, criteria}});
  expect(classify({1: x, 0: all})).toBe("incremental");
  expect(classify({1: x, 0: all, 2: all})).toBe("incremental");
  expect(classify({1: all, 0: all})).toBe("full");
  expect(classify({1: x})).toBe("full");
  expect(classify({})).toBe("full");
  expect(classify({0: all})).toBe("full");
  expect(classify({1: x, 0: all}, {...range, end: {row: 4, col: 2}})).toBe("full");
  expect(classifyCriteriaChange({range: {...previous, criteria: {4: x}}}, {range: {...previous, criteria: {4: x, 0: all}}})).toBe("full");
  expect(classifyCriteriaChange({range: {...previous, criteria: {}}}, {range: previous})).toBe("full");
  expect(classifyCriteriaChange({range: previous}, {range: {...previous, range: {start: range.end, end: range.start}, criteria: {1: x, 0: all}}})).toBe("incremental");
  expect(classifyCriteriaChange({range: previous}, {range: {...previous, hasHeaders: false, criteria: {1: x, 0: all}}})).toBe("full");
  expect(classifyCriteriaChange({range: previous}, {range: {...previous, hasTotals: true, criteria: {1: x, 0: all}}})).toBe("full");
});
it("classifier requires every added criterion to be inside the active region", () => {
  const previous = {range, hasHeaders: true, hasTotals: false, criteria: {1: x}, hiddenRows: {}};
  expect(classifyCriteriaChange({range: previous}, {range: {...previous, criteria: {1: x, 0: all, 3: all}}})).toBe("full");
});
it("classifier requires the same table owner and does not equate a table and range filter", async () => {
  const runtime = await fixture(undefined, true);
  try {
    await commit(runtime, set({1: x}, true));
    const table = runtime.snapshot().document().tables["table-1"];
    const next = {...table, filter: {...table.filter!, criteria: {1: x, 0: all}}};
    expect(classifyCriteriaChange({table}, {table: next})).toBe("incremental");
    expect(classifyCriteriaChange({table}, {table: {...next, id: "other"}})).toBe("full");
    expect(classifyCriteriaChange({table}, {range: {range, hasHeaders: true, hasTotals: false, criteria: {1: x, 0: all}, hiddenRows: {}}})).toBe("full");
  } finally {runtime.dispose();}
});
it.each([false, true])("explicit and omitted range both classify a new column incrementally (omitted=%s)", async omitted => {
  const runtime = await stale("z");
  try {
    await history(runtime, {kind: "filter.set", target, ...(omitted ? {} : {range}), criteria: {2: x, 0: all}},
      r => state(r, sortedZ, {2: true, 4: true}));
  } finally {runtime.dispose();}
});
it("adding a column while changing an old criterion fully evaluates and clears manual hides", async () => {
  const runtime = await fixture();
  try {
    await commit(runtime, set({1: x}));
    await commit(runtime, {kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 1, hidden: true}]});
    await history(runtime, set({1: {type: "equals", value: "y"}, 0: all}), r => state(r, base, {1: true, 3: true, 5: true}));
  } finally {runtime.dispose();}
});
it("Reapply preserves sort geometry criteria and the other owner's snapshot", async () => {
  const runtime = await fixture();
  try {
    await commit(runtime, set({1: x}));
    await commit(runtime, {kind: "range.sort", sheetId, range, hasHeaders: true, keys: [{kind: "value", col: 0, order: "asc"}]});
    await commit(runtime, {...set({0: {type: "notEquals", value: "d"}}), target: {...target, filterId: "B"}} as WorkbookCommand);
    await commit(runtime, {kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 2, hidden: false}]});
    await history(runtime, reapply(), r => {
      state(r, [["b", "x"], ["c", "y"], ["d", "x"], ["a", "y"], ["e", "x"]], {2: true, 3: true, 4: true}, {}, false, {B: {3: true}}, {2: true, 4: true});
      expect(r.snapshot().document().sheets[sheetId].filters).toEqual({
        default: {range, hasHeaders: true, hasTotals: false, criteria: {1: x}, sort: {kind: "value", col: 0, order: "asc"}, hiddenRows: {2: true, 4: true}},
        B: {range, hasHeaders: true, hasTotals: false, criteria: {0: {type: "notEquals", value: "d"}}, hiddenRows: {3: true}},
      });
    });
  } finally {runtime.dispose();}
});
it("differential Reapply sequence checks each step through strict reload and exact history", async () => {
  const {runSequence} = await import("./helpers/differential-sequence");
  const rejections: string[] = [];
  expect(await runSequence([
    {kind: "cells.write", sheetId, writes: [["K", "T"], ["d", "x"], ["c", "y"], ["b", "x"], ["a", "y"], ["e", "x"]]
      .flatMap((values, row) => values.map((input, col) => ({row, col, input})))},
    set({1: x}),
    {kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "y"}]},
    reapply(),
    {kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 1, hidden: false}, {index: 3, hidden: true}]},
    reapply(), {kind: "@undo"}, {kind: "@redo"},
  ], {rows: 10, cols: 5, sheets: 1, length: 8, expectedReapplyHiddenRows: {1: true, 2: true, 4: true}}, rejections)).toBeNull();
  expect(rejections).toEqual([]);
});

it("headerless runtime-created tables reject filter.set without publication", async () => {
  const runtime = new HeadlessRuntime({rows: 10, cols: 5}, () => {});
  try {
    await commit(runtime, {kind: "table.create", sheetId, ...range, hasHeaders: false});
    expect(runtime.snapshot().document().tables["table-1"].style?.showHeaderRow).toBe(true);
    const before = runtime.snapshot();
    expect(await runtime.execute(set({1: all}, true))).toMatchObject({status: "rejected", code: "invalidFilterTarget"});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
it("Reapply rejects a reloaded headerless table with an authored empty snapshot", async () => {
  const runtime = new HeadlessRuntime({rows: 10, cols: 5}, () => {});
  try {
    await commit(runtime, {kind: "table.create", sheetId, ...range, hasHeaders: false});
    await commit(runtime, {kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 1, hidden: true}]});
    const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    // Generated native input: no excluded rows, so valid even without headers.
    document.tables["table-1"].filter = {criteria: {1: all}, hiddenRows: {}};
    const loaded = loadWorkbookRuntime(document, {}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      const before = loaded.runtime.snapshot();
      expect(await loaded.runtime.execute(reapply(true))).toMatchObject({status: "rejected", code: "noActiveFilterCriteria"});
      expect(loaded.runtime.snapshot()).toBe(before);
      expect(loaded.runtime.snapshot().sheet(sheetId).hiddenRows).toEqual({1: true});
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
it("Reapply resolves the two-row blank region once within three dependency edges", async () => {
  const runtime = new HeadlessRuntime({rows: 5, cols: 2, calculationLimits: {maxDependencyEdges: 3}}, () => {});
  try {
    const command: WorkbookCommand = {kind: "filter.set", target, range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, criteria: {0: {type: "blank"}}};
    await commit(runtime, command);
    const before = runtime.snapshot();
    expect((await runtime.execute(command)).status).toBe("unchanged");
    expect(runtime.snapshot()).toBe(before);
    expect(await runtime.execute(reapply())).toMatchObject({status: "unchanged"});
    expect(runtime.snapshot()).toBe(before);
    expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual({});
    expect(runtime.snapshot().document().sheets[sheetId].filters).toEqual({default: {
      range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, hasHeaders: true, hasTotals: false,
      criteria: {0: {type: "blank"}}, hiddenRows: {},
    }});
  } finally {runtime.dispose();}
});
it("Reapply B replaces only the named owner's distinct stale snapshot", async () => {
  const runtime = await fixture();
  try {
    await commit(runtime, set({1: x}));
    await commit(runtime, {...set({0: {type: "notEquals", value: "d"}}), target: {...target, filterId: "B"}} as WorkbookCommand);
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "z"}, {row: 3, col: 0, input: "d"}, {row: 1, col: 1, input: "y"}]});
    state(runtime, [["z", "y"], ["c", "y"], ["d", "x"], ["a", "y"], ["e", "x"]], {1: true, 2: true, 4: true}, {}, false, {B: {1: true}}, {2: true, 4: true});
    await history(runtime, {kind: "filter.reapply", target: {...target, filterId: "B"}}, r => {
      state(r, [["z", "y"], ["c", "y"], ["d", "x"], ["a", "y"], ["e", "x"]], {2: true, 3: true, 4: true}, {}, false, {B: {3: true}}, {2: true, 4: true});
    });
  } finally {runtime.dispose();}
});
it.each([false, true])("Reapply clears manual hides before evaluating visibility-dependent criteria (table=%s)", async table => {
  const runtime = new HeadlessRuntime({rows: 8, cols: 4, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  try {
    await commit(runtime, {kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "K"}, {row: 0, col: 1, input: "B"}, {row: 3, col: 0, input: "x"},
      {row: 1, col: 1, input: "=SUBTOTAL(103,A4)"}, {row: 2, col: 1, input: "1"}, {row: 3, col: 1, input: "1"},
    ]});
    const bodyRange = {start: {row: 0, col: 0}, end: {row: 3, col: 1}};
    if (table) await commit(runtime, {kind: "table.create", sheetId, ...bodyRange});
    await commit(runtime, {kind: "filter.set", target: table ? tableTarget : target,
      ...(table ? {} : {range: bodyRange}), criteria: {1: {type: "greaterThan", value: 0}}});
    await commit(runtime, {kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 3, hidden: true}]});
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 1})?.value).toEqual({kind: "number", value: 0});
    await history(runtime, reapply(table), r => {
      expect(r.snapshot().cell(sheetId, {row: 1, col: 1})?.value).toEqual({kind: "number", value: 1});
      expect(r.snapshot().sheet(sheetId).hiddenRows).toEqual({});
      expect(r.snapshot().sheet(sheetId).filteredRows).toEqual({});
      expect(Object.fromEntries(Object.entries(r.snapshot().document().sheets[sheetId].filters ?? {}).map(([id, f]) => [id, f.hiddenRows])))
        .toEqual(table ? {} : {default: {}});
      expect(Object.fromEntries(Object.entries(r.snapshot().document().tables).map(([id, t]) => [id, t.filter?.hiddenRows])))
        .toEqual(table ? {"table-1": {}} : {});
    });
  } finally {runtime.dispose();}
});
it("two added criteria each exclude a distinct row through undo redo and reload", async () => {
  const runtime = await fixture();
  try {
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 1, col: 2, input: "ok"}, {row: 5, col: 2, input: "ok"}]});
    await commit(runtime, set({1: x}));
    state(runtime, base, {2: true, 4: true});
    await history(runtime, set({1: x, 0: {type: "notEquals", value: "d"}, 2: {type: "nonBlank"}}), r =>
      state(r, base, {1: true, 2: true, 3: true, 4: true}));
  } finally {runtime.dispose();}
});
it.each([false, true])("Reapply clears only body manual hides and retains header totals exterior flags (table=%s)", async table => {
  const runtime = await fixture(undefined, table);
  try {
    if (table) await commit(runtime, {kind: "table.setTotalsVisible", tableId: "table-1", visible: true});
    await commit(runtime, {...set({1: x}, table), ...(table ? {} : {hasTotals: true})} as WorkbookCommand);
    const totalsRow = table ? 6 : 5;
    await commit(runtime, {kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [
      {index: 0, hidden: true}, {index: 1, hidden: true}, {index: totalsRow, hidden: true}, {index: 8, hidden: true},
    ]});
    expect(runtime.snapshot().sheet(sheetId).hiddenRows).toEqual(table ? {0: true, 1: true, 6: true, 8: true} : {0: true, 1: true, 5: true, 8: true});
    await history(runtime, reapply(table), r => {
      expect(r.snapshot().sheet(sheetId).hiddenRows).toEqual(table ? {0: true, 6: true, 8: true} : {0: true, 5: true, 8: true});
      expect(r.snapshot().sheet(sheetId).filteredRows).toEqual({2: true, 4: true});
      expect(Object.fromEntries(Object.entries(r.snapshot().document().sheets[sheetId].filters ?? {}).map(([id, f]) => [id, f.hiddenRows])))
        .toEqual(table ? {} : {default: {2: true, 4: true}});
      expect(Object.fromEntries(Object.entries(r.snapshot().document().tables).map(([id, t]) => [id, t.filter?.hiddenRows])))
        .toEqual(table ? {"table-1": {2: true, 4: true}} : {});
    });
  } finally {runtime.dispose();}
});

it("native decode rejects excluded rows on a headerless runtime-created table", async () => {
  const runtime = new HeadlessRuntime({rows: 10, cols: 5}, () => {});
  try {
    await commit(runtime, {kind: "table.create", sheetId, ...range, hasHeaders: false});
    const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    document.tables["table-1"].filter = {criteria: {1: x}, hiddenRows: {1: true}};
    const loaded = loadWorkbookRuntime(document, {}, () => {});
    if (loaded.status === "loaded") loaded.runtime.dispose();
    expect(loaded).toMatchObject({status: "rejected", message: "Invalid filter visibility snapshot with hidden table header."});
  } finally {runtime.dispose();}
});

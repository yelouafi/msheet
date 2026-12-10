import {expect, it, vi} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";

const sheetId = "sheet-1", range = {start: {row: 0, col: 0}, end: {row: 5, col: 2}};
const target = {kind: "range" as const, sheetId};
const filter = {kind: "filter.set" as const, target, range, hasHeaders: true, criteria: {2: {type: "oneOf" as const, values: ["x"]}}};
const sort = {kind: "range.sort" as const, sheetId, range, hasHeaders: true, keys: [{kind: "value" as const, col: 0, order: "asc" as const}]};
async function fixture(formula = (r: number) => `=IF($A$2="d",B${r},"z")`) {
  const runtime = createWorkbookRuntime({rows: 30, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
    ...["K", "T", "F"].map((input, col) => ({row: 0, col, input})),
    ...[["d", "x"], ["c", "y"], ["b", "x"], ["a", "y"], ["e", "x"]].flatMap((values, i) =>
      [...values, formula(i + 2)].map((input, col) => ({row: i + 1, col, input}))),
  ]})).status).toBe("committed");
  return runtime;
}
function values(runtime: WorkbookRuntime) {
  return [1, 2, 3, 4, 5].map(row => [0, 1, 2].map(col => runtime.snapshot().cell(sheetId, {row, col})?.value));
}
async function historyReload(runtime: WorkbookRuntime, command: WorkbookCommand, check: (r: WorkbookRuntime) => void) {
  const before = runtime.snapshot().document(), result = await runtime.execute(command);
  expect(result.status).toBe("committed");
  if (result.status !== "committed") throw new Error("Expected snapshot command");
  const after = runtime.snapshot().document(); check(runtime);
  await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after); check(runtime);
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw new Error("Expected snapshot reload");
  try {expect(loaded.runtime.snapshot().document()).toEqual(after); expect(loaded.report).not.toHaveProperty("changedFilterRows"); check(loaded.runtime);}
  finally {loaded.runtime.dispose();}
}
function visibility(runtime: WorkbookRuntime, hidden: Record<number, boolean> = {2: true, 4: true}) {
  expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual(hidden);
  expect(runtime.snapshot().sheet(sheetId).hiddenRows).toEqual({});
}
it.each(["P1", "P2", "P3", "P4"])("%s preserves the Excel snapshot through history and native reload", async probe => {
  const runtime = await fixture();
  try {
    expect((await runtime.execute(filter)).status).toBe("committed"); visibility(runtime);
    const command: WorkbookCommand = probe === "P4" ? {kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "q"}]} :
      {...sort, range: probe === "P1" ? {...range, end: {row: 5, col: 1}} : probe === "P3" ? {...range, start: {row: 1, col: 0}} : range, hasHeaders: probe !== "P3"};
    await historyReload(runtime, command, current => {
      visibility(current);
      expect(values(current)).toEqual(probe === "P4" ? [["q", "x", "z"], ["c", "y", "z"], ["b", "x", "z"], ["a", "y", "z"], ["e", "x", "z"]] :
        [["b", "x", "z"], ["c", "y", "z"], ["d", "x", "z"], ["a", "y", "z"], ["e", "x", "z"]]);
    });
  } finally {runtime.dispose();}
});
it.each([false, true])("R1 identical criteria re-evaluate stale visibility (table=%s)", async table => {
  const runtime = await fixture();
  try {
    if (table) await runtime.execute({kind: "table.create", sheetId, ...range});
    const command = table ? {kind: "filter.set" as const, target: {kind: "table" as const, sheetId, tableId: "table-1"}, criteria: filter.criteria} : filter;
    await runtime.execute(command); await runtime.execute(table ? sort : {...sort, range: {...range, end: {row: 5, col: 1}}});
    await historyReload(runtime, command, current => visibility(current, {1: true, 2: true, 3: true, 4: true, 5: true}));
    expect((await runtime.execute(command)).status).toBe("unchanged");
  } finally {runtime.dispose();}
});
it("Q2 takes one pass before visibility-dependent SUBTOTAL recalculation", async () => {
  const runtime = await fixture(r => `=IF(SUBTOTAL(103,$A$2:$A$6)=5,B${r},"y")`);
  try {
    await historyReload(runtime, filter, current => {
      visibility(current);
      expect(values(current)).toEqual([["d", "x", "y"], ["c", "y", "y"], ["b", "x", "y"], ["a", "y", "y"], ["e", "x", "y"]]);
    });
  } finally {runtime.dispose();}
});
it("Q3 inserted q,z row starts visible while old hidden rows shift", async () => {
  const runtime = await fixture();
  try {
    await runtime.execute({...filter, range: {...range, end: {row: 5, col: 1}}, criteria: {1: {type: "oneOf", values: ["x"]}}});
    await historyReload(runtime, {kind: "workbook.batch", commands: [
      {kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 3, count: 1},
      {kind: "cells.write", sheetId, writes: [{row: 3, col: 0, input: "q"}, {row: 3, col: 1, input: "z"}]},
    ]}, current => {
      visibility(current, {2: true, 5: true});
      expect([1, 2, 3, 4, 5, 6].map(row => [0, 1].map(col => current.snapshot().cell(sheetId, {row, col})?.value)))
        .toEqual([["d", "x"], ["c", "y"], ["q", "z"], ["b", "x"], ["a", "y"], ["e", "x"]]);
    });
  } finally {runtime.dispose();}
});
it.each(["P8", "P9", "P10"])("%s drops the snapshot and reveals every row", async probe => {
  const runtime = await fixture();
  try {
    if (probe !== "P10") await runtime.execute({kind: "table.create", sheetId, ...range});
    await runtime.execute({...filter, target: probe === "P10" ? target : {kind: "table", sheetId, tableId: "table-1"},
      range: probe === "P10" ? range : undefined, hasHeaders: probe === "P10" ? true : undefined, criteria: {1: {type: "oneOf", values: ["x"]}}});
    visibility(runtime);
    await historyReload(runtime, probe === "P8" ? {kind: "table.convertToRange", tableId: "table-1", hiddenHeaderPolicy: "reveal"} :
      probe === "P9" ? {kind: "table.setStyle", tableId: "table-1", options: {showHeaderRow: false}} :
        {kind: "sheet.spliceAxis", sheetId, axis: "column", operation: "delete", index: 1, count: 1}, current => {
      visibility(current, {});
      const document = current.snapshot().document();
      expect(Object.keys(document.sheets[sheetId].filters ?? {})).toEqual(probe === "P10" ? ["default"] : []);
      expect(Object.keys(document.tables)).toHaveLength(probe === "P8" || probe === "P10" ? 0 : 1);
      if (probe === "P10") {
        expect(document.sheets[sheetId].filters?.default.criteria).toEqual({});
        expect([1, 2, 3, 4, 5].map(row => current.snapshot().cell(sheetId, {row, col: 0})?.value)).toEqual(["d", "c", "b", "a", "e"]);
      } else {
        expect(values(current)).toEqual([["d", "x", "x"], ["c", "y", "y"], ["b", "x", "x"], ["a", "y", "y"], ["e", "x", "x"]]);
        if (probe === "P9") expect(document.tables["table-1"].filter).toBeUndefined();
      }
    });
  } finally {runtime.dispose();}
});
it("unrelated edit undo and recalculation retain a stale snapshot", async () => {
  const runtime = await fixture();
  try {
    await runtime.execute(filter); await runtime.execute(sort);
    await historyReload(runtime, {kind: "cells.write", sheetId, writes: [{row: 10, col: 7, input: "other"}]}, current => visibility(current));
    await historyReload(runtime, {kind: "workbook.recalculate", mode: "all"}, current => visibility(current));
  } finally {runtime.dispose();}
});
it("two owners retain independent snapshots when one is reset or removed", async () => {
  const runtime = await fixture();
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 8, col: 0, input: "H"}, {row: 9, col: 0, input: "x"}, {row: 10, col: 0, input: "y"}]});
    await runtime.execute({kind: "table.create", sheetId, start: {row: 8, col: 0}, end: {row: 10, col: 0}});
    const tableTarget = {kind: "table" as const, sheetId, tableId: "table-1"};
    await runtime.execute({kind: "filter.set", target: tableTarget, criteria: {0: {type: "oneOf", values: ["x"]}}});
    await runtime.execute(filter); visibility(runtime, {2: true, 4: true, 10: true});
    await historyReload(runtime, {...filter, criteria: {2: {type: "oneOf", values: ["y"]}}}, current => visibility(current, {1: true, 3: true, 5: true, 10: true}));
    await historyReload(runtime, {kind: "filter.remove", target: tableTarget}, current => visibility(current, {1: true, 3: true, 5: true}));
    await historyReload(runtime, {kind: "filter.remove", target}, current => visibility(current, {}));
  } finally {runtime.dispose();}
});
it.each([false, true])("row projection and sheet copy preserve snapshots (table=%s)", async table => {
  const runtime = await fixture();
  try {
    if (table) await runtime.execute({kind: "table.create", sheetId, ...range});
    await runtime.execute(table ? {kind: "filter.set", target: {kind: "table", sheetId, tableId: "table-1"}, criteria: filter.criteria} : filter);
    const splice = (operation: "insert" | "delete", index: number): WorkbookCommand => ({kind: "sheet.spliceAxis", sheetId, axis: "row", operation, index, count: 1});
    await historyReload(runtime, splice("insert", 0), current => visibility(current, {3: true, 5: true}));
    await historyReload(runtime, splice("insert", 3), current => visibility(current, {4: true, 6: true}));
    await historyReload(runtime, splice("delete", 0), current => visibility(current, {3: true, 5: true}));
    await historyReload(runtime, splice("delete", 3), current => visibility(current, {4: true}));
    await historyReload(runtime, {kind: "sheet.duplicate", sheetId, beforeSheetId: null}, current => {
      visibility(current, {4: true});
      expect(current.snapshot().document().sheetOrder).toEqual(["sheet-1", "sheet-2"]);
      expect(current.snapshot().sheet("sheet-2").filteredRows).toEqual({4: true});
      expect(current.snapshot().sheet("sheet-2").hiddenRows).toEqual({});
    });
  } finally {runtime.dispose();}
});
it("SUBTOTAL 103 updates once with a snapshot change and retains that count on other edits", async () => {
  const runtime = await fixture();
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 5, input: "=SUBTOTAL(103,A2:A6)"}]});
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 5})?.value).toEqual({kind: "number", value: 5});
    await historyReload(runtime, filter, current => {
      visibility(current); expect(current.snapshot().cell(sheetId, {row: 0, col: 5})?.value).toEqual({kind: "number", value: 3});
    });
    await historyReload(runtime, {kind: "cells.write", sheetId, writes: [{row: 10, col: 5, input: "1"}]}, current => {
      visibility(current); expect(current.snapshot().cell(sheetId, {row: 0, col: 5})?.value).toEqual({kind: "number", value: 3});
    });
  } finally {runtime.dispose();}
});

it("TODAY criterion stays visible after the clock advances and native reload", async () => {
  vi.useFakeTimers({toFake: ["Date"]}); vi.setSystemTime(new Date("2024-01-02T12:00:00Z"));
  const runtime = await fixture(r => `=IF(TODAY()=DATE(2024,1,2),B${r},"z")`);
  try {
    await runtime.execute(filter); visibility(runtime);
    vi.setSystemTime(new Date("2024-01-04T12:00:00Z"));
    await historyReload(runtime, {kind: "cells.write", sheetId, writes: [{row: 10, col: 5, input: "1"}]}, current => {
      visibility(current);
      expect([1, 2, 3, 4, 5].map(row => current.snapshot().cell(sheetId, {row, col: 2})?.value)).toEqual(["z", "z", "z", "z", "z"]);
    });
  } finally {runtime.dispose(); vi.useRealTimers();}
});
it("batch filter.set then range.sort uses the new snapshot and AF-SORT S1 literals", async () => {
  const runtime = await fixture();
  try {
    await historyReload(runtime, {kind: "workbook.batch", commands: [filter, sort]}, current => {
      visibility(current);
      expect(values(current)).toEqual([["b", "x", "z"], ["c", "y", "z"], ["d", "x", "z"], ["a", "y", "z"], ["e", "x", "z"]]);
    });
  } finally {runtime.dispose();}
});
it("snapshot changes refresh a Pivot consuming SUBTOTAL before publication", async () => {
  const runtime = await fixture();
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 5, input: "Count"}, {row: 1, col: 5, input: "=SUBTOTAL(103,A2:A6)"}]});
    await runtime.execute({kind: "sheet.create", name: "Report"});
    expect((await runtime.execute({kind: "pivot.create", name: "CountReport", sheetId: "sheet-2", anchor: {row: 0, col: 0},
      source: {kind: "range", sheetId, range: {start: {row: 0, col: 5}, end: {row: 1, col: 5}}, fieldIds: ["count"], refreshPolicy: "onSourceChange"},
      definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "count", caption: "Count", summarizeBy: "sum"}]},
    })).status).toBe("committed");
    await historyReload(runtime, filter, current => {
      visibility(current);
      expect(current.snapshot().document().results.pivots["pivot-1"]).toMatchObject({resultRevision: 2, sourceRevision: 2, sourceSnapshot: {records: [{count: {kind: "number", value: 3}}]}});
    });
  } finally {runtime.dispose();}
});
it.each([false, true])("whole-row moves project the region snapshot like manual row metadata (hidden source=%s)", async hiddenSource => {
  const runtime = await fixture();
  try {
    await runtime.execute({...filter, range: {...range, end: {row: 5, col: 9}}});
    await historyReload(runtime, {kind: "range.move", sourceSheetId: sheetId, targetSheetId: sheetId,
      sourceRange: {start: {row: hiddenSource ? 2 : 1, col: 0}, end: {row: hiddenSource ? 2 : 1, col: 16383}}, targetStart: {row: hiddenSource ? 3 : 2, col: 0}}, current => {
      visibility(current, hiddenSource ? {3: true, 4: true} : {4: true});
      expect([1, 2, 3, 4, 5].map(row => [0, 1].map(col => current.snapshot().cell(sheetId, {row, col})?.value)))
        .toEqual(hiddenSource ? [["d", "x"], [undefined, undefined], ["c", "y"], ["a", "y"], ["e", "x"]] :
          [[undefined, undefined], ["d", "x"], ["b", "x"], ["a", "y"], ["e", "x"]]);
    });
  } finally {runtime.dispose();}
});

it("table row resize clips snapshots and admits former totals and released rows visibly", async () => {
  const runtime = await fixture();
  try {
    await runtime.execute({kind: "table.create", sheetId, ...range});
    await runtime.execute({kind: "filter.set", target: {kind: "table", sheetId, tableId: "table-1"}, criteria: filter.criteria});
    const resize = {kind: "table.resizeRows" as const, tableId: "table-1", newRowsPolicy: "preserve" as const, totalsContentPolicy: "replace" as const};
    await historyReload(runtime, {...resize, bodyRows: 3}, current => visibility(current, {2: true}));
    await historyReload(runtime, {...resize, bodyRows: 5}, current => visibility(current, {2: true}));
    await historyReload(runtime, {kind: "table.setTotalsVisible", tableId: "table-1", visible: true}, current => {
      visibility(current, {2: true});
      expect(current.snapshot().tables["table-1"].range.end).toEqual({row: 6, col: 2});
    });
    await historyReload(runtime, {...resize, bodyRows: 6}, current => {
      visibility(current, {2: true});
      expect(current.snapshot().tables["table-1"].range.end).toEqual({row: 7, col: 2});
      expect(current.snapshot().cell(sheetId, {row: 6, col: 0})).toBeUndefined();
    });
    await historyReload(runtime, {...resize, bodyRows: 1}, current => visibility(current, {}));
    await historyReload(runtime, {...resize, bodyRows: 3}, current => visibility(current, {}));
  } finally {runtime.dispose();}
});

it("table splice projects hidden positions and table deletion drops only its owner", async () => {
  const runtime = await fixture();
  try {
    await runtime.execute({kind: "table.create", sheetId, ...range});
    await runtime.execute({kind: "filter.set", target: {kind: "table", sheetId, tableId: "table-1"}, criteria: filter.criteria});
    await historyReload(runtime, {kind: "table.spliceRows", tableId: "table-1", operation: "insert", index: 2, count: 1}, current => visibility(current, {2: true, 5: true}));
    await historyReload(runtime, {kind: "table.spliceRows", tableId: "table-1", operation: "delete", index: 1, count: 1}, current => visibility(current, {4: true}));
    await runtime.execute({...filter, range: {start: {row: 8, col: 0}, end: {row: 10, col: 0}}, criteria: {0: {type: "nonBlank"}}});
    visibility(runtime, {4: true, 9: true, 10: true});
    await historyReload(runtime, {kind: "table.delete", tableIds: ["table-1"]}, current => {
      visibility(current, {9: true, 10: true});
      expect(Object.keys(current.snapshot().tables)).toEqual([]);
      expect(Object.keys(current.snapshot().document().sheets[sheetId].filters ?? {})).toEqual(["default"]);
    });
  } finally {runtime.dispose();}
});

it("F1 batch restores visible SUBTOTAL after an intermediate calculation, with exact history and strict reload", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 5, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "H"}, {row: 1, col: 0, input: "x"}, {row: 2, col: 0, input: "y"},
    ]})).status).toBe("committed");
    await historyReload(runtime, {kind: "workbook.batch", commands: [
      {kind: "filter.set", target, range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, criteria: {0: {type: "equals", value: "x"}}},
      {kind: "cells.write", sheetId, writes: [{row: 0, col: 3, input: "=SUBTOTAL(103,A2:A3)"}]},
      {kind: "filter.remove", target},
    ]}, current => {
      visibility(current, {});
      expect(current.snapshot().document().sheets[sheetId].filters).toBeUndefined();
      expect(current.snapshot().cell(sheetId, {row: 0, col: 3})?.value).toEqual({kind: "number", value: 2});
    });
  } finally {runtime.dispose();}
});
it.each(["range", "table"] as const)("F2 %s snapshot evaluates visibility-current values in a batch exactly as sequential commands", async kind => {
  const runtimes = [0, 1].map(() => createWorkbookRuntime({rows: 10, cols: 5, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {}));
  try {
    const commands: Exclude<WorkbookCommand, {kind: "workbook.batch"}>[] = [
      {kind: "filter.set", target, range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, criteria: {0: {type: "equals", value: "x"}}},
      {kind: "filter.set", target: kind === "table" ? {kind, sheetId, tableId: "table-1"} : {...target, filterId: "count"},
        ...(kind === "range" ? {range: {start: {row: 0, col: 2}, end: {row: 2, col: 2}}} : {}), criteria: {2: {type: "equals", value: 1}}},
    ];
    for (const [index, runtime] of runtimes.entries()) {
      expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
        {row: 0, col: 0, input: "H"}, {row: 1, col: 0, input: "x"}, {row: 2, col: 0, input: "y"},
        {row: 0, col: 2, input: "Count"}, {row: 1, col: 2, input: "=SUBTOTAL(103,A2:A3)"}, {row: 2, col: 2, input: "=SUBTOTAL(103,A2:A3)"},
      ]})).status).toBe("committed");
      if (kind === "table") expect((await runtime.execute({kind: "table.create", sheetId, start: {row: 0, col: 2}, end: {row: 2, col: 2}})).status).toBe("committed");
      if (index === 0) for (const command of commands) expect((await runtime.execute(command)).status).toBe("committed");
      else expect((await runtime.execute({kind: "workbook.batch", commands})).status).toBe("committed");
      visibility(runtime, {2: true});
      const document = runtime.snapshot().document();
      expect(Object.keys(document.tables)).toEqual(kind === "table" ? ["table-1"] : []);
      expect(Object.keys(document.sheets[sheetId].filters ?? {})).toEqual(kind === "table" ? ["default"] : ["default", "count"]);
      expect(document.sheets[sheetId].filters?.default.hiddenRows).toEqual({2: true});
      expect(kind === "table" ? document.tables["table-1"].filter?.hiddenRows : document.sheets[sheetId].filters?.count.hiddenRows).toEqual({});
      expect([1, 2].map(row => runtime.snapshot().cell(sheetId, {row, col: 2})?.value)).toEqual([{kind: "number", value: 1}, {kind: "number", value: 1}]);
    }
    expect(runtimes[1].snapshot().document().sheets).toEqual(runtimes[0].snapshot().document().sheets);
    expect(runtimes[1].snapshot().document().tables).toEqual(runtimes[0].snapshot().document().tables);
  } finally {for (const runtime of runtimes) runtime.dispose();}
});
it("F5 whole-row cut onto a hidden table body clears its snapshot through history and reload", async () => {
  const runtime = await fixture();
  try {
    expect((await runtime.execute({kind: "table.create", sheetId, ...range})).status).toBe("committed");
    expect((await runtime.execute({kind: "filter.set", target: {kind: "table", sheetId, tableId: "table-1"}, criteria: filter.criteria})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 8, col: 0, input: "replacement"}]})).status).toBe("committed");
    visibility(runtime);
    await historyReload(runtime, {kind: "range.move", sourceSheetId: sheetId, targetSheetId: sheetId,
      sourceRange: {start: {row: 8, col: 0}, end: {row: 8, col: 16383}}, targetStart: {row: 2, col: 0}}, current => {
      visibility(current, {4: true});
      expect(current.snapshot().document().tables["table-1"].filter?.hiddenRows).toEqual({4: true});
      expect(current.snapshot().cell(sheetId, {row: 2, col: 0})?.value).toBe("replacement");
      expect(current.snapshot().cell(sheetId, {row: 8, col: 0})).toBeUndefined();
    });
  } finally {runtime.dispose();}
});

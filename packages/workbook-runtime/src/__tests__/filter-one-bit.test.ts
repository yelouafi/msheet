import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {WorkbookRuntime as HeadlessRuntime} from "../WorkbookRuntime";
import {prepareWorkbookCommand} from "../prepare-command";
import {createWorkbookFormulaEnvironment} from "../captured-formula-function-packs";
import {ownData} from "../internal/owned-data";
import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";

const sheetId = "sheet-1", range = {start: {row: 0, col: 0}, end: {row: 5, col: 2}};
const target = {kind: "range" as const, sheetId};
const tableTarget = {kind: "table" as const, sheetId, tableId: "table-1"};
const criteria = {1: {type: "oneOf" as const, values: ["x"]}};
const apply = {kind: "filter.set" as const, target, range, criteria};
const visibility = (writes: {index: number; hidden: boolean}[]): WorkbookCommand => ({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes});
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const result = await runtime.execute(command);
  expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error("Expected commit");
  return result;
}
async function fixture(table = false, rows = 10) {
  const runtime = new HeadlessRuntime({rows, cols: 8, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  await commit(runtime, {kind: "cells.write", sheetId, writes: [
    ...["K", "T", "N"].map((input, col) => ({row: 0, col, input})),
    ...[["d", "x", "1"], ["c", "y", "2"], ["b", "x", "3"], ["a", "y", "4"], ["e", "x", "5"]]
      .flatMap((values, index) => values.map((input, col) => ({row: index + 1, col, input}))),
    {row: 0, col: 7, input: "=SUBTOTAL(103,A2:A6)"},
  ]});
  if (table) await commit(runtime, {kind: "table.create", sheetId, ...range});
  return runtime;
}
function assertState(runtime: WorkbookRuntime, filtered: Record<number, true>, manual: Record<number, boolean>,
  owners: {ranges: Record<string, Record<number, true>>; tables: Record<string, Record<number, true> | null>}, deletedColumn = false) {
  const snapshot = runtime.snapshot(), document = snapshot.document();
  expect(snapshot.sheet(sheetId).filteredRows).toEqual(filtered);
  expect(snapshot.sheet(sheetId).hiddenRows).toEqual(manual);
  expect(Object.fromEntries(Object.entries(document.sheets[sheetId].filters ?? {}).map(([id, filter]) => [id, filter.hiddenRows]))).toEqual(owners.ranges);
  expect(Object.fromEntries(Object.entries(document.tables).map(([id, table]) => [id, table.filter?.hiddenRows ?? null]))).toEqual(owners.tables);
  expect([1, 2, 3, 4, 5].map(row => [0, 1].map(col => snapshot.cell(sheetId, {row, col})?.value)))
    .toEqual(deletedColumn ? [["d", {kind: "number", value: 1}], ["c", {kind: "number", value: 2}], ["b", {kind: "number", value: 3}], ["a", {kind: "number", value: 4}], ["e", {kind: "number", value: 5}]] :
      [["d", "x"], ["c", "y"], ["b", "x"], ["a", "y"], ["e", "x"]]);
}
async function historyReload(runtime: WorkbookRuntime, command: WorkbookCommand, check: (runtime: WorkbookRuntime) => void) {
  const observed = {start: {row: 0, col: 0}, end: {row: 5, col: 3}};
  const before = runtime.snapshot().document(), beforeCells = runtime.snapshot().cells(sheetId, observed);
  const result = await commit(runtime, command), after = runtime.snapshot().document(), afterCells = runtime.snapshot().cells(sheetId, observed);
  check(runtime);
  await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
  expect(runtime.snapshot().cells(sheetId, observed)).toEqual(beforeCells);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  expect(runtime.snapshot().cells(sheetId, observed)).toEqual(afterCells); check(runtime);
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  try {expect(loaded.runtime.snapshot().document()).toEqual(after); check(loaded.runtime);} finally {loaded.runtime.dispose();}
}

it.each([false, true])("Q1 manual unhide shows a filtered row; identical criteria override manual hides (table=%s)", async table => {
  const runtime = await fixture(table), command = table ? {...apply, target: tableTarget, range: undefined} : apply;
  const owners = (rows: Record<number, true>): Parameters<typeof assertState>[3] => table ? {ranges: {}, tables: {"table-1": rows}} : {ranges: {default: rows}, tables: {}};
  try {
    await commit(runtime, command);
    assertState(runtime, {2: true, 4: true}, {}, owners({2: true, 4: true}));
    await historyReload(runtime, visibility([{index: 1, hidden: true}, {index: 2, hidden: false}]), r => {
      assertState(r, {4: true}, {1: true}, owners({4: true}));
      expect(r.snapshot().cell(sheetId, {row: 0, col: 7})?.value).toEqual({kind: "number", value: 3});
    });
    await historyReload(runtime, command, r => assertState(r, {2: true, 4: true}, {}, owners({2: true, 4: true})));
  } finally {runtime.dispose();}
});
it.each([false, true])("P6a/b/c clearing criteria or removing reveals manual hides (table=%s)", async table => {
  for (const probe of ["P6a", "P6b", "P6c"]) {
    const runtime = await fixture(table), command = table ? {...apply, target: tableTarget, range: undefined} : apply;
    try {
      await commit(runtime, probe === "P6c" ? {...command, criteria: {...criteria, 0: {type: "nonBlank"}}} : command);
      await commit(runtime, visibility([{index: 3, hidden: true}]));
      const next: WorkbookCommand = probe === "P6b" ? {kind: "filter.remove", target: command.target} :
        {...command, criteria: probe === "P6c" ? {0: {type: "nonBlank"}} : {}};
      await historyReload(runtime, next, r => {
        assertState(r, {}, {}, table ? {ranges: {}, tables: {"table-1": probe === "P6b" ? null : {}}} :
          {ranges: probe === "P6b" ? {} : {default: {}}, tables: {}});
        if (probe === "P6c") expect(table ? r.snapshot().document().tables["table-1"].filter?.criteria :
          r.snapshot().document().sheets[sheetId].filters?.default.criteria).toEqual({0: {type: "nonBlank"}});
      });
    } finally {runtime.dispose();}
  }
});
it("M1 creating an empty filter reveals its body and removal keeps it visible", async () => {
  const runtime = await fixture();
  try {
    await commit(runtime, visibility([{index: 3, hidden: true}]));
    await historyReload(runtime, {...apply, criteria: {}}, r => assertState(r, {}, {}, {ranges: {default: {}}, tables: {}}));
    await historyReload(runtime, {kind: "filter.remove", target}, r => assertState(r, {}, {}, {ranges: {}, tables: {}}));
  } finally {runtime.dispose();}
});
it.each(["M2", "M3", "M4", "M5"])("%s dropping a filter region reveals every body row", async probe => {
  const table = probe !== "M4", runtime = await fixture(table);
  try {
    await commit(runtime, table ? {...apply, target: tableTarget, range: undefined} : apply);
    await commit(runtime, visibility([{index: 3, hidden: true}]));
    const command: WorkbookCommand = probe === "M2" ? {kind: "table.convertToRange", tableId: "table-1", hiddenHeaderPolicy: "reveal"} :
      probe === "M3" ? {kind: "table.setStyle", tableId: "table-1", options: {showHeaderRow: false}} :
      probe === "M4" ? {kind: "sheet.spliceAxis", sheetId, axis: "column", operation: "delete", index: 1, count: 1} :
        {kind: "table.delete", tableIds: ["table-1"]};
    await historyReload(runtime, command, r => assertState(r, {}, {}, {ranges: probe === "M4" ? {default: {}} : {}, tables: probe === "M3" ? {"table-1": null} : {}}, probe === "M4"));
  } finally {runtime.dispose();}
});
it.each(["writes", "ranges", "wholeSheet"])("filter-only unhide is prepared and clears every overlapping owner (%s)", async mode => {
  const runtime = await fixture(true);
  try {
    await commit(runtime, {...apply, target: tableTarget, range: undefined});
    await commit(runtime, {...apply, criteria: {0: {type: "oneOf", values: ["d", "b", "a"]}}});
    assertState(runtime, {2: true, 4: true, 5: true}, {}, {ranges: {default: {2: true, 5: true}}, tables: {"table-1": {2: true, 4: true}}});
    const command: WorkbookCommand = mode === "writes" ? visibility([{index: 2, hidden: false}]) :
      {kind: "sheet.setAxisRangeVisibility", sheetId, axis: "row", ranges: [{start: mode === "wholeSheet" ? 0 : 2, end: mode === "wholeSheet" ? 9 : 2}], hidden: false};
    const prepared = prepareWorkbookCommand(runtime.read(), ownData(command), createWorkbookFormulaEnvironment({formulaFunctionPacks: FORMULA_FUNCTION_PACKS})); expect(prepared.status).toBe("prepared");
    await historyReload(runtime, command, r => {
      assertState(r, mode === "wholeSheet" ? {} : {4: true, 5: true}, {}, {
        ranges: {default: mode === "wholeSheet" ? {} : {5: true}}, tables: {"table-1": mode === "wholeSheet" ? {} : {4: true}},
      });
      expect(r.snapshot().cell(sheetId, {row: 0, col: 7})?.value).toEqual({kind: "number", value: mode === "wholeSheet" ? 5 : 3});
    });
    expect((await runtime.execute(command)).status).toBe("unchanged");
  } finally {runtime.dispose();}
});
it("lastVisibleAxisEntry uses the candidate union for an atomic unhide/hide swap", async () => {
  const runtime = await fixture(false, 6);
  try {
    await commit(runtime, apply);
    await commit(runtime, visibility([{index: 0, hidden: true}, {index: 1, hidden: true}, {index: 5, hidden: true}]));
    await historyReload(runtime, visibility([{index: 2, hidden: false}, {index: 3, hidden: true}]), r =>
      assertState(r, {4: true}, {0: true, 1: true, 3: true, 5: true}, {ranges: {default: {4: true}}, tables: {}}));
  } finally {runtime.dispose();}
});
it("collapsed groups still hide a manually unhidden snapshot row", async () => {
  const runtime = await fixture();
  try {
    await commit(runtime, apply);
    await commit(runtime, {kind: "outline.create", sheetId, axis: "row", start: 2, end: 2, collapsed: true});
    await historyReload(runtime, visibility([{index: 2, hidden: false}]), r => {
      assertState(r, {4: true}, {}, {ranges: {default: {4: true}}, tables: {}});
      expect(r.snapshot().visibleRanges(sheetId, [{start: {row: 2, col: 0}, end: {row: 2, col: 2}}])).toEqual([]);
      expect(r.snapshot().sheet(sheetId).rowGroups).toEqual([{id: "outline-1", start: 2, end: 2, collapsed: true}]);
      expect(r.snapshot().cell(sheetId, {row: 0, col: 7})?.value).toEqual({kind: "number", value: 3});
    });
  } finally {runtime.dispose();}
});
it("geometry changes clear old and new bodies while header totals and outside hides survive", async () => {
  const runtime = await fixture();
  try {
    await commit(runtime, {...apply, hasTotals: true});
    await commit(runtime, visibility([{index: 0, hidden: true}, {index: 1, hidden: true}, {index: 5, hidden: true}, {index: 6, hidden: true}, {index: 7, hidden: true}, {index: 9, hidden: true}]));
    await historyReload(runtime, {...apply, range: {start: {row: 6, col: 0}, end: {row: 9, col: 2}}, criteria: {}}, r =>
      assertState(r, {}, {0: true, 5: true, 6: true, 9: true}, {ranges: {default: {}}, tables: {}}));
  } finally {runtime.dispose();}
});
it("owner A clears only its body; outside manual hides survive every filter command", async () => {
  const runtime = await fixture();
  const ownerB = {...apply, target: {...target, filterId: "B"}, range: {start: {row: 6, col: 0}, end: {row: 7, col: 2}}, criteria: {}};
  try {
    await commit(runtime, apply); await commit(runtime, visibility([{index: 3, hidden: true}, {index: 8, hidden: true}]));
    await historyReload(runtime, ownerB, r => assertState(r, {2: true, 4: true}, {3: true, 8: true}, {ranges: {default: {2: true, 4: true}, B: {}}, tables: {}}));
    await historyReload(runtime, apply, r => assertState(r, {2: true, 4: true}, {8: true}, {ranges: {default: {2: true, 4: true}, B: {}}, tables: {}}));
    await historyReload(runtime, {...apply, criteria: {}}, r => assertState(r, {}, {8: true}, {ranges: {default: {}, B: {}}, tables: {}}));
    await historyReload(runtime, {kind: "filter.remove", target}, r => assertState(r, {}, {8: true}, {ranges: {B: {}}, tables: {}}));
  } finally {runtime.dispose();}
});

it.each([false, true])("native decode normalizes absent snapshots and encode writes them (table=%s)", async table => {
  const runtime = await fixture(table);
  try {
    await commit(runtime, table ? {...apply, target: tableTarget, range: undefined, criteria: {}} : {...apply, criteria: {}});
    const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    if (table) delete document.tables["table-1"].filter.hiddenRows;
    else delete document.sheets[sheetId].filters.default.hiddenRows;
    const loaded = loadWorkbookRuntime(document, {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    try {assertState(loaded.runtime, {}, {}, table ? {ranges: {}, tables: {"table-1": {}}} : {ranges: {default: {}}, tables: {}});}
    finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
it.each(["remove", "convert", "header", "delete"])("%s clears manual-only body hides with current published calculations", async path => {
  const runtime = await fixture(true);
  try {
    await commit(runtime, {...apply, target: tableTarget, range: undefined, criteria: {}});
    await commit(runtime, visibility([{index: 3, hidden: true}, {index: 8, hidden: true}]));
    const command: WorkbookCommand = path === "remove" ? {kind: "filter.remove", target: tableTarget} :
      path === "convert" ? {kind: "table.convertToRange", tableId: "table-1", hiddenHeaderPolicy: "reveal"} :
      path === "header" ? {kind: "table.setStyle", tableId: "table-1", options: {showHeaderRow: false}} :
        {kind: "table.delete", tableIds: ["table-1"]};
    await historyReload(runtime, command, r => {
      assertState(r, {}, {8: true}, {ranges: {}, tables: path === "remove" || path === "header" ? {"table-1": null} : {}});
      expect(r.snapshot().cell(sheetId, {row: 0, col: 7})?.value).toEqual({kind: "number", value: 5});
    });
  } finally {runtime.dispose();}
});
it("table criterion-column deletion clears its manual body flags", async () => {
  const runtime = await fixture(true);
  try {
    await commit(runtime, {...apply, target: tableTarget, range: undefined});
    await commit(runtime, visibility([{index: 3, hidden: true}, {index: 8, hidden: true}]));
    await historyReload(runtime, {kind: "sheet.spliceAxis", sheetId, axis: "column", operation: "delete", index: 1, count: 1}, r =>
      assertState(r, {}, {8: true}, {ranges: {}, tables: {"table-1": {}}}, true));
  } finally {runtime.dispose();}
});

it("manual unhide uses formatRows protection without an AutoFilter permission", async () => {
  const runtime = await fixture();
  try {
    await commit(runtime, apply);
    await commit(runtime, {kind: "sheet.protect", sheetId, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, formatRows: true, autoFilter: false}}});
    await historyReload(runtime, visibility([{index: 2, hidden: false}]), r =>
      assertState(r, {4: true}, {}, {ranges: {default: {4: true}}, tables: {}}));
    await commit(runtime, {kind: "sheet.unprotect", sheetId});
    await commit(runtime, {kind: "sheet.protect", sheetId, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, formatRows: false, autoFilter: true}}});
    const before = runtime.snapshot();
    expect(await runtime.execute(visibility([{index: 4, hidden: false}]))).toMatchObject({status: "rejected", code: "worksheetProtected"});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});

it.each([false, true])("first filter application evaluates recalculated SUBTOTAL after clearing manual rows (table=%s)", async table => {
  const runtime = new HeadlessRuntime({rows: 8, cols: 4, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  try {
    await commit(runtime, {kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "K"}, {row: 0, col: 1, input: "B"}, {row: 3, col: 0, input: "x"},
      {row: 1, col: 1, input: "=SUBTOTAL(103,A4)"}, {row: 2, col: 1, input: "1"}, {row: 3, col: 1, input: "1"},
    ]});
    const bodyRange = {start: {row: 0, col: 0}, end: {row: 3, col: 1}};
    if (table) await commit(runtime, {kind: "table.create", sheetId, ...bodyRange});
    await commit(runtime, visibility([{index: 3, hidden: true}]));
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 1})?.value).toEqual({kind: "number", value: 0});
    await historyReload(runtime, {kind: "filter.set", target: table ? tableTarget : target,
      ...(table ? {} : {range: bodyRange}), criteria: {1: {type: "greaterThan", value: 0}}}, r => {
      expect(r.snapshot().cell(sheetId, {row: 1, col: 1})?.value).toEqual({kind: "number", value: 1});
      expect(r.snapshot().sheet(sheetId)).toMatchObject({hiddenRows: {}, filteredRows: {}});
      expect(table ? r.snapshot().document().tables["table-1"].filter?.hiddenRows :
        r.snapshot().document().sheets[sheetId].filters?.default.hiddenRows).toEqual({});
    });
  } finally {runtime.dispose();}
});
it.each(["range shift left", "table shift left", "table shrink"])("%s clears manual body hides on criterion removal", async path => {
  const table = path !== "range shift left", runtime = await fixture(table);
  try {
    // Put the last criterion in column C so shrinking removes it.
    await commit(runtime, {...apply, target: table ? tableTarget : target, ...(table ? {range: undefined} : {}),
      criteria: {2: {type: "greaterThan", value: 2}}});
    await commit(runtime, visibility([{index: 3, hidden: true}, {index: 8, hidden: true}]));
    const command: WorkbookCommand = path === "table shrink" ?
      {kind: "table.resizeColumns", tableId: "table-1", columns: 2, totalsContentPolicy: "reject"} :
      {kind: "range.shiftCells", sheetId, axis: "column", operation: "delete", range: {start: {row: 0, col: 2}, end: {row: 5, col: 2}}};
    await historyReload(runtime, command, r => assertState(r, {}, {8: true},
      {ranges: table ? {} : {default: {}}, tables: table ? {"table-1": path === "table shrink" ? null : {}} : {}}));
  } finally {runtime.dispose();}
});
it("sparse unhide of 3000 alternating rows commits under default calculation limits", async () => {
  const runtime = new HeadlessRuntime({rows: 6002, cols: 2}, () => {});
  try {
    await commit(runtime, {kind: "filter.set", target, range: {start: {row: 0, col: 0}, end: {row: 6000, col: 0}},
      criteria: {0: {type: "nonBlank"}}});
    expect(Object.keys(runtime.snapshot().sheet(sheetId).filteredRows)).toHaveLength(6000);
    await commit(runtime, {kind: "sheet.setAxisRangeVisibility", sheetId, axis: "row", hidden: false,
      ranges: Array.from({length: 3000}, (_, index) => ({start: index * 2 + 1, end: index * 2 + 1})).reverse()});
    const flags = runtime.snapshot().sheet(sheetId).filteredRows;
    expect(Object.keys(flags)).toHaveLength(3000);
    for (let row = 1; row <= 6000; row++) expect(flags[row]).toBe(row % 2 === 0 ? true : undefined);
    expect(runtime.snapshot().document().sheets[sheetId].filters?.default.hiddenRows).toEqual(flags);
  } finally {runtime.dispose();}
});
it("manual unhide isolates table snapshots on different sheets at the same row", async () => {
  const runtime = await fixture(true);
  try {
    await commit(runtime, {...apply, target: tableTarget, range: undefined});
    await commit(runtime, {kind: "sheet.createFromRows", name: "Other", rows: [["K"], ["x"], ["y"], ["x"]]});
    await commit(runtime, {kind: "table.create", sheetId: "sheet-2", start: {row: 0, col: 0}, end: {row: 3, col: 0}});
    await commit(runtime, {kind: "filter.set", target: {kind: "table", sheetId: "sheet-2", tableId: "table-2"}, criteria: {0: {type: "equals", value: "x"}}});
    const other = runtime.snapshot().document().tables["table-2"];
    expect(other.filter?.hiddenRows).toEqual({2: true});
    await historyReload(runtime, visibility([{index: 2, hidden: false}]), r => {
      expect(Object.keys(r.snapshot().document().tables)).toHaveLength(2);
      expect(r.snapshot().document().tables["table-1"].filter?.hiddenRows).toEqual({4: true});
      expect(r.snapshot().document().tables["table-2"]).toEqual(other);
      expect(r.snapshot().sheet("sheet-2").filteredRows).toEqual({2: true});
    });
  } finally {runtime.dispose();}
});
it("table totals stay manually hidden through filter application and removal", async () => {
  const runtime = await fixture(true);
  try {
    await commit(runtime, {kind: "table.setTotalsVisible", tableId: "table-1", visible: true});
    expect(runtime.snapshot().document().tables["table-1"].range.end.row).toBe(6);
    await commit(runtime, visibility([{index: 3, hidden: true}, {index: 6, hidden: true}]));
    await historyReload(runtime, {...apply, target: tableTarget, range: undefined}, r =>
      assertState(r, {2: true, 4: true}, {6: true}, {ranges: {}, tables: {"table-1": {2: true, 4: true}}}));
    await commit(runtime, visibility([{index: 3, hidden: true}]));
    await historyReload(runtime, {kind: "filter.remove", target: tableTarget}, r =>
      assertState(r, {}, {6: true}, {ranges: {}, tables: {"table-1": null}}));
  } finally {runtime.dispose();}
});
it("filter body clearing removes visible manual entries while preserving outside entries", async () => {
  const runtime = await fixture();
  try {
    const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    document.sheets[sheetId].hiddenRows = {3: false, 8: false};
    const loaded = loadWorkbookRuntime(document, {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(loaded.runtime.snapshot().sheet(sheetId).hiddenRows).toEqual({3: false, 8: false});
      await historyReload(loaded.runtime, {...apply, criteria: {}}, r =>
        assertState(r, {}, {8: false}, {ranges: {default: {}}, tables: {}}));
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

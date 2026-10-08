import {expect, it} from "vitest";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {loadWorkbookRuntime, type WorkbookCommand} from "../index";
import {validateTableResizePlacement} from "../features/table-resize-placement";
import {createCalculationBudget, DEFAULT_CALCULATION_LIMITS} from "../model/calculation-limits";
const sheetId = "sheet-1";
it("rejects the original reverse merge, table, sort and border collisions", async () => {
  const runtime = new WorkbookRuntime({rows: 30, cols: 10}, () => {});
  const commit = async (command: WorkbookCommand) => {const outcome = await runtime.execute(command); expect(outcome.status, JSON.stringify(outcome)).toBe("committed");};
  const reject = async (command: WorkbookCommand) => {const before = runtime.snapshot(); expect((await runtime.execute(command)).status).toBe("rejected"); expect(runtime.snapshot()).toBe(before);};
  try {
    await commit({kind: "cells.write", sheetId, writes: [["Region", "Sales"], ["North", "10"], ["South", "20"]].flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
    await commit({kind: "pivot.create", name: "Sales Pivot", sheetId, anchor: {row: 5, col: 0}, source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["sales-source:field:1", "sales-source:field:2"]},
      definition: {rowFieldIds: ["sales-source:field:1"], columnFieldIds: [], filters: [], measures: [{id: "sales-sum", sourceFieldId: "sales-source:field:2", caption: "Sum of Sales", summarizeBy: "sum"}]}});
    const header = {start: {row: 5, col: 0}, end: {row: 5, col: 1}};
    expect(runtime.snapshot().mergeOptions(sheetId, header).modes.all.status).toBe("unavailable");
    await reject({kind: "cells.merge", sheetId, range: header, mode: "all", coveredContent: "discard"}); expect(runtime.snapshot().document().sheets[sheetId].merges).toEqual({});
    await reject({kind: "table.create", sheetId, start: header.start, end: {row: 6, col: 1}, hasHeaders: true});
    await commit({kind: "table.create", sheetId, start: {row: 3, col: 0}, end: {row: 4, col: 1}, hasHeaders: true});
    await reject({kind: "table.setTotalsVisible", tableId: "table-1", visible: true}); expect(runtime.snapshot().tables["table-1"].range).toEqual({start: {row: 3, col: 0}, end: {row: 4, col: 1}});
    // Supported row resizing reaches the same generated boundary through the
    // runtime coordinator, preserving the whole adjacent table on rejection.
    await reject({kind: "table.resizeRows", tableId: "table-1", bodyRows: 2, newRowsPolicy: "preserve", totalsContentPolicy: "reject"});
    await commit({kind: "table.create", sheetId, start: {row: 5, col: 3}, end: {row: 6, col: 4}, hasHeaders: true});
    const before = runtime.snapshot(), state = runtime.read().state, table = state.document.tables["table-2"];
    // Current commands resize the bottom/right edges. The original proposed
    // leftward B6:E7 extent is checked by their shared placement participant.
    expect(() => validateTableResizePlacement(table, {...table, range: {start: {row: 5, col: 1}, end: {row: 6, col: 4}}}, "reject", {
      sheet: state.document.sheets[sheetId], tables: Object.values(state.document.tables), calculated: state.calculation.cells[sheetId] ?? null, generated: state.calculation.generated[sheetId],
    }, createCalculationBudget(DEFAULT_CALCULATION_LIMITS))).toThrow("Resized table overlaps merged or generated cells.");
    expect(runtime.snapshot()).toBe(before); expect(runtime.snapshot().tables["table-2"].range).toEqual({start: {row: 5, col: 3}, end: {row: 6, col: 4}});
    await commit({kind: "cells.write", sheetId, writes: ["Sort", "2", "1", "3"].map((input, index) => ({row: 5 + index, col: 2, input}))});
    await reject({kind: "range.sort", sheetId, range: {start: {row: 5, col: 0}, end: {row: 8, col: 2}}, hasHeaders: true, keys: [{kind: "value", col: 2, order: "asc"}]});
    expect(runtime.snapshot().cell(sheetId, {row: 6, col: 2})?.value).toEqual({kind: "number", value: 2}); expect(runtime.snapshot().cell(sheetId, {row: 7, col: 2})?.value).toEqual({kind: "number", value: 1});
    await reject({kind: "cells.borders", sheetId, writes: [{row: 5, col: 0, side: "bottom", style: {color: "#ff0000", width: 1, lineStyle: "solid"}}]});
    expect(runtime.snapshot().document().sheets[sheetId].borderEdges).toEqual({}); expect(runtime.snapshot().cell(sheetId, {row: 5, col: 0})?.value).toBe("Region"); expect(runtime.snapshot().cell(sheetId, {row: 8, col: 1})?.value).toEqual({kind: "number", value: 30});
    const saved = JSON.parse(JSON.stringify(runtime.snapshot().document())), loaded = loadWorkbookRuntime(saved, {}, () => {}); expect(loaded.status).toBe("loaded"); if (loaded.status === "loaded") {try {expect(loaded.runtime.snapshot().document()).toEqual(saved);} finally {loaded.runtime.dispose();}}
  } finally {runtime.dispose();}
});

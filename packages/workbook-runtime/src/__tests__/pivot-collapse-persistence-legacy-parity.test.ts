import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";
const sheetId = "sheet-1", pivotId = "pivot-1";
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const outcome = await runtime.execute(command); expect(outcome.status, JSON.stringify(outcome)).toBe("committed"); if (outcome.status !== "committed") throw Error("Expected commit"); return outcome;
}
async function checkCollapsed(axis: "row" | "column") {
  const runtime = createWorkbookRuntime({rows: 30, cols: 10}, () => {}), columns = axis === "column";
  const rows = columns ? [["Region", "Year", "Quarter", "Sales"], ["East", "FY25", "Q1", "20"], ["East", "FY25", "Q2", "10"], ["West", "FY25", "Q1", "5"], ["West", "FY26", "Q1", "7"]]
    : [["Region", "City", "Sales"], ["East", "Boston", "20"], ["East", "Cambridge", "10"], ["West", "Miami", "30"]];
  const fields = rows[0].map((_, index) => `${columns ? "column-collapse-source" : "collapse-source"}:field:${index + 1}`), collapseKey = columns ? "collapsedColumnMemberIds" : "collapsedRowMemberIds", treeKey = columns ? "columnTree" : "rowTree";
  try {
    await commit(runtime, {kind: "cells.write", sheetId, writes: rows.flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
    await commit(runtime, {kind: "pivot.create", name: columns ? "Collapsed Columns" : "Collapsed Sales", sheetId, anchor: {row: 6, col: 0},
      source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: rows.length - 1, col: fields.length - 1}}, fieldIds: fields},
      definition: {rowFieldIds: columns ? [fields[0]] : fields.slice(0, 2), columnFieldIds: columns ? fields.slice(1, 3) : [], filters: [], measures: [{id: columns ? "column-collapse-sales" : "collapse-sales", sourceFieldId: fields.at(-1)!, caption: "Sum of Sales", summarizeBy: "sum"}]}});
    const first = runtime.snapshot().document().results.pivots[pivotId].result[treeKey][0]; expect(first.value).toBe(columns ? "FY25" : "East"); const id = first.id;
    const before = runtime.snapshot(), collapsed = await commit(runtime, {kind: "pivot.setDefinitions", updates: [{pivotId, definition: {...before.pivotEditor(pivotId)!.report.definition, [collapseKey]: [id]}}]}), after = runtime.snapshot();
    const valueCoord = columns ? {row: 9, col: 1} : {row: 7, col: 2};
    const check = (current: WorkbookRuntime, total: number) => {
      const snapshot = current.snapshot(); expect(snapshot.pivotEditor(pivotId)?.report.definition[collapseKey]).toEqual([id]);
      expect(snapshot.document().results.pivots[pivotId].layout).toMatchObject(columns ? {width: 4, height: 6} : {width: 3, height: 4});
      expect(snapshot.document().results.pivots[pivotId].result[treeKey][0].id).toBe(id);
      expect(snapshot.cell(sheetId, columns ? {row: 6, col: 1} : {row: 7, col: 0})?.value).toBe(columns ? "FY25" : "East");
      expect(snapshot.cell(sheetId, {row: 7, col: 1})?.value).toBeNull(); expect(snapshot.cell(sheetId, valueCoord)?.value).toEqual({kind: "number", value: total});
    };
    check(runtime, 30);
    expect((await runtime.restore(collapsed.commit.history, "undo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(before.document());
    expect((await runtime.restore(collapsed.commit.history, "redo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(after.document());
    const saved = JSON.parse(JSON.stringify(after.document())), loaded = loadWorkbookRuntime(saved, {}, () => {}); expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error("Expected reload");
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(saved); check(loaded.runtime, 30);
      await commit(loaded.runtime, {kind: "cells.write", sheetId, writes: [{row: 1, col: fields.length - 1, input: "25"}]});
      await commit(loaded.runtime, {kind: "pivot.refresh", pivotIds: [pivotId]}); check(loaded.runtime, 35);
      const again = loadWorkbookRuntime(JSON.parse(JSON.stringify(loaded.runtime.snapshot().document())), {}, () => {}); expect(again.status).toBe("loaded"); if (again.status === "loaded") {try {check(again.runtime, 35);} finally {again.runtime.dispose();}}
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
}
it("persists the original collapsed East row identity through reload and refresh", async () => {await checkCollapsed("row");});
it("persists the original collapsed FY25 column identity through reload and refresh", async () => {await checkCollapsed("column");});

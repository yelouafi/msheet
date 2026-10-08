import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";
const sheetId = "sheet-1", region = "sales-source:field:1", sales = "sales-source:field:2", sourceId = "pivot-source-1";
const definition = {rowFieldIds: [region], columnFieldIds: [], filters: [], measures: [{id: "sales-sum", sourceFieldId: sales, caption: "Sum of Sales", summarizeBy: "sum" as const}]};
const source = {kind: "range" as const, sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: [region, sales]};
async function commit(runtime: ReturnType<typeof createWorkbookRuntime>, command: WorkbookCommand) {
  const outcome = await runtime.execute(command); expect(outcome.status, JSON.stringify(outcome)).toBe("committed"); if (outcome.status !== "committed") throw Error("Expected commit"); return outcome;
}
async function fixture() {
  const runtime = createWorkbookRuntime({rows: 30, cols: 10}, () => {});
  await commit(runtime, {kind: "cells.write", sheetId, writes: [["Region", "Sales"], ["North", "10"], ["South", "20"]].flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
  return runtime;
}
it("rejects the original overlapping persisted report pair atomically regardless of catalog order", async () => {
  const runtime = await fixture();
  try {
    for (const [name, row] of [["First Report", 5], ["Second Report", 10]] as const) await commit(runtime, {kind: "pivot.create", name, sheetId, anchor: {row, col: 0}, definition, source: row === 5 ? source : {kind: "existing", sourceId}});
    const before = runtime.snapshot();
    for (const order of [["pivot-2", "pivot-1"], ["pivot-1", "pivot-2"]]) {
      const saved = JSON.parse(JSON.stringify(before.document())); saved.pivotTables["pivot-2"].anchor = {row: 5, col: 0};
      saved.pivotTables = Object.fromEntries(order.map(id => [id, saved.pivotTables[id]]));
      const untouched = JSON.stringify(saved), listenerError = vi.fn();
      // Native documents must describe a coherent retained workbook. Unlike the
      // retired persisted-state loader, they never publish a quarantined subset.
      expect(loadWorkbookRuntime(saved, {}, listenerError)).toMatchObject({status: "rejected", code: "invalidDocument", message: expect.stringContaining("overlaps pivot")});
      expect(listenerError).not.toHaveBeenCalled(); expect(JSON.stringify(saved)).toBe(untouched); expect(runtime.snapshot()).toBe(before);
      saved.pivotTables["pivot-2"].anchor = {row: 10, col: 0};
      const repaired = loadWorkbookRuntime(saved, {}, () => {}); expect(repaired.status).toBe("loaded");
      if (repaired.status === "loaded") {
        try {for (const row of [5, 10]) {expect(repaired.runtime.snapshot().cell(sheetId, {row, col: 0})?.value).toBe("Region"); expect(repaired.runtime.snapshot().cell(sheetId, {row: row + 3, col: 1})?.value).toEqual({kind: "number", value: 30});}}
        finally {repaired.runtime.dispose();}
      }
    }
  } finally {runtime.dispose();}
});
it("persists the original sorted currency report, revisions and dependent formula", async () => {
  const runtime = await fixture();
  try {
    await commit(runtime, {kind: "pivot.create", name: "Durable Sales", sheetId, anchor: {row: 5, col: 0}, source,
      definition: {...definition, measures: definition.measures.map(m => ({...m, displayFormat: '"$"#,##0.00'})), sort: [{fieldId: region, direction: "descending", by: {kind: "label"}}]}});
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "15"}]});
    await commit(runtime, {kind: "pivot.refresh", pivotIds: ["pivot-1"]});
    expect(runtime.snapshot().pivotEditor("pivot-1")?.retained?.resultRevision).toBe(2);
    await commit(runtime, {kind: "pivot.setSources", updates: [{sourceId, source: {...source, refreshPolicy: "onSourceChange"}}]});
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 10, col: 0, input: "=B9"}]});
    const saved = JSON.parse(JSON.stringify(runtime.snapshot().document())), loaded = loadWorkbookRuntime(saved, {}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error("Expected reload");
    try {
      const snapshot = loaded.runtime.snapshot(), editor = snapshot.pivotEditor("pivot-1")!;
      expect(snapshot.document()).toEqual(saved);
      expect(editor.report).toMatchObject({id: "pivot-1", name: "Durable Sales", sheetId, anchor: {row: 5, col: 0}});
      expect(editor.source).toMatchObject({refreshPolicy: "onSourceChange", revision: 2});
      expect(editor.retained).toMatchObject({sourceRevision: 2, resultRevision: 3, range: {start: {row: 5, col: 0}, end: {row: 8, col: 1}}});
      expect(editor.report.definition).toMatchObject({collapsedRowMemberIds: [], collapsedColumnMemberIds: [], grandTotalMode: "rowsAndColumns", subtotals: [], reportLayout: "tabular", repeatItemLabels: true, showItemsWithNoDataFieldIds: [], measures: [{displayFormat: '"$"#,##0.00'}], sort: [{fieldId: region, direction: "descending", by: {kind: "label"}}]});
      expect(editor.report.definition).not.toHaveProperty("schemaVersion");
      expect([6, 7].map(row => snapshot.cell(sheetId, {row, col: 0})?.value)).toEqual(["South", "North"]);
      for (const coord of [{row: 8, col: 1}, {row: 10, col: 0}]) expect(snapshot.cell(sheetId, coord)?.value).toEqual({kind: "number", value: 35});
      expect(snapshot.cell(sheetId, {row: 8, col: 1})?.format?.displayFormat).toBe('"$"#,##0.00');
      expect(saved.sheets[sheetId].cells.some((cell: {row: number; col: number}) => cell.row === 8 && cell.col === 1)).toBe(false);
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
it("persists the original repeated source field as independent sum and parent-percent measures", async () => {
  const runtime = await fixture();
  try {
    const measures = [...definition.measures, {id: "sales-copy", sourceFieldId: sales, caption: "% of Parent Row Total", summarizeBy: "sum" as const, valueCalculation: {kind: "percentOfParentRowTotal" as const}}];
    await commit(runtime, {kind: "pivot.create", name: "Sales Views", sheetId, anchor: {row: 5, col: 0}, source, definition: {...definition, measures}});
    const saved = JSON.parse(JSON.stringify(runtime.snapshot().document())), loaded = loadWorkbookRuntime(saved, {}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error("Expected reload");
    try {
      const snapshot = loaded.runtime.snapshot(); expect(snapshot.document()).toEqual(saved);
      expect(snapshot.pivotEditor("pivot-1")?.report.definition.measures).toEqual(measures);
      expect(snapshot.cell(sheetId, {row: 5, col: 1})?.value).toBe("Sum of Sales"); expect(snapshot.cell(sheetId, {row: 5, col: 2})?.value).toBe("% of Parent Row Total");
      expect(snapshot.cell(sheetId, {row: 6, col: 1})?.value).toEqual({kind: "number", value: 10});
      expect(snapshot.cell(sheetId, {row: 6, col: 2})?.value).toEqual({kind: "number", value: expect.closeTo(1 / 3)});
      expect(snapshot.cell(sheetId, {row: 6, col: 2})?.format?.displayFormat).toBe("0.00%");
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

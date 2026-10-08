import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";
const sheetId = "sheet-1", sourceId = "pivot-source-1";
async function fixture(exhausted = false) {
  const source = createWorkbookRuntime({rows: 60, cols: 16}, () => {});
  try {
    const values = [["Region", "Product", "Sales"], ["East", "Tea", "10"], ["West", "Coffee", "20"]];
    await source.execute({kind: "cells.write", sheetId, writes: values.flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
    for (const [row, name] of [[10, "Sales report"], [20, "Archived sales report"]] as const)
      expect((await source.execute({kind: "pivot.create", sheetId, name, anchor: {row, col: 0},
        source: row === 10 ? {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 2}},
          fieldIds: ["region", "product", "sales"]} : {kind: "existing", sourceId},
        definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [],
          measures: [{id: `sales-${row}`, sourceFieldId: "sales", caption: "Sum of Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
    const document = JSON.parse(JSON.stringify(source.snapshot().document()));
    if (exhausted) for (const [index, id] of ["pivot-1", "pivot-2"].entries()) {
      const replacement = `pivot-${Number.MAX_SAFE_INTEGER - 3 + index}`;
      document.pivotTables[replacement] = {...document.pivotTables[id], id: replacement}; delete document.pivotTables[id];
      document.results.pivots[replacement] = document.results.pivots[id]; delete document.results.pivots[id];
    }
    const loaded = loadWorkbookRuntime(document, {}, () => {});
    expect(loaded.status, JSON.stringify(loaded)).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error(loaded.message);
    return loaded.runtime;
  } finally {source.dispose();}
}
const create = {kind: "pivot.create" as const, sheetId, name: "Later report", anchor: {row: 35, col: 0},
  source: {kind: "existing" as const, sourceId}, definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: []}};
it("continues Pivot identities after duplicating both reports and their shared source", async () => {
  const runtime = await fixture();
  try {
    const before = runtime.snapshot().document(), copied = await runtime.execute({kind: "sheet.duplicate", sheetId, beforeSheetId: null});
    expect(copied.status).toBe("committed");
    expect(Object.keys(runtime.snapshot().document().pivotTables).sort()).toEqual(["pivot-1", "pivot-2", "pivot-3", "pivot-4"]);
    expect(Object.keys(runtime.snapshot().document().pivotSources).sort()).toEqual([sourceId, "pivot-source-5"]);
    if (copied.status !== "committed") throw new Error("Expected duplication commit");
    const after = runtime.snapshot().document();
    expect((await runtime.restore(copied.commit.history, "undo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(before);
    expect((await runtime.restore(copied.commit.history, "redo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(after);
    expect((await runtime.execute(create)).status).toBe("committed");
    const saved = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    expect(Object.keys(saved.pivotTables).sort()).toEqual(["pivot-1", "pivot-2", "pivot-3", "pivot-4", "pivot-6"]);
    const loaded = loadWorkbookRuntime(saved, {}, () => {}); expect(loaded.status).toBe("loaded");
    if (loaded.status === "loaded") {expect(loaded.runtime.snapshot().document()).toEqual(saved); loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
it("rolls back an exhausted sheet-copy identity batch and leaves the final Pivot and next sheet IDs available", async () => {
  const runtime = await fixture(true), before = runtime.snapshot().document(), observe = vi.fn(), unsubscribe = runtime.subscribe(observe);
  try {
    expect((await runtime.execute({kind: "sheet.duplicate", sheetId, beforeSheetId: null})).status).toBe("rejected");
    expect(runtime.snapshot().document()).toEqual(before); expect(observe).not.toHaveBeenCalled();
    expect((await runtime.execute({...create, name: "Final safe report"})).status).toBe("committed");
    expect(runtime.snapshot().document().pivotTables[`pivot-${Number.MAX_SAFE_INTEGER - 1}`]).toMatchObject({name: "Final safe report"});
    expect((await runtime.execute({kind: "sheet.create", name: "Next sheet"})).status).toBe("committed");
    expect(runtime.snapshot().sheets.map(sheet => sheet.id)).toEqual(["sheet-1", "sheet-2"]);
    const saved = JSON.parse(JSON.stringify(runtime.snapshot().document())), loaded = loadWorkbookRuntime(saved, {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status === "loaded") {expect(loaded.runtime.snapshot().document()).toEqual(saved); loaded.runtime.dispose();}
  } finally {unsubscribe(); runtime.dispose();}
});
it("reloads the complete owner fixture and continues every original generated-ID family", async () => {
  let runtime = await fixture();
  const cf = (row: number, italic = false) => ({kind: "conditionalFormat.create" as const, sheetId, definition: {
    ranges: [{start: {row, col: 0}, end: {row, col: 0}}], condition: {type: "cellValue" as const, operator: "greaterThan" as const, value: 0},
    format: italic ? {italic: true} : {bold: true}}});
  const dv = (row: number, values: string[]) => ({kind: "dataValidation.create" as const, sheetId, definition: {
    ranges: [{start: {row, col: 1}, end: {row, col: 1}}], condition: {kind: "list" as const, source: {kind: "literal" as const, values}},
    allowBlank: true, invalidBehavior: "reject" as const}});
  const table = (row: number, name: string) => ({kind: "table.create" as const, sheetId, name, start: {row, col: 0}, end: {row: row + 2, col: 1}});
  const anchor = (row: number, width: number, height: number) => ({cell: {row, col: 6}, offsetX: 0, offsetY: 0, width, height});
  try {
    expect((await runtime.execute({kind: "slicer.create", definition: {sheetId, name: "Region", zIndex: 0, anchor: anchor(10, 220, 280),
      slicer: {sourceId, fieldId: "region", pivotTableIds: ["pivot-1"], presentation: "list"}}})).status).toBe("committed");
    expect((await runtime.execute({kind: "chart.create", definition: {sheetId, name: "Pivot chart", zIndex: 1, anchor: anchor(24, 420, 260),
      chart: {type: "column", pivotChart: true, source: {kind: "pivotTableResult", pivotTableId: "pivot-1", orientation: "columns"}}}})).status).toBe("committed");
    for (const command of [table(30, "CounterTable"), cf(33), dv(33, ["yes", "no"])])
      expect((await runtime.execute(command)).status).toBe("committed");
    const document = JSON.parse(JSON.stringify(runtime.snapshot().document())), loaded = loadWorkbookRuntime(document, {}, () => {});
    if (loaded.status !== "loaded") throw new Error(loaded.message);
    runtime.dispose(); runtime = loaded.runtime;
    expect(runtime.snapshot().document()).toEqual(document);
    expect((await runtime.execute({kind: "sheet.create", name: "Next sheet"})).status).toBe("committed");
    for (const command of [table(36, "NextCounterTable"), cf(39, true), dv(39, ["open", "closed"])])
      expect((await runtime.execute(command)).status).toBe("committed");
    expect((await runtime.execute({kind: "chart.create", definition: {sheetId, name: "Next chart", zIndex: 2, anchor: anchor(40, 320, 180),
      chart: {title: "Next chart", type: "column"}}})).status).toBe("committed");
    expect((await runtime.execute({...create, name: "Next sales report", anchor: {row: 45, col: 0}, definition: {...create.definition,
      measures: [{id: "next-sales", sourceFieldId: "sales", caption: "Sum of Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
    const saved = runtime.snapshot().document();
    expect(saved.sheetOrder).toEqual(["sheet-1", "sheet-2"]);
    expect(saved.tables["table-2"].name).toBe("NextCounterTable");
    expect(saved.sheets[sheetId].conditionalFormats?.map(rule => rule.id)).toEqual(["rule-1", "rule-3"]);
    expect(saved.sheets[sheetId].dataValidationRules?.map(rule => rule.id)).toEqual(["rule-2", "rule-4"]);
    expect(saved.sheetObjects["object-3"].name).toBe("Next chart");
    expect(saved.pivotTables["pivot-3"].name).toBe("Next sales report");
    const restored = loadWorkbookRuntime(JSON.parse(JSON.stringify(saved)), {}, () => {}); expect(restored.status).toBe("loaded");
    if (restored.status === "loaded") {expect(restored.runtime.snapshot().document()).toEqual(saved); restored.runtime.dispose();}
  } finally {runtime.dispose();}
});

import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";

async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const result = await runtime.execute(command);
  expect(result.status, JSON.stringify(result)).toBe("committed");
}
async function fixture() {
  const runtime = createWorkbookRuntime({rows: 40, cols: 20}, error => {throw error;});
  await commit(runtime, {kind: "sheet.create", name: "Other"});
  await commit(runtime, {kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "10"},
  ]});
  const create = {kind: "pivot.create" as const, name: "PivotTable1", sheetId: "sheet-1", anchor: {row: 5, col: 3},
    source: {kind: "range" as const, sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["amount"]},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum" as const}]}};
  await commit(runtime, create);
  return {runtime, create};
}

it.each(["create", "duplicate", "rename"] as const)("%s accepts another sheet's name and rejects same-sheet shared-key collisions atomically", async operation => {
  const {runtime, create} = await fixture();
  try {
    if (operation === "rename") await commit(runtime, {...create, sheetId: "sheet-2", name: "Other"});
    const command = (name: string, sheetId: string): WorkbookCommand => operation === "create" ? {...create, name, sheetId, anchor: {row: 12, col: 3}}
      : operation === "duplicate" ? {kind: "pivot.duplicate", pivotId: "pivot-1", sheetId, name, anchor: {row: 12, col: 3}}
      : {kind: "pivot.rename", pivotId: "pivot-2", name};
    // Rename's target is already on sheet-2; creation/duplication target it explicitly.
    await commit(runtime, command("PivotTable1", "sheet-2"));
    expect(runtime.snapshot().pivotReports().map(pivot => [pivot.sheetId, pivot.name])).toEqual([
      ["sheet-1", "PivotTable1"], ["sheet-2", "PivotTable1"],
    ]);
    if (operation === "rename") await commit(runtime, {...create, sheetId: "sheet-2", name: "Café", anchor: {row: 20, col: 3}});
    for (const name of operation === "rename" ? ["café", " Café ", "Cafe\u0301"] : ["pivottable1", " PivotTable1 "]) {
      const before = runtime.snapshot();
      expect(await runtime.execute(command(name, "sheet-2"))).toMatchObject({status: "rejected", code: "pivotNameConflict"});
      expect(runtime.snapshot()).toBe(before);
    }
  } finally {runtime.dispose();}
});

it("native round trip accepts per-sheet names, decode rejects same-sheet duplicates, and sheet copy keeps names", async () => {
  const {runtime, create} = await fixture();
  try {
    await commit(runtime, {...create, sheetId: "sheet-2"});
    const saved = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    const loaded = loadWorkbookRuntime(saved, {}, error => {throw error;});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {expect(loaded.runtime.snapshot().document()).toEqual(saved);} finally {loaded.runtime.dispose();}
    saved.pivotTables["pivot-2"].sheetId = "sheet-1";
    saved.pivotTables["pivot-2"].name = " pivottable1 ";
    expect(loadWorkbookRuntime(saved, {}, () => {}).status).toBe("rejected");
    await commit(runtime, {kind: "sheet.duplicate", sheetId: "sheet-2", beforeSheetId: null});
    expect(runtime.snapshot().pivotReports().map(pivot => [pivot.sheetId, pivot.name])).toEqual([
      ["sheet-1", "PivotTable1"], ["sheet-2", "PivotTable1"], ["sheet-3", "PivotTable1"],
    ]);
  } finally {runtime.dispose();}
});

it("rejects cross-sheet name collisions before publishing any movement", async () => {
  const {runtime, create} = await fixture();
  try {
    await commit(runtime, {...create, sheetId: "sheet-2", name: " pivottable1 "});
    const before = runtime.snapshot();
    expect(await runtime.execute({kind: "pivot.setPlacements", updates: [{pivotId: "pivot-1", sheetId: "sheet-2", anchor: {row: 20, col: 3}}]}))
      .toMatchObject({status: "rejected", code: "pivotNameConflict"});
    expect(runtime.snapshot()).toBe(before);
    expect(runtime.snapshot().document()).toEqual(before.document());
  } finally {runtime.dispose();}
});

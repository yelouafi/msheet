import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, createWorkbookPivotInsertion, getWorkbookPivotEditorReadModel, getWorkbookPivotMemberReadModels} from "../runtime";
import {synchronousPivotComputationExecutor} from "@msheet/pivot";
async function fixture(hierarchy = false, sameRegion = false) {
  const gate = {hold: false, releases: [] as (() => void)[]};
  const execute = vi.fn((...args: Parameters<typeof synchronousPivotComputationExecutor.execute>) => {
    const computation = synchronousPivotComputationExecutor.execute(...args);
    const release = gate.hold ? new Promise<void>(resolve => gate.releases.push(resolve)) : Promise.resolve();
    return {...computation, result: Promise.all([computation.result, release]).then(([result]) => result)};
  });
  const s = createWorkbookSession({rows: 20, cols: 10, pivotComputationExecutor: {execute}}, error => {throw error;});
  try {
    expect(await s.pasteText(hierarchy ? "Region\tCity\tSales\nEast\tBoston\t20\nEast\tCambridge\t10\nWest\tMiami\t30" : `Region\tUnits\tSales\nEast\t2\t20\n${sameRegion ? "East" : "West"}\t3\t30`)).toMatchObject({status: "committed"});
    s.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: hierarchy ? 3 : 2, col: 2}}]});
    await s.clearHistory();
    const insertion = createWorkbookPivotInsertion(s), model = insertion.read();
    if (!model.enabled) throw Error("Expected insertable source");
    try {expect(await insertion.submit({name: "PivotTable1", initialFieldPlacement: "automatic", destination: {kind: "newSheet", name: model.newSheetName}})).toMatchObject({status: "committed"});}
    finally {insertion.dispose();}
    return {s, gate, execute};
  } catch (error) {s.dispose(); throw error;}
}
it("publishes the original worker-backed hierarchy collapse atomically with exact history", async () => {
  const {s, gate, execute} = await fixture(true);
  try {
    const model = getWorkbookPivotEditorReadModel(s.snapshot())!, id = model.pivotId;
    const result = () => s.snapshot().workbook.document().results.pivots[id];
    const memberId = result().result.rowTree[0].id;
    const command = getWorkbookPivotMemberReadModels(s.snapshot(), {start: {row: 0, col: 0}, end: {row: 19, col: 9}}).find(member => member.memberId === memberId)!.command;
    const before = s.snapshot();
    gate.hold = true; execute.mockClear();
    const pending = s.execute(command);
    await vi.waitFor(() => expect(gate.releases).toHaveLength(1));
    expect(execute).toHaveBeenCalledOnce();
    expect(execute.mock.calls[0][0].definition.collapsedRowMemberIds).toEqual([memberId]);
    expect(s.snapshot().workbook).toBe(before.workbook);
    expect(s.snapshot().history).toEqual(before.history);
    expect(s.snapshot().workbook.pivotEditor(id)!.report.definition.collapsedRowMemberIds).toEqual([]);
    expect(result().layout).toMatchObject({width: 3, height: 5});
    gate.hold = false; gate.releases[0]();
    expect(await pending).toMatchObject({status: "committed"});
    const after = s.snapshot();
    expect(after.workbook.pivotEditor(id)!.report.definition.collapsedRowMemberIds).toEqual([memberId]);
    expect(result().layout).toMatchObject({width: 3, height: 4});
    expect(after.workbook.cell(model.sheetId, {row: 1, col: 2})?.value).toEqual({kind: "number", value: 30});
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    expect(after.pendingCommandCount).toBe(0);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {gate.releases.forEach(release => release()); s.dispose();}
});
it("refreshes both original shared-source duplicates through one contextual command", async () => {
  const {s} = await fixture();
  try {
    const initial = getWorkbookPivotEditorReadModel(s.snapshot())!, sheetId = initial.sheetId;
    expect(initial.duplicateAnchor).toBe("A6");
    expect(await s.execute({...initial.duplicateTarget!, name: "PivotTable2", destinationSheetId: sheetId, anchor: initial.duplicateAnchor})).toMatchObject({status: "committed"});
    const duplicate = getWorkbookPivotEditorReadModel(s.snapshot())!;
    expect(duplicate.report.sourceId).toBe(initial.source.id);
    expect(await s.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 2, input: "25"}]})).toMatchObject({status: "committed"});
    const value = (row: number) => s.snapshot().workbook.cell(sheetId, {row, col: 2})?.value;
    expect(value(1)).toEqual({kind: "number", value: 20}); expect(value(6)).toEqual({kind: "number", value: 20});
    const before = s.snapshot();
    expect(await s.execute(getWorkbookPivotEditorReadModel(before, duplicate.pivotId)!.refreshCommand!)).toMatchObject({status: "committed"});
    const after = s.snapshot();
    expect(value(1)).toEqual({kind: "number", value: 25}); expect(value(6)).toEqual({kind: "number", value: 25});
    for (const id of [initial.pivotId, duplicate.pivotId]) expect(after.workbook.document().results.pivots[id].resultRevision).toBe(2);
    expect(after.workbook.document().pivotSources[initial.source.id].revision).toBe(2);
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {s.dispose();}
});
it("retains the original report, source and blocker when contextual refresh collides", async () => {
  const {s} = await fixture(false, true);
  try {
    const initial = getWorkbookPivotEditorReadModel(s.snapshot())!, sheetId = initial.sheetId;
    expect(s.snapshot().workbook.cell(sheetId, {row: 1, col: 1})?.value).toEqual({kind: "number", value: 5});
    expect(await s.execute({kind: "cells.write", sheetId, writes: [{row: 3, col: 0, input: "blocker"}]})).toMatchObject({status: "committed"});
    expect(await s.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 2, col: 0, input: "West"}]})).toMatchObject({status: "committed"});
    const before = s.snapshot();
    expect(await s.execute(getWorkbookPivotEditorReadModel(before, initial.pivotId)!.refreshCommand!)).toMatchObject({status: "rejected", code: "pivotCollision"});
    expect(s.snapshot().workbook).toBe(before.workbook); expect(s.snapshot().history).toEqual(before.history);
    expect(s.snapshot().workbook.document().results.pivots[initial.pivotId].resultRevision).toBe(1);
    expect(s.snapshot().workbook.cell(sheetId, {row: 1, col: 0})?.value).toBe("East");
    expect(s.snapshot().workbook.cell(sheetId, {row: 1, col: 1})?.value).toEqual({kind: "number", value: 5});
    expect(s.snapshot().workbook.cell(sheetId, {row: 3, col: 0})?.value).toBe("blocker");
    expect(s.snapshot().pendingCommandCount).toBe(0);
  } finally {s.dispose();}
});

import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, createWorkbookPivotInsertion, getWorkbookPivotEditorReadModel} from "../runtime";
import {synchronousPivotComputationExecutor} from "@msheet/pivot";
async function fixture() {
  const gate = {hold: false, releases: [] as (() => void)[], cancellations: 0, results: [] as Promise<unknown>[]};
  const execute = vi.fn((...args: Parameters<typeof synchronousPivotComputationExecutor.execute>) => {
    const computation = synchronousPivotComputationExecutor.execute(...args);
    const release = gate.hold ? new Promise<void>(resolve => gate.releases.push(resolve)) : Promise.resolve();
    const result = Promise.all([computation.result, release]).then(([output]) => output);
    if (gate.hold) gate.results.push(result);
    return {...computation, result, cancel() {gate.cancellations++; computation.cancel();}};
  });
  const s = createWorkbookSession({rows: 20, cols: 10, pivotComputationExecutor: {execute}}, error => {throw error;});
  try {
    expect(await s.pasteText("Region\tUnits\tSales\nEast\t2\t20\nWest\t3\t30")).toMatchObject({status: "committed"});
    s.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 2}}]});
    await s.clearHistory();
    const insertion = createWorkbookPivotInsertion(s), model = insertion.read();
    if (!model.enabled) throw Error("Expected insertable source");
    try {expect(await insertion.submit({name: "PivotTable1", initialFieldPlacement: "automatic", destination: {kind: "newSheet", name: model.newSheetName}})).toMatchObject({status: "committed"});}
    finally {insertion.dispose();}
    return {s, gate, execute};
  } catch (error) {s.dispose(); throw error;}
}
it("cancels the original held Sales removal and ignores its late result", async () => {
  const {s, gate} = await fixture(), pending: Promise<unknown>[] = [];
  try {
    const before = s.snapshot(), model = getWorkbookPivotEditorReadModel(before)!;
    gate.hold = true;
    const command = s.execute(model.areas.find(area => area.area === "values")!.items[1].removeCommand!); pending.push(command);
    await vi.waitFor(() => expect(gate.releases).toHaveLength(1));
    expect(s.snapshot().pendingCommandCount).toBe(1);
    expect(s.cancelPendingCommands()).toBe(true);
    expect(await command).toMatchObject({status: "rejected", code: "canceled"});
    expect(gate.cancellations).toBe(1);
    gate.hold = false; gate.releases[0](); await gate.results[0]; await Promise.resolve();
    expect(s.snapshot().pendingCommandCount).toBe(0);
    expect(s.snapshot().workbook.pivotEditor(model.pivotId)!.report.definition.measures).toHaveLength(2);
    expect(s.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(s.snapshot().history).toEqual(before.history);
    const fresh = getWorkbookPivotEditorReadModel(s.snapshot())!;
    expect(await s.execute(fresh.areas.find(area => area.area === "values")!.items[1].removeCommand!)).toMatchObject({status: "committed"});
    const after = s.snapshot();
    expect(after.workbook.pivotEditor(model.pivotId)!.report.definition.measures).toHaveLength(1);
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {gate.hold = false; gate.releases.forEach(release => release()); s.cancelPendingCommands(); await Promise.allSettled(pending); s.dispose();}
});
it("retains an intervening report rename when the original held field edit publishes", async () => {
  const {s, gate} = await fixture(), pending: Promise<unknown>[] = [];
  try {
    const before = s.snapshot(), model = getWorkbookPivotEditorReadModel(before)!;
    gate.hold = true;
    const command = s.execute(model.areas.find(area => area.area === "values")!.items[1].removeCommand!); pending.push(command);
    await vi.waitFor(() => expect(gate.releases).toHaveLength(1));
    expect(await s.execute({kind: "pivot.rename", pivotId: model.pivotId, name: "Externally Renamed"})).toMatchObject({status: "committed"});
    const renamed = s.snapshot();
    expect(renamed.workbook.pivotEditor(model.pivotId)!.report.definition.measures).toHaveLength(2);
    gate.hold = false; gate.releases[0]();
    expect(await command).toMatchObject({status: "committed"});
    const after = s.snapshot(), report = after.workbook.pivotEditor(model.pivotId)!.report;
    expect(report.name).toBe("Externally Renamed"); expect(report.definition.measures).toHaveLength(1);
    expect(after.pendingCommandCount).toBe(0); expect(after.history.undoDepth).toBe(before.history.undoDepth + 2);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(renamed.workbook.document());
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {gate.hold = false; gate.releases.forEach(release => release()); s.cancelPendingCommands(); await Promise.allSettled(pending); s.dispose();}
});
it("rejects the held field edit when its report definition changes", async () => {
  const {s, gate} = await fixture(), pending: Promise<unknown>[] = [];
  try {
    const model = getWorkbookPivotEditorReadModel(s.snapshot())!;
    gate.hold = true;
    const command = s.execute(model.areas.find(area => area.area === "values")!.items[1].removeCommand!); pending.push(command);
    await vi.waitFor(() => expect(gate.releases).toHaveLength(1));
    gate.hold = false;
    expect(await s.execute({kind: "pivot.setDefinitions", updates: [{pivotId: model.pivotId, definition: {...model.report.definition, grandTotalMode: "off"}}]})).toMatchObject({status: "committed"});
    const changed = s.snapshot();
    gate.releases[0](); expect(await command).toMatchObject({status: "rejected", code: "stale"});
    expect(s.snapshot().workbook).toBe(changed.workbook); expect(s.snapshot().history).toEqual(changed.history);
    expect(s.snapshot().pendingCommandCount).toBe(0);
    expect(s.snapshot().workbook.pivotEditor(model.pivotId)!.report.definition).toMatchObject({grandTotalMode: "off", measures: model.report.definition.measures});
  } finally {gate.hold = false; gate.releases.forEach(release => release()); s.cancelPendingCommands(); await Promise.allSettled(pending); s.dispose();}
});

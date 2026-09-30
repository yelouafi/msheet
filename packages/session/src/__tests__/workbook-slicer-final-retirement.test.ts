import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, getWorkbookSlicerReadModel} from "../runtime";
import {synchronousPivotComputationExecutor} from "@msheet/pivot";
async function fixture() {
  const gate = {hold: false, requests: [] as {resolve(): void; reject(error: unknown): void}[]};
  const s = createWorkbookSession({rows: 30, cols: 12, pivotComputationExecutor: {execute(...args) {
    const computation = synchronousPivotComputationExecutor.execute(...args);
    const release = gate.hold ? new Promise<void>((resolve, reject) => gate.requests.push({resolve, reject})) : Promise.resolve();
    return {...computation, result: Promise.all([computation.result, release]).then(([result]) => result)};
  }}}, error => {throw error;});
  try {
    await s.pasteText("Region\tProduct\tSales\nEast\tApples\t10\nEast\tPears\t20\nWest\tApples\t5");
    expect(await s.execute({kind: "pivot.create", name: "PivotTable1", sheetId: "sheet-1", anchor: {row: 8, col: 0},
      source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 3, col: 2}}, fieldIds: ["region", "product", "sales"], refreshPolicy: "manual"},
      definition: {rowFieldIds: ["product"], columnFieldIds: [], filters: [], measures: [{id: "sales-sum", sourceFieldId: "sales", caption: "Sum of Sales", summarizeBy: "sum"}]}})).toMatchObject({status: "committed"});
    await s.clearHistory(); const beforeInsertion = s.snapshot();
    for (const [fieldId, col] of [["region", 2]] as const) expect(await s.execute({kind: "slicer.create", definition: {
      sheetId: "sheet-1", name: fieldId, zIndex: col, anchor: {cell: {row: 8, col}, offsetX: 0, offsetY: 0, width: 220, height: 280},
      slicer: {sourceId: "pivot-source-1", fieldId, pivotTableIds: ["pivot-1"]},
    }})).toMatchObject({status: "committed"});
    s.goTo("A9"); return {s, gate, beforeInsertion};
  } catch (error) {s.dispose(); throw error;}
}
const read = (s: ReturnType<typeof createWorkbookSession>, id = "object-1") => getWorkbookSlicerReadModel(s.snapshot(), id)!;
it.each([false, true])("undo removes the initiating slicer and ignores late output (queued successor: %s)", async queued => {
  const {s, gate, beforeInsertion} = await fixture(), pending: Promise<unknown>[] = [];
  try {
    const inserted = s.snapshot(); gate.hold = true;
    const first = s.execute(read(s).members.find(member => member.label === "East")!.selectCommand!); pending.push(first);
    await vi.waitFor(() => expect(gate.requests).toHaveLength(1));
    if (queued) pending.push(s.execute(read(s).members.find(member => member.label === "West")!.selectCommand!));
    expect(await s.undo()).toMatchObject({status: "committed"});
    const undone = s.snapshot();
    expect(undone.workbook.document()).toEqual(beforeInsertion.workbook.document());
    expect(undone.workbook.object("object-1")).toBeUndefined();
    expect(undone.workbook.pivotEditor("pivot-1")!.report.definition.filters).toEqual([]);
    expect(undone.slicerCommandFeedback).toEqual([]); expect(undone.pendingSlicerSourceIds).toEqual([]);
    const outcomes = await Promise.all(pending);
    expect(outcomes[0]).toMatchObject({status: "rejected", code: "canceled"});
    if (queued) expect(outcomes[1]).toMatchObject({status: "rejected", code: "canceled"});
    expect(gate.requests).toHaveLength(1);
    gate.requests[0].resolve(); await Promise.resolve(); await Promise.resolve();
    expect(s.snapshot().workbook).toBe(undone.workbook); expect(s.snapshot().history).toEqual(undone.history);
    expect(await s.redo()).toMatchObject({status: "committed"});
    expect(s.snapshot().workbook.document()).toEqual(inserted.workbook.document());
    expect(read(s)).toMatchObject({selectionActive: false, isBusy: false, pendingCommandCount: 0, lastError: null});
  } finally {gate.hold = false; gate.requests.forEach(request => request.resolve()); s.cancelPendingCommands(); await Promise.allSettled(pending); s.dispose();}
});
it("keeps a raw report refresh's pending state and failure separate from slicer feedback", async () => {
  const {s, gate} = await fixture(), pending: Promise<unknown>[] = [];
  try {
    const before = s.snapshot(); gate.hold = true;
    const refresh = s.execute({kind: "pivot.refresh", pivotIds: ["pivot-1"]}); pending.push(refresh);
    await vi.waitFor(() => expect(gate.requests).toHaveLength(1));
    expect(s.snapshot().pendingCommandCount).toBe(1);
    expect(read(s)).toMatchObject({isBusy: false, pendingCommandCount: 0, lastError: null});
    expect(s.snapshot().workbook).toBe(before.workbook); expect(s.snapshot().history).toEqual(before.history);
    gate.requests[0].reject(Error("Unrelated refresh failed."));
    expect(await refresh).toMatchObject({status: "rejected", code: "computation", message: "Unrelated refresh failed."});
    expect(s.snapshot().pendingCommandCount).toBe(0);
    expect(read(s)).toMatchObject({isBusy: false, pendingCommandCount: 0, lastError: null});
    expect(s.snapshot().workbook).toBe(before.workbook); expect(s.snapshot().history).toEqual(before.history);
    expect(s.snapshot().slicerCommandFeedback).toEqual([]); expect(s.snapshot().pendingSlicerSourceIds).toEqual([]);
  } finally {gate.hold = false; gate.requests.forEach(request => request.resolve()); s.cancelPendingCommands(); await Promise.allSettled(pending); s.dispose();}
});

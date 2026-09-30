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
    for (const [fieldId, col] of [["region", 2], ["product", 5]] as const) expect(await s.execute({kind: "slicer.create", definition: {
      sheetId: "sheet-1", name: fieldId, zIndex: col, anchor: {cell: {row: 8, col}, offsetX: 0, offsetY: 0, width: 220, height: 280},
      slicer: {sourceId: "pivot-source-1", fieldId, pivotTableIds: ["pivot-1"]},
    }})).toMatchObject({status: "committed"});
    s.goTo("A9"); await s.clearHistory(); return {s, gate};
  } catch (error) {s.dispose(); throw error;}
}
const read = (s: ReturnType<typeof createWorkbookSession>, id = "object-1") => getWorkbookSlicerReadModel(s.snapshot(), id)!;
it("retains an initiating slicer's failure, preserves state and allows successful retry", async () => {
  const {s, gate} = await fixture();
  const operations: Promise<unknown>[] = [];
  try {
    const before = s.snapshot(), initial = read(s), command = initial.members.find(member => member.label === "East")!.selectCommand!;
    gate.hold = true;
    const pending = s.execute(command); operations.push(pending);
    expect(read(s)).toMatchObject({pendingCommandCount: 1, lastError: null});
    await vi.waitFor(() => expect(gate.requests).toHaveLength(1));
    const captured = read(s);
    expect(s.snapshot().workbook).toBe(before.workbook); expect(s.snapshot().history).toEqual(before.history);
    gate.requests[0].reject(Error("Worker unavailable."));
    const failed = await pending;
    expect(failed).toMatchObject({status: "rejected", code: "computation"});
    expect(read(s)).toMatchObject({pendingCommandCount: 0, selectionActive: false, lastError: {code: "computation"}});
    expect(read(s, "object-2")).toMatchObject({pendingCommandCount: 0, lastError: null});
    expect(s.snapshot().workbook).toBe(before.workbook); expect(s.snapshot().history).toEqual(before.history);
    expect(captured).toMatchObject({pendingCommandCount: 1, lastError: null});
    const retry = s.execute(command); operations.push(retry);
    expect(read(s)).toMatchObject({pendingCommandCount: 1, lastError: null});
    await vi.waitFor(() => expect(gate.requests).toHaveLength(2)); gate.requests[1].resolve();
    expect(await retry).toMatchObject({status: "committed"});
    expect(read(s)).toMatchObject({pendingCommandCount: 0, selectionActive: true, lastError: null});
    const after = s.snapshot();
    expect(after.workbook.pivotEditor("pivot-1")!.report.definition.filters).toMatchObject([{kind: "slicerItems", items: ["East"]}]);
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {gate.hold = false; gate.requests.forEach(request => request.resolve()); s.cancelPendingCommands(); await Promise.allSettled(operations); s.dispose();}
});
it("attributes stale computation to its initiating slicer without publishing its filter", async () => {
  const {s, gate} = await fixture();
  const operations: Promise<unknown>[] = [];
  try {
    gate.hold = true;
    const pending = s.execute(read(s).members[0].selectCommand!); operations.push(pending);
    await vi.waitFor(() => expect(gate.requests).toHaveLength(1));
    expect(await s.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR"}})).toMatchObject({status: "committed"});
    const changed = s.snapshot(); gate.requests[0].resolve();
    expect(await pending).toMatchObject({status: "rejected", code: "stale"});
    expect(s.snapshot().workbook).toBe(changed.workbook); expect(s.snapshot().history).toEqual(changed.history);
    expect(read(s)).toMatchObject({pendingCommandCount: 0, selectionActive: false, lastError: {code: "stale"}});
    expect(read(s, "object-2")).toMatchObject({pendingCommandCount: 0, lastError: null});
    expect(s.snapshot().workbook.document().results).toEqual(changed.workbook.document().results);
  } finally {gate.hold = false; gate.requests.forEach(request => request.resolve()); s.cancelPendingCommands(); await Promise.allSettled(operations); s.dispose();}
});
it.each(["cancel", "delete", "dispose"] as const)("drops pending feedback safely on %s and ignores late worker output", async operation => {
  const {s, gate} = await fixture();
  const operations: Promise<unknown>[] = [];
  try {
    const before = s.snapshot(); gate.hold = true;
    const pending = s.execute(read(s).members[0].selectCommand!); operations.push(pending);
    await vi.waitFor(() => expect(gate.requests).toHaveLength(1));
    if (operation === "cancel") expect(s.cancelPendingCommands()).toBe(true);
    else if (operation === "dispose") s.dispose();
    else {
      expect(await s.execute({kind: "slicer.delete", objectIds: ["object-1"]})).toMatchObject({status: "committed"});
      expect(s.snapshot().slicerCommandFeedback).toEqual([]);
      await s.undo();
      expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    }
    expect(await pending).toMatchObject({status: "rejected"});
    const settled = s.snapshot();
    expect(read(s)).toMatchObject({pendingCommandCount: 0, lastError: null, selectionActive: false});
    gate.requests[0].resolve(); await Promise.resolve(); await Promise.resolve();
    expect(s.snapshot().workbook).toBe(settled.workbook); expect(s.snapshot().history).toEqual(settled.history);
    expect(s.snapshot().slicerCommandFeedback).toEqual([]);
  } finally {gate.hold = false; gate.requests.forEach(request => request.resolve()); s.cancelPendingCommands(); await Promise.allSettled(operations); s.dispose();}
});
it("keeps the latest command's error when an older selection finishes afterward", async () => {
  const {s, gate} = await fixture();
  const operations: Promise<unknown>[] = [];
  try {
    gate.hold = true;
    const command = read(s).members[0].selectCommand!;
    const pending = s.execute(command); operations.push(pending);
    await vi.waitFor(() => expect(gate.requests).toHaveLength(1));
    expect(await s.execute({...command, expectedRevision: 0})).toMatchObject({status: "rejected", code: "staleRevision"});
    expect(read(s)).toMatchObject({pendingCommandCount: 1, lastError: {code: "staleRevision"}});
    gate.requests[0].resolve(); expect(await pending).toMatchObject({status: "committed"});
    expect(read(s)).toMatchObject({pendingCommandCount: 0, selectionActive: true, lastError: {code: "staleRevision"}});
  } finally {gate.hold = false; gate.requests.forEach(request => request.resolve()); s.cancelPendingCommands(); await Promise.allSettled(operations); s.dispose();}
});

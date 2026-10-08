import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, getWorkbookSlicerReadModel, getWorkbookPivotEditorReadModel} from "../runtime";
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
it.each(["selection", "refresh", "sharedRefresh"] as const)("preserves queued slicer intent behind %s with exact publication history", async operation => {
  const {s, gate} = await fixture(), pending: Promise<unknown>[] = [];
  try {
    if (operation === "sharedRefresh") {
      const definition = s.snapshot().workbook.pivotEditor("pivot-1")!.report.definition;
      expect(await s.execute({kind: "pivot.create", name: "PivotTable2", sheetId: "sheet-1", anchor: {row: 16, col: 0}, source: {kind: "existing", sourceId: "pivot-source-1"}, definition})).toMatchObject({status: "committed"});
      expect(await s.execute({kind: "slicer.setConnections", objectId: "object-2", pivotIds: ["pivot-2"]})).toMatchObject({status: "committed"});
    }
    await s.clearHistory(); const before = s.snapshot(); gate.hold = true;
    const first = s.execute(operation === "selection" ? read(s).members[0].selectCommand! : getWorkbookPivotEditorReadModel(s.snapshot(), "pivot-1")!.refreshCommand!); pending.push(first);
    await vi.waitFor(() => expect(gate.requests).toHaveLength(1));
    expect(read(s, "object-2").isBusy).toBe(true);
    const second = s.execute(read(s, "object-2").members.find(member => member.label === "Apples")!.selectCommand!); pending.push(second);
    await new Promise(resolve => setTimeout(resolve, 0));
    expect(gate.requests).toHaveLength(1); expect(s.snapshot().workbook).toBe(before.workbook); expect(s.snapshot().history).toEqual(before.history);
    gate.requests[0].resolve();
    expect(await first).toMatchObject({status: "committed"}); const intermediate = s.snapshot();
    const requestCount = 2;
    if (operation === "sharedRefresh") for (const id of ["pivot-1", "pivot-2"]) {
      expect(intermediate.workbook.document().results.pivots[id].resultRevision).toBe(before.workbook.document().results.pivots[id].resultRevision + 1);
    }
    await vi.waitFor(() => expect(gate.requests).toHaveLength(requestCount));
    expect(s.snapshot().workbook).toBe(intermediate.workbook);
    gate.requests[requestCount - 1].resolve(); expect(await second).toMatchObject({status: "committed"});
    const after = s.snapshot(), report = after.workbook.pivotEditor(operation === "sharedRefresh" ? "pivot-2" : "pivot-1")!.report;
    expect(report.definition.filters).toMatchObject(operation === "selection" ? [
      {kind: "slicerItems", slicerId: "object-1", items: ["East"]}, {kind: "slicerItems", slicerId: "object-2", items: ["Apples"]},
    ] : [{kind: "slicerItems", slicerId: "object-2", items: ["Apples"]}]);
    expect(after.workbook.cell("sheet-1", {row: report.anchor.row + 1, col: 1})?.value).toEqual({kind: "number", value: operation === "selection" ? 10 : 15});
    expect(read(s).isBusy).toBe(false); expect(read(s, "object-2")).toMatchObject({isBusy: false, lastError: null});
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(intermediate.workbook.document());
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {gate.hold = false; gate.requests.forEach(request => request.resolve()); s.cancelPendingCommands(); await Promise.allSettled(pending); s.dispose();}
});
it.each(["externalEdit", "cancel"] as const)("preserves the queued-command guard on %s", async operation => {
  const {s, gate} = await fixture(), pending: Promise<unknown>[] = [];
  try {
    const before = s.snapshot(); gate.hold = true;
    const first = s.execute(read(s).members[0].selectCommand!); pending.push(first);
    await vi.waitFor(() => expect(gate.requests).toHaveLength(1));
    const second = s.execute(read(s, "object-2").members[0].selectCommand!); pending.push(second);
    if (operation === "cancel") {
      expect(s.cancelPendingCommands()).toBe(true);
      expect(await first).toMatchObject({status: "rejected", code: "canceled"});
      expect(await second).toMatchObject({status: "rejected", code: "canceled"});
      expect(s.snapshot().workbook).toBe(before.workbook); expect(s.snapshot().history).toEqual(before.history);
    } else {
      expect(await s.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 29, col: 11, input: "unrelated"}]})).toMatchObject({status: "committed"});
      gate.requests[0].resolve(); expect(await first).toMatchObject({status: "committed"});
      const afterFirst = s.snapshot();
      expect(await second).toMatchObject({status: "rejected", code: "staleRevision"});
      expect(s.snapshot().workbook).toBe(afterFirst.workbook); expect(s.snapshot().history).toEqual(afterFirst.history);
      expect(read(s, "object-2").selectionActive).toBe(false);
      expect(s.snapshot().workbook.cell("sheet-1", {row: 29, col: 11})?.input).toBe("unrelated");
    }
    expect(gate.requests).toHaveLength(1);
    expect(read(s).isBusy).toBe(false); expect(read(s, "object-2").isBusy).toBe(false);
    gate.requests[0].resolve(); await Promise.resolve();
  } finally {gate.hold = false; gate.requests.forEach(request => request.resolve()); s.cancelPendingCommands(); await Promise.allSettled(pending); s.dispose();}
});
it.each(["independent", "refreshAll"] as const)("coordinates %s sources without losing either selection", async operation => {
  const {s, gate} = await fixture(), pending: Promise<unknown>[] = [];
  try {
    const definition = s.snapshot().workbook.pivotEditor("pivot-1")!.report.definition;
    expect(await s.execute({kind: "pivot.create", name: "Independent", sheetId: "sheet-1", anchor: {row: 22, col: 0},
      definition, source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 3, col: 2}}, fieldIds: ["region", "product", "sales"], refreshPolicy: "manual"}})).toMatchObject({status: "committed"});
    expect(await s.execute({kind: "slicer.create", definition: {sheetId: "sheet-1", name: "Independent region", zIndex: 2,
      anchor: {cell: {row: 0, col: 8}, offsetX: 0, offsetY: 0, width: 220, height: 280},
      slicer: {sourceId: "pivot-source-2", fieldId: "region", pivotTableIds: ["pivot-2"]}}})).toMatchObject({status: "committed"});
    await s.clearHistory(); const before = s.snapshot(); gate.hold = true;
    const first = s.execute(operation === "independent" ? read(s).members[0].selectCommand! : getWorkbookPivotEditorReadModel(s.snapshot(), "pivot-1")!.refreshAllCommand!); pending.push(first);
    await vi.waitFor(() => expect(gate.requests).toHaveLength(1));
    expect(read(s, "object-3").isBusy).toBe(operation === "refreshAll");
    const second = s.execute(read(s, "object-3").members[1].selectCommand!); pending.push(second);
    if (operation === "independent") await vi.waitFor(() => expect(gate.requests).toHaveLength(2));
    else {await new Promise(resolve => setTimeout(resolve, 0)); expect(gate.requests).toHaveLength(1);}
    gate.requests[0].resolve(); expect(await first).toMatchObject({status: "committed"});
    await vi.waitFor(() => expect(gate.requests).toHaveLength(2));
    gate.requests[1].resolve(); expect(await second).toMatchObject({status: "committed"});
    expect(read(s, "object-3")).toMatchObject({isBusy: false, selectionActive: true});
    expect(s.snapshot().workbook.pivotEditor("pivot-2")!.report.definition.filters).toMatchObject([{items: ["West"]}]);
    if (operation === "independent") expect(s.snapshot().workbook.pivotEditor("pivot-1")!.report.definition.filters).toMatchObject([{items: ["East"]}]);
    const after = s.snapshot();
    await s.undo(); await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {gate.hold = false; gate.requests.forEach(request => request.resolve()); s.cancelPendingCommands(); await Promise.allSettled(pending); s.dispose();}
});

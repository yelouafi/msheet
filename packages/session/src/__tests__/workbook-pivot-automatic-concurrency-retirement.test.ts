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
    expect(await s.execute(getWorkbookPivotEditorReadModel(s.snapshot())!.sourceSettings.refreshCommand!)).toMatchObject({status: "committed"});
    await s.clearHistory();
    return {s, gate, execute};
  } catch (error) {s.dispose(); throw error;}
}
it.each(["fieldFirst", "sourceFirst"] as const)("keeps a field command when automatic calculation overlaps (%s)", async order => {
  const {s, gate} = await fixture();
  const pending: Promise<unknown>[] = [];
  let unsubscribe = () => {};
  try {
    const before = s.snapshot(), initial = getWorkbookPivotEditorReadModel(before)!;
    const publications: typeof before.workbook[] = [];
    let observed = before.workbook;
    unsubscribe = s.subscribe(() => {
      const next = s.snapshot().workbook;
      if (next !== observed) {publications.push(next); observed = next;}
    });
    gate.hold = true;
    const edit = s.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 2, input: "25"}]});
    pending.push(edit);
    await vi.waitFor(() => expect(gate.releases).toHaveLength(1));
    const model = getWorkbookPivotEditorReadModel(s.snapshot())!;
    const remove = model.areas.find(area => area.area === "values")!.items[1].removeCommand!;
    const field = s.execute(remove); pending.push(field);
    await vi.waitFor(() => expect(gate.releases).toHaveLength(2));
    expect(s.snapshot().workbook).toBe(before.workbook);
    // Publish the field command first; replan the pending automatic source edit.
    gate.hold = false;
    if (order === "fieldFirst") {
      gate.releases[1](); expect(await field).toMatchObject({status: "committed"});
      expect(await edit).toMatchObject({status: "committed"});
    } else {
      gate.releases[0](); expect(await edit).toMatchObject({status: "committed"});
      gate.releases[1](); expect(await field).toMatchObject({status: "committed"});
    }
    const after = s.snapshot();
    expect(publications).toHaveLength(2);
    expect(publications.map(version => version.cell("sheet-1", {row: 1, col: 2})?.input)).toEqual(order === "fieldFirst" ? ["20", "25"] : ["25", "25"]);
    expect(publications.map(version => version.pivotEditor(initial.pivotId)!.report.definition.measures.length)).toEqual(order === "fieldFirst" ? [1, 1] : [2, 1]);
    const salesFieldId = initial.fields.find(field => field.name === "Sales")!.id;
    for (const version of publications) {
      const retained = version.document().results.pivots[initial.pivotId];
      const sourceValue = version.cell("sheet-1", {row: 1, col: 2})!.value;
      expect(retained.sourceSnapshot.records[0][salesFieldId]).toEqual(sourceValue);
      const measures = version.pivotEditor(initial.pivotId)!.report.definition.measures;
      expect(version.cell(initial.sheetId, {row: 1, col: 2})?.value).toEqual(measures.length === 2 ? sourceValue : undefined);
    }
    if (order === "fieldFirst") expect(gate.cancellations).toBeGreaterThanOrEqual(1);
    expect(after.workbook.pivotEditor(initial.pivotId)!.report.definition.measures).toHaveLength(1);
    expect(after.workbook.cell("sheet-1", {row: 1, col: 2})?.input).toBe("25");
    expect(after.workbook.cell(initial.sheetId, {row: 1, col: 1})?.value).toEqual({kind: "number", value: 2});
    expect(after.workbook.cell(initial.sheetId, {row: 1, col: 2})).toBeUndefined();
    expect(after.history.undoDepth).toBe(2); expect(after.pendingCommandCount).toBe(0);
    gate.releases[0](); await gate.results[0]; await Promise.resolve();
    expect(s.snapshot().workbook.document()).toEqual(after.workbook.document()); expect(s.snapshot().history).toEqual(after.history);
    expect(publications).toHaveLength(2); unsubscribe();
    await s.undo(); await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {unsubscribe(); gate.hold = false; gate.releases.forEach(release => release()); s.cancelPendingCommands(); await Promise.allSettled(pending); s.dispose();}
});
it("cancels the automatic source transaction and ignores its late result", async () => {
  const {s, gate} = await fixture();
  try {
    const before = s.snapshot(); gate.hold = true;
    const edit = s.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 2, input: "25"}]});
    await vi.waitFor(() => expect(gate.releases).toHaveLength(1));
    expect(s.snapshot().pendingCommandCount).toBe(1); expect(s.snapshot().workbook).toBe(before.workbook);
    expect(s.cancelPendingCommands()).toBe(true);
    expect(await edit).toMatchObject({status: "rejected", code: "canceled"});
    expect(gate.cancellations).toBe(1);
    expect(s.snapshot().pendingCommandCount).toBe(0);
    expect(s.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(s.snapshot().history).toEqual(before.history);
    gate.hold = false; gate.releases[0](); await gate.results[0]; await Promise.resolve();
    expect(s.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(s.snapshot().history).toEqual(before.history);
    expect(s.snapshot().workbook.cell("sheet-1", {row: 1, col: 2})?.input).toBe("20");
  } finally {gate.hold = false; gate.releases.forEach(release => release()); s.dispose();}
});

it("rejects a queued successor across a source publication and accepts a fresh explicit retry", async () => {
  const {s, gate} = await fixture(), pending: Promise<unknown>[] = [];
  try {
    const before = s.snapshot(), model = getWorkbookPivotEditorReadModel(before)!;
    gate.hold = true;
    const source = s.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 1, input: "4"}]});
    pending.push(source);
    await vi.waitFor(() => expect(gate.releases).toHaveLength(1));
    const first = s.execute(model.areas.find(area => area.area === "values")!.items[1].removeCommand!);
    const second = s.execute(model.measures[0].aggregations.find(option => option.summarizeBy === "average")!.command!);
    pending.push(first, second);
    await vi.waitFor(() => expect(gate.releases).toHaveLength(2));
    gate.hold = false;
    gate.releases[0](); expect(await source).toMatchObject({status: "committed"});
    const afterSource = s.snapshot();
    gate.releases[1](); expect(await first).toMatchObject({status: "committed"});
    const afterFirst = s.snapshot();
    expect(await second).toMatchObject({status: "rejected", code: "staleRevision"});
    expect(s.snapshot().workbook).toBe(afterFirst.workbook);
    expect(s.snapshot().history).toEqual(afterFirst.history);
    expect(afterFirst.workbook.pivotEditor(model.pivotId)!.report.definition.measures).toMatchObject([{summarizeBy: "sum"}]);
    expect(afterFirst.workbook.cell(model.sheetId, {row: 1, col: 1})?.value).toEqual({kind: "number", value: 4});
    const fresh = getWorkbookPivotEditorReadModel(s.snapshot())!;
    expect(await s.execute(fresh.measures[0].aggregations.find(option => option.summarizeBy === "average")!.command!)).toMatchObject({status: "committed"});
    const afterRetry = s.snapshot();
    expect(afterRetry.workbook.pivotEditor(model.pivotId)!.report.definition.measures).toMatchObject([{summarizeBy: "average"}]);
    expect(afterRetry.history.undoDepth).toBe(3);
    expect(afterRetry.pendingCommandCount).toBe(0);
    for (const snapshot of [afterFirst, afterSource, before]) {
      await s.undo(); expect(s.snapshot().workbook.document()).toEqual(snapshot.workbook.document());
    }
    for (const snapshot of [afterSource, afterFirst, afterRetry]) {
      await s.redo(); expect(s.snapshot().workbook.document()).toEqual(snapshot.workbook.document());
    }
  } finally {gate.hold = false; gate.releases.forEach(release => release()); s.cancelPendingCommands(); await Promise.allSettled(pending); s.dispose();}
});

it("cancels both overlapping commands atomically and ignores both late results", async () => {
  const {s, gate} = await fixture(), pending: Promise<unknown>[] = [];
  try {
    const before = s.snapshot(), model = getWorkbookPivotEditorReadModel(before)!;
    gate.hold = true;
    const source = s.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 2, input: "25"}]});
    pending.push(source);
    await vi.waitFor(() => expect(gate.releases).toHaveLength(1));
    const field = s.execute(model.areas.find(area => area.area === "values")!.items[1].removeCommand!);
    pending.push(field);
    await vi.waitFor(() => expect(gate.releases).toHaveLength(2));
    expect(s.snapshot().pendingCommandCount).toBe(2);
    expect(s.cancelPendingCommands()).toBe(true);
    for (const result of await Promise.all(pending)) expect(result).toMatchObject({status: "rejected", code: "canceled"});
    expect(gate.cancellations).toBe(2);
    expect(s.snapshot().pendingCommandCount).toBe(0);
    expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(s.snapshot().history).toEqual(before.history);
    gate.hold = false; gate.releases.forEach(release => release());
    await Promise.allSettled(gate.results); await Promise.resolve();
    expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(s.snapshot().history).toEqual(before.history);
  } finally {gate.hold = false; gate.releases.forEach(release => release()); s.cancelPendingCommands(); await Promise.allSettled(pending); s.dispose();}
});

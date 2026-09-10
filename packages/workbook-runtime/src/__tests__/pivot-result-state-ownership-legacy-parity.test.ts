import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";
it("owns loaded result revisions and fields and isolates nested collision diagnostics from caller mutation", async () => {
  const seed = createWorkbookRuntime({rows: 100, cols: 20}, () => {}), sheetId = "sheet-1", pivotId = "pivot-1";
  expect((await seed.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Region"}, {row: 1, col: 0, input: "North"}, {row: 1, col: 2, input: "Blocked"}]})).status).toBe("committed");
  expect((await seed.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 5, col: 4},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["region"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: [{id: "count", sourceFieldId: "region", caption: "Count", summarizeBy: "count"}]}})).status).toBe("committed");
  const document = JSON.parse(JSON.stringify(seed.snapshot().document())), input = document.results.pivots[pivotId];
  const loaded = loadWorkbookRuntime(document, {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  const runtime = loaded.runtime, before = runtime.snapshot();
  input.sourceRevision = 99; input.sourceSnapshot.fields[0].name = "Mutated";
  delete document.results.pivots[pivotId];
  const result = before.document().results.pivots[pivotId];
  expect(result).toMatchObject({sourceRevision: 1, sourceSnapshot: {fields: [{name: "Region"}]}});
  expect(() => {(result as {sourceRevision: number}).sourceRevision = 42;}).toThrow();
  expect(() => {(result.sourceSnapshot.fields[0] as {name: string}).name = "Mutated again";}).toThrow();
  const command = {kind: "pivot.setPlacements" as const, updates: [{pivotId, sheetId, anchor: {row: 1, col: 2}}]};
  const failure = await runtime.execute(command);
  expect(failure).toMatchObject({status: "rejected", code: "pivotCollision", pivotTableId: pivotId,
    blocking: {kind: "cell", sheetId, bounds: {topLeft: {row: 1, col: 2}, bottomRight: {row: 1, col: 2}}}});
  if (failure.status !== "rejected" || !failure.blocking) throw Error("Expected collision diagnostic");
  expect(() => {(failure.blocking!.bounds.topLeft as {row: number}).row = 99;}).toThrow();
  command.updates[0].anchor.row = 9;
  expect(failure.blocking.bounds.topLeft).toEqual({row: 1, col: 2});
  expect(runtime.snapshot()).toBe(before);
  expect(before.document().results.pivots[pivotId]).toBe(result);
  const repeated = await runtime.execute({...command, updates: [{pivotId, sheetId, anchor: {row: 1, col: 2}}]});
  expect(repeated).toEqual(failure); expect(runtime.snapshot()).toBe(before);
});

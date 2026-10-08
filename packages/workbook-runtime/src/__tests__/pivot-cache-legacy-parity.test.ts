import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";
async function fixture() {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  const commit = async (command: WorkbookCommand) => expect((await runtime.execute(command)).status).toBe("committed");
  const source = {kind: "range" as const, sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}},
    fieldIds: ["region", "other"], refreshPolicy: "manual" as const};
  await commit({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Region"}, {row: 0, col: 1, input: "Other"}, {row: 1, col: 0, input: "North"}]});
  await commit({kind: "pivot.create", name: "Report", sheetId: "sheet-1", anchor: {row: 0, col: 4}, source,
    definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: [{id: "count", sourceFieldId: "region", caption: "Count", summarizeBy: "count"}]}});
  const sourceId = runtime.snapshot().pivotReports()[0].sourceId;
  return {runtime, commit, source, sourceId};
}
it("owns the original raw source revision across command input, document ingress and snapshot egress", async () => {
  const f = await fixture(), snapshot = f.runtime.snapshot(), captured = snapshot.document().results.pivots["pivot-1"].sourceSnapshot;
  f.source.range.end.row = 9;
  expect(captured.source).toMatchObject({id: f.sourceId, revision: 1, range: {end: {row: 2, col: 1}}});
  expect(captured.fields[0]).toMatchObject({name: "Region"}); expect(captured.records[0]).toMatchObject({region: "North"});
  const document = JSON.parse(JSON.stringify(snapshot.document())), input = document.results.pivots["pivot-1"].sourceSnapshot;
  const loaded = loadWorkbookRuntime(document, {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  input.fields[0].name = "Mutated"; input.records[0].region = "South"; input.source.range.end.row = 9;
  document.pivotSources[f.sourceId].revision = 99;
  const retained = loaded.runtime.snapshot().document().results.pivots["pivot-1"].sourceSnapshot;
  expect(retained.source).toMatchObject({id: f.sourceId, revision: 1, range: {end: {row: 2, col: 1}}});
  expect(retained.fields[0]).toMatchObject({name: "Region"}); expect(retained.records[0]).toMatchObject({region: "North"});
  expect(() => {(retained.fields[0] as {name: string}).name = "Mutated again";}).toThrow();
  expect(() => {(retained.records[0] as Record<string, unknown>).region = "South";}).toThrow();
  expect(Object.isFrozen(retained.source)).toBe(true);
  expect(loaded.runtime.snapshot().document().results.pivots["pivot-1"].sourceSnapshot).toBe(retained);
});
it("keeps policy-only revisions stable and distinguishes stale manual captures from changed bindings", async () => {
  const f = await fixture(), initial = f.runtime.snapshot(), raw = initial.document().results.pivots["pivot-1"].sourceSnapshot;
  await f.commit({kind: "pivot.setSources", updates: [{sourceId: f.sourceId, source: {...f.source, refreshPolicy: "onSourceChange"}}]});
  const automatic = f.runtime.snapshot().document();
  expect(automatic.pivotSources[f.sourceId].revision).toBe(1);
  expect(automatic.results.pivots["pivot-1"].sourceRevision).toBe(1);
  expect(automatic.results.pivots["pivot-1"].sourceSnapshot.records).toEqual(raw.records);
  await f.commit({kind: "pivot.setSources", updates: [{sourceId: f.sourceId, source: f.source}]});
  const manual = f.runtime.snapshot().document().results.pivots["pivot-1"];
  await f.commit({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "South"}]});
  const stale = f.runtime.snapshot().document();
  expect(stale.pivotSources[f.sourceId].revision).toBe(2);
  expect(stale.results.pivots["pivot-1"]).toBe(manual);
  expect(stale.results.pivots["pivot-1"].sourceRevision).toBe(1);
  expect(stale.results.pivots["pivot-1"].sourceSnapshot.records[0]).toMatchObject({region: "North"});
  await f.commit({kind: "pivot.refresh", pivotIds: ["pivot-1"]});
  expect(f.runtime.snapshot().document().results.pivots["pivot-1"]).toMatchObject({sourceRevision: 2, sourceSnapshot: {records: [{region: "South", other: null}, {region: null, other: null}]}});
  await f.commit({kind: "pivot.setSources", updates: [{sourceId: f.sourceId, source: {...f.source, range: {...f.source.range, end: {row: 3, col: 1}}}}]});
  const rebound = f.runtime.snapshot().document();
  expect(rebound.pivotSources[f.sourceId].revision).toBe(3);
  expect(rebound.results.pivots["pivot-1"]).toMatchObject({sourceRevision: 3, sourceSnapshot: {source: {range: {end: {row: 3, col: 1}}}}});
  expect(raw.source).toMatchObject({revision: 1, range: {end: {row: 2, col: 1}}}); expect(raw.records[0]).toMatchObject({region: "North"});
});

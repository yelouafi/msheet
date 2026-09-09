import {expect, it} from "vitest";
import {createWorkbookRuntime} from "../index";
import type {WorkbookCommand} from "../commands";

async function fixture() {
  const runtime = createWorkbookRuntime({rows: 30, cols: 15}, () => {}), sheetId = "sheet-1";
  const commit = async (command: WorkbookCommand) => {expect((await runtime.execute(command)).status).toBe("committed");};
  await commit({kind: "cells.write", sheetId, writes: [["Month", "Sales"], ["Jan", "10"]]
    .flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
  await commit({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 5, col: 5},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, fieldIds: ["month", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["month"], columnFieldIds: [], filters: [], measures: [{id: "sales", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}});
  return {runtime, commit, sheetId};
}
it("reads owned authored and retained Pivot metadata without serializing or refreshing", async () => {
  const {runtime, commit, sheetId} = await fixture(), before = runtime.snapshot(), original = before.pivotEditor("pivot-1")!;
  expect(original).toMatchObject({report: {id: "pivot-1", name: "Report"}, source: {kind: "range", refreshPolicy: "manual"},
    retained: {sourceChanged: false, fields: [{id: "month", name: "Month"}, {id: "sales", name: "Sales"}], range: {start: {row: 5, col: 5}}}});
  expect(Object.keys(original).sort()).toEqual(["report", "retained", "source"]);
  expect(Object.keys(original.retained!).sort()).toEqual(["definition", "effectiveFilters", "effectiveMeasures", "fields", "locale", "range", "resultRevision", "sourceChanged", "sourceFields", "sourceRevision"]);
  expect(Object.isFrozen(original.retained?.fields[0])).toBe(true);
  expect(runtime.snapshot()).toBe(before);
  await commit({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "99"}]});
  const stale = runtime.snapshot().pivotEditor("pivot-1")!;
  expect(stale.retained?.sourceChanged).toBe(true);
  expect(stale.retained?.sourceRevision).toBe(original.retained?.sourceRevision);
  expect(stale.retained?.resultRevision).toBe(original.retained?.resultRevision);
  expect(stale.source.revision).toBeGreaterThan(original.source.revision);
  await commit({kind: "pivot.refresh", pivotIds: ["pivot-1"]});
  expect(runtime.snapshot().pivotEditor("pivot-1")!.retained?.sourceChanged).toBe(false);
  expect(before.pivotEditor("pivot-1")).toEqual(original);
  await commit({kind: "pivot.setPlacements", updates: [{pivotId: "pivot-1", sheetId, anchor: {row: 12, col: 5}}]});
  expect(runtime.snapshot().pivotEditor("pivot-1")!.retained?.range?.start.row).toBe(12);
  expect(original.retained?.range?.start.row).toBe(5);
});
it("does not confuse missing or inherited names with report identities", async () => {
  const {runtime, commit} = await fixture();
  for (const id of ["missing", "__proto__", "constructor"]) expect(runtime.snapshot().pivotEditor(id)).toBeNull();
  const before = runtime.snapshot();
  await commit({kind: "pivot.delete", pivotIds: ["pivot-1"]});
  expect(runtime.snapshot().pivotEditor("pivot-1")).toBeNull();
  expect(before.pivotEditor("pivot-1")?.report.name).toBe("Report");
});
it("reads effective members from a retained version without refreshing manual sources", async () => {
  const {runtime, commit, sheetId} = await fixture(), before = runtime.snapshot();
  const members = before.pivotMembers("pivot-1", "sales")!;
  expect(members.members).toEqual([{fieldId: "sales", value: {kind: "number", value: 10}, count: 1}]);
  expect(Object.isFrozen(members.members[0]!.value)).toBe(true);
  await commit({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "99"}]});
  const stale = runtime.snapshot();
  expect(stale.pivotMembers("pivot-1", "sales")).toEqual(members);
  expect(runtime.snapshot()).toBe(stale);
  await commit({kind: "pivot.refresh", pivotIds: ["pivot-1"]});
  expect(runtime.snapshot().pivotMembers("pivot-1", "sales")!.members[0]!.value).toEqual({kind: "number", value: 99});
  expect(before.pivotMembers("pivot-1", "sales")).toEqual(members);
  for (const id of ["missing", "__proto__", "constructor"]) {
    expect(stale.pivotMembers(id, "sales")).toBeNull();
    expect(stale.pivotMembers("pivot-1", id)).toBeNull();
  }
});
it("distinguishes original source members from effective grouped members", async () => {
  const {runtime, commit} = await fixture();
  const definition = runtime.snapshot().pivotEditor("pivot-1")!.report.definition;
  await commit({kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1", definition: {...definition,
    manualGroupings: [{fieldId: "month", fieldName: "Period", groups: [{id: "period", name: "Period", items: ["Jan", "Feb"]}]}]}}]});
  const snapshot = runtime.snapshot();
  expect(snapshot.pivotMembers("pivot-1", "month:manual-group", "source")).toBeNull();
  const source = snapshot.pivotMembers("pivot-1", "month", "source")!;
  expect(source.members).toEqual([{fieldId: "month", value: "Jan", count: 1}]);
  expect(Object.isFrozen(source.members[0])).toBe(true);
  expect(snapshot.pivotMembers("pivot-1", "month:manual-group")!.members[0]!.value).not.toBe("Jan");
  expect(snapshot.pivotMembers("pivot-1", "missing", "source")).toBeNull();
  expect(snapshot.pivotMembers("pivot-1", "month", "invalid" as "source")).toBeNull();
  expect(runtime.snapshot()).toBe(snapshot);
});

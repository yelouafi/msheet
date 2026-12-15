import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookPivotItemFilterReadModel} from "../workbook-pivot-item-filter";
async function fixture() {
  const session = createWorkbookSession({rows: 40, cols: 20}, () => {}), sheetId = "sheet-1";
  await session.pasteText("Region\tSales\nEast\t10\nEast\t20\nWest\t30");
  expect((await session.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 8, col: 5},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}}, fieldIds: ["region", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [{id: "region-filter", kind: "items", fieldId: "region", mode: "exclude", items: []}],
      measures: [{id: "sales", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
  const read = () => getWorkbookPivotItemFilterReadModel(session.snapshot(), "pivot-1", "region-filter")!;
  return {session, read};
}
it("toggles members, selects none/all and restores the exact retained report", async () => {
  const {session, read} = await fixture(), initial = read(), before = session.snapshot().workbook.document();
  expect(initial.members.map(({label, count, selected}) => ({label, count, selected}))).toEqual([
    {label: "East", count: 2, selected: true}, {label: "West", count: 1, selected: true}]);
  expect((await session.execute(initial.members[0]!.command!)).status).toBe("committed");
  expect(read().members.map(item => item.selected)).toEqual([false, true]);
  expect(session.snapshot().workbook.cell("sheet-1", {row: 9, col: 5})?.value).toBe("West");
  expect(await session.execute(initial.members[0]!.command!)).toMatchObject({status: "rejected", code: "staleRevision"});
  expect((await session.execute(read().noneCommand!)).status).toBe("committed");
  expect(read().members.every(item => !item.selected)).toBe(true);
  expect((await session.execute(read().members[0]!.command!)).status).toBe("committed");
  expect(read().filter).toMatchObject({mode: "include", items: ["East"]});
  expect((await session.execute(read().allCommand!)).status).toBe("committed");
  expect(read().filter).toMatchObject({mode: "exclude", items: []});
  for (let i = 0; i < 4; i++) await session.undo();
  expect(session.snapshot().workbook.document()).toEqual(before);
  expect(initial.members.every(item => item.selected)).toBe(true); session.dispose();
});
it("uses original source members for grouped report filters and retains manual source versions", async () => {
  const {session, read} = await fixture();
  const definition = session.snapshot().workbook.pivotEditor("pivot-1")!.report.definition;
  expect((await session.execute({kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1", definition: {...definition,
    manualGroupings: [{fieldId: "region", fieldName: "Grouped region", groups: [{id: "all", name: "All", items: ["East", "West"]}]}]}}]})).status).toBe("committed");
  const original = read();
  expect(original.members.map(item => item.label)).toEqual(["East", "West"]);
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 3, col: 0, input: "North"}]});
  expect(read().members.map(item => item.label)).toEqual(["East", "West"]);
  expect(await session.execute(original.members[0]!.command!)).toMatchObject({status: "rejected", code: "staleRevision"});
  expect((await session.execute({kind: "session.refreshPivot", pivotId: "pivot-1", sheetId: "sheet-1", expectedRevision: session.snapshot().workbook.revision})).status).toBe("committed");
  expect(read().members.map(item => item.label)).toEqual(["East", "North"]);
  session.dispose();
});
it("rejects invalid member positions and protected filter edits without publication", async () => {
  const {session, read} = await fixture(), command = read().members[0]!.command!, before = session.snapshot().workbook;
  for (const memberIndex of [-1, 0.5, 99, NaN]) {
    expect((await session.execute({...command, kind: "session.editPivotItemFilter", filterId: "region-filter", edit: {kind: "toggle", memberIndex}})).status).toBe("rejected");
    expect(session.snapshot().workbook).toBe(before);
  }
  expect(getWorkbookPivotItemFilterReadModel(session.snapshot(), "pivot-1", "missing")).toBeNull();
  const {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} = await import("@msheet/core/protection");
  await session.execute({kind: "sheet.protect", sheetId: "sheet-1", definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, pivotTables: false}}});
  expect(read().members).toHaveLength(2);
  expect(read().members.every(item => !item.command)).toBe(true);
  expect((await session.execute({...command, expectedRevision: session.snapshot().workbook.revision})).status).toBe("rejected");
  session.dispose();
});

it("applies staged members once, normalizes all and rejects forged or stale selections", async () => {
  const {session, read} = await fixture(), before = session.snapshot().workbook.document(), target = read().target!;
  for (const memberIndices of [[-1], [0.5], [99], [0, 0, 0], [NaN]]) {
    expect((await session.execute({...target, edit: {kind: "members", memberIndices}})).status).toBe("rejected");
    expect(session.snapshot().workbook.document()).toEqual(before);
  }
  expect((await session.execute({...target, edit: {kind: "members", memberIndices: [0]}})).status).toBe("committed");
  expect(read().filter).toMatchObject({mode: "include", items: ["East"]});
  const after = session.snapshot().workbook.document();
  expect(await session.execute({...target, edit: {kind: "members", memberIndices: [1]}})).toMatchObject({status: "rejected", code: "staleRevision"});
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
  await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
  await session.execute({...read().target!, edit: {kind: "members", memberIndices: [1, 0]}});
  expect(read().filter).toMatchObject({mode: "exclude", items: []});
  session.dispose();
});

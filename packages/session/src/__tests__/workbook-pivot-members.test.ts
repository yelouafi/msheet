import {expect, it, vi} from "vitest";
import {synchronousPivotComputationExecutor} from "@msheet/pivot";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookPivotMemberReadModels} from "../workbook-pivot-member-read-model";
async function fixture(axis: "row" | "column" = "row") {
  const host = {hold: false, releases: [] as (() => void)[]};
  const execute = vi.fn((...args: Parameters<typeof synchronousPivotComputationExecutor.execute>) => {
    const execution = synchronousPivotComputationExecutor.execute(...args);
    const gate = host.hold ? new Promise<void>(resolve => host.releases.push(resolve)) : Promise.resolve();
    return {...execution, result: Promise.all([execution.result, gate]).then(([result]) => result)};
  });
  const session = createWorkbookSession({rows: 40, cols: 20, pivotComputationExecutor: {execute}}, error => {throw error;});
  await session.pasteText("Region\tCity\tSales\nEast\tBoston\t20\nEast\tCambridge\t10\nWest\tMiami\t30");
  await session.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-1", anchor: {row: 10, col: 5},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 3, col: 2}}, fieldIds: ["region", "city", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: axis === "row" ? ["region", "city"] : [], columnFieldIds: axis === "column" ? ["region", "city"] : [], filters: [], measures: [{id: "sales", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}});
  return {session, execute, host};
}
const range = {start: {row: 10, col: 5}, end: {row: 20, col: 15}};
it.each(["row", "column"] as const)("collapses and expands retained %s members with exact history and no source recapture", async axis => {
  const {session, execute} = await fixture(axis);
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 2, col: 2, input: "100"}]});
  const before = session.snapshot(), controls = getWorkbookPivotMemberReadModels(before, range), first = controls.find(member => member.label === "East")!;
  expect(first.command).toMatchObject({kind: "session.setPivotMemberExpanded", axis, expanded: false, expectedRevision: before.workbook.revision});
  expect(first.enabled).toBe(true); expect(Object.isFrozen(first.command)).toBe(true);
  const calls = execute.mock.calls.length;
  expect((await session.execute(first.command)).status).toBe("committed");
  const after = session.snapshot().workbook.document(), report = after.pivotTables['pivot-1']!;
  expect(report.definition[axis === "row" ? "collapsedRowMemberIds" : "collapsedColumnMemberIds"]).toEqual([first.memberId]);
  expect(after.results.pivots['pivot-1']!.sourceSnapshot).toEqual(before.workbook.document().results.pivots['pivot-1']!.sourceSnapshot);
  expect(execute.mock.calls.length).toBe(calls + 1);
  expect((await session.execute(first.command)).status).toBe("rejected");
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
  const expand = getWorkbookPivotMemberReadModels(session.snapshot(), range).find(member => member.memberId === first.memberId)!;
  expect(expand.command.expanded).toBe(true);
  expect((await session.execute(expand.command)).status).toBe("committed");
  expect(session.snapshot().workbook.pivotEditor('pivot-1')!.report.definition[axis === "row" ? "collapsedRowMemberIds" : "collapsedColumnMemberIds"]).toEqual([]);
  expect(getWorkbookPivotMemberReadModels(before, range)).toEqual(controls); session.dispose();
});
it("rejects unavailable and forged member targets without changing the workbook", async () => {
  const {session} = await fixture(), command = getWorkbookPivotMemberReadModels(session.snapshot(), range)[0].command;
  const before = session.snapshot().workbook.document();
  for (const invalid of [{...command, memberId: "missing"}, {...command, sheetId: "missing"}, {...command, pivotId: "__proto__"}])
    expect((await session.execute(invalid)).status).toBe("rejected");
  expect(session.snapshot().workbook.document()).toEqual(before);
  expect(getWorkbookPivotMemberReadModels(session.snapshot(), range)).toHaveLength(2);
  session.beginEdit("draft"); expect(getWorkbookPivotMemberReadModels(session.snapshot(), range).every(item => !item.enabled)).toBe(true);
  expect((await session.execute(command)).status).toBe("rejected"); session.cancelEdit();
  await session.execute({kind: "sheet.protect", sheetId: "sheet-1", definition: {permissions: DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}});
  const protectedBefore = session.snapshot().workbook.document(), protectedControls = getWorkbookPivotMemberReadModels(session.snapshot(), range);
  expect(protectedControls).toHaveLength(2);
  expect(protectedControls.every(item => !item.enabled)).toBe(true);
  expect((await session.execute(protectedControls[0].command)).status).toBe("rejected");
  expect(session.snapshot().workbook.document()).toEqual(protectedBefore); session.dispose();
});

it("publishes member collapse after a foreground edit without recapturing manual source data", async () => {
  const {session, host} = await fixture();
  await session.clearHistory();
  const before = session.snapshot();
  const command = getWorkbookPivotMemberReadModels(before, range).find(member => member.label === "East")!.command;
  host.hold = true;
  const pending = session.execute(command);
  await vi.waitFor(() => expect(host.releases).toHaveLength(1));
  expect((await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 2, col: 2, input: "100"}]})).status).toBe("committed");
  const afterEdit = session.snapshot().workbook.document();
  await session.selectCell("sheet-1", {row: 8, col: 3});
  host.hold = false; host.releases[0]();
  expect((await pending).status).toBe("committed");
  const after = session.snapshot().workbook.document();
  expect(after.results.pivots['pivot-1']!.sourceSnapshot).toEqual(before.workbook.document().results.pivots['pivot-1']!.sourceSnapshot);
  expect(session.snapshot().selection.activeCell).toEqual({row: 8, col: 3});
  expect(session.snapshot().pendingCommandCount).toBe(0);
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(afterEdit);
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  await session.redo(); await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
  session.dispose();
});

import {expect, it} from "vitest";
import {createWorkbookSession, loadWorkbookSession} from "../workbook-session";
import {getWorkbookPivotEditorReadModel} from "../workbook-pivot-editor";
async function fixture() {
  const session = createWorkbookSession({rows: 45, cols: 20}, () => {});
  await session.pasteText("Region\tSales\nEast\t10\nWest\t20");
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [["Sales", "Region", "Extra"], ["50", "East", "A"], ["60", "West", "B"]]
    .flatMap((row, r) => row.map((input, col) => ({row: r, col: col + 4, input})))});
  expect((await session.execute({kind: "pivot.create", name: "Regions", sheetId: "sheet-1", anchor: {row: 8, col: 4},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["region", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: [{id: "sales", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
  const read = () => getWorkbookPivotEditorReadModel(session.snapshot(), "pivot-1")!;
  const command = (range: string) => ({...read().sourceSettings.target!, edit: {kind: "range" as const, sheetId: "sheet-1", range}});
  return {session, read, command};
}
it("changes shared sources by header identity and refreshes all consumers atomically", async () => {
  const {session, read, command} = await fixture();
  expect((await session.execute({kind: "pivot.duplicate", pivotId: "pivot-1", name: "Copy", sheetId: "sheet-1", anchor: {row: 8, col: 10}})).status).toBe("committed");
  const before = session.snapshot().workbook.document(), stale = command("E1:G3");
  expect(read().sourceSettings.reports.map(report => report.label)).toEqual(["Sheet1!Regions", "Sheet1!Copy"]);
  expect((await session.execute(command("E1:G3"))).status).toBe("committed");
  expect(read().source).toMatchObject({kind: "range", fieldIds: ["sales", "region", "pivot-source-1:field:1"]});
  for (const col of [5, 11]) expect(session.snapshot().workbook.cell("sheet-1", {row: 9, col})?.value).toEqual({kind: "number", value: 50});
  expect(await session.execute(stale)).toMatchObject({status: "rejected", code: "staleRevision"});
  const document = session.snapshot().workbook.document(), loaded = loadWorkbookSession(document, {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status === "loaded") {expect(loaded.session.snapshot().workbook.document()).toEqual(document); loaded.session.dispose();}
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before); session.dispose();
});
it("rejects removed fields, empty/invalid sources and protected linked reports", async () => {
  const {session, read, command} = await fixture(), before = session.snapshot().workbook;
  for (const range of ["E1:E3", "J1:J2", "A1", "Missing!A1:B3", "", "A1:Z9999"]) {
    expect((await session.execute(command(range))).status).toBe("rejected"); expect(session.snapshot().workbook).toBe(before);
  }
  await session.execute({kind: "sheet.create", name: "Protected"});
  await session.execute({kind: "pivot.duplicate", pivotId: "pivot-1", name: "Protected report", sheetId: "sheet-2", anchor: {row: 0, col: 0}});
  const {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} = await import("@msheet/core/protection");
  const target = read().sourceSettings.target!;
  await session.execute({kind: "sheet.protect", sheetId: "sheet-2", definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, pivotTables: false}}});
  expect(read().sourceSettings.target).toBeNull();
  expect((await session.execute({...target, expectedRevision: session.snapshot().workbook.revision, edit: {kind: "range", sheetId: "sheet-1", range: "E1:G3"}})).status).toBe("rejected"); session.dispose();
});
it("toggles automatic source refresh and restores its policy through undo", async () => {
  const {session, read} = await fixture();
  expect((await session.execute(read().sourceSettings.refreshCommand!)).status).toBe("committed");
  expect(read().sourceSettings.automatic).toBe(true);
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 1, input: "99"}]});
  expect(session.snapshot().workbook.cell("sheet-1", {row: 9, col: 5})?.value).toEqual({kind: "number", value: 99});
  expect((await session.execute(read().sourceSettings.refreshCommand!)).status).toBe("committed");
  expect(read().sourceSettings.automatic).toBe(false);
  await session.undo(); expect(read().sourceSettings.automatic).toBe(true); session.dispose();
});

it("qualifies equal pivot names from different sheets in shared-source lists", async () => {
  const {session, read} = await fixture();
  try {
    expect((await session.execute({kind: "sheet.create", name: "Other"})).status).toBe("committed");
    expect((await session.execute({kind: "pivot.duplicate", pivotId: "pivot-1", name: "Regions", sheetId: "sheet-2", anchor: {row: 0, col: 0}})).status).toBe("committed");
    expect(read().sourceSettings.reports.map(report => report.label)).toEqual(["Sheet1!Regions", "Other!Regions"]);
  } finally {session.dispose();}
});

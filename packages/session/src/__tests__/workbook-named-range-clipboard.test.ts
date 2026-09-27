import {afterEach, expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Name navigation must not load the legacy engine");});
vi.mock("../SpreadsheetSession", () => {throw Error("Name navigation must use the current session");});
import {createWorkbookSession, type WorkbookSession} from "../runtime";
const sessions: WorkbookSession[] = [];
async function setup() {
  const session = createWorkbookSession({rows: 10, cols: 10}, error => {throw error;}); sessions.push(session);
  await session.pasteText("source");
  const result = await session.dispatchNamedRangeCommand({kind: "createNamedRange", name: "Destination", scope: {kind: "workbook"}, reference: "B2"});
  if (!result.ok || !result.id) throw Error("Expected a name");
  session.copySelection(); return {session, id: result.id};
}
afterEach(() => {for (const session of sessions.splice(0)) session.dispose();});
it("dismisses the submitted copy outline after name navigation while retaining paste data and history", async () => {
  const {session, id} = await setup(), before = session.snapshot();
  expect(await session.dispatchNamedRangeCommand({kind: "navigateToNamedRange", id})).toEqual({ok: true, id});
  const after = session.snapshot();
  expect(after.selection.activeCell).toEqual({row: 1, col: 1});
  expect(after.clipboardOverlayVisible).toBe(false);
  expect(after.clipboard).toBe(before.clipboard);
  expect(after.history).toEqual(before.history);
  expect(after.workbook.document()).toEqual(before.workbook.document());
});
it("preserves the copied outline when name navigation fails", async () => {
  const {session} = await setup(), before = session.snapshot();
  expect(await session.dispatchNamedRangeCommand({kind: "navigateToNamedRange", id: "missing"})).toEqual({ok: false, code: "notFound"});
  expect(session.snapshot()).toBe(before);
});
it("preserves a new copy made by a navigation subscriber", async () => {
  const {session, id} = await setup(); let copied = false;
  session.subscribe(() => {if (!copied && session.snapshot().selection.activeCell.row === 1) {copied = true; session.copySelection();}});
  expect(await session.dispatchNamedRangeCommand({kind: "navigateToNamedRange", id})).toEqual({ok: true, id});
  expect(copied).toBe(true); expect(session.snapshot().clipboardOverlayVisible).toBe(true);
});
it("dismisses the outline when navigating to a table from Name Manager", async () => {
  const {session} = await setup();
  expect((await session.execute({kind: "table.create", sheetId: "sheet-1", start: {row: 3, col: 2}, end: {row: 5, col: 3}})).status).toBe("committed");
  const table = Object.values(session.snapshot().workbook.tables)[0];
  session.selectCell("sheet-1", {row: 0, col: 0}); session.copySelection(); const before = session.snapshot();
  expect(await session.dispatchNamedRangeCommand({kind: "navigateToNamedRange", id: `table:${table.id}`})).toEqual({ok: true, id: `table:${table.id}`});
  expect(session.snapshot().selection.activeCell).toEqual({row: 3, col: 2});
  expect(session.snapshot().clipboardOverlayVisible).toBe(false); expect(session.snapshot().clipboard).toBe(before.clipboard);
  expect(session.snapshot().history).toEqual(before.history); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
});

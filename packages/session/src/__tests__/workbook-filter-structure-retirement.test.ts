import {afterEach, expect, it, vi} from "vitest";
vi.mock("../SpreadsheetSession", () => {throw Error("Must use current session");});
import {createWorkbookSession, loadWorkbookSession, type WorkbookSession, type WorkbookSessionCommand} from "../runtime";
const sessions: WorkbookSession[] = [];
afterEach(() => sessions.splice(0).forEach(session => session.dispose()));
const sheetId = "sheet-1";
async function fixture(lastOpen: boolean) {
  const session = createWorkbookSession({rows:20,cols:10},error=>{throw error;}); sessions.push(session);
  expect(await session.pasteText("Status\nOpen\nClosed"+(lastOpen?"\nOpen":""))).toMatchObject({status:"committed"});
  expect(await session.execute({kind:"filter.set",target:{kind:"range",sheetId,filterId:"status"},range:{start:{row:0,col:0},end:{row:lastOpen?3:2,col:0}},criteria:{0:{type:"equals",value:"Open"}}})).toMatchObject({status:"committed"});
  expect(session.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({2:true});
  return session;
}
async function verifyHistory(session: WorkbookSession, command: WorkbookSessionCommand) {
  const before=session.snapshot(), beforeVisibility=before.workbook.sheet(sheetId).filteredRows;
  expect(await session.execute(command)).toMatchObject({status:"committed"});
  const after=session.snapshot(), afterVisibility=after.workbook.sheet(sheetId).filteredRows;
  expect(after.history.undoDepth).toBe(before.history.undoDepth+1);
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  expect(session.snapshot().workbook.sheet(sheetId).filteredRows).toEqual(beforeVisibility);
  await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  expect(session.snapshot().workbook.sheet(sheetId).filteredRows).toEqual(afterVisibility);
}
async function verifyReload(session: WorkbookSession) {
  const snapshot=session.snapshot(), loaded=loadWorkbookSession(snapshot.workbook.document(),{},error=>{throw error;});
  expect(loaded.status).toBe("loaded"); if(loaded.status!=="loaded") throw Error(loaded.message);
  try {
    expect(loaded.session.snapshot().workbook.document()).toEqual(snapshot.workbook.document());
    expect(loaded.session.snapshot().workbook.sheet(sheetId).filteredRows).toEqual(snapshot.workbook.sheet(sheetId).filteredRows);
  } finally {loaded.session.dispose();}
}
it("expands and shrinks range filters and projects snapshots with inserted rows visible through structural history",async()=>{
  const session=await fixture(true), before=session.snapshot().workbook.document();
  await verifyHistory(session,{kind:"sheet.spliceAxis",sheetId,axis:"row",operation:"insert",index:1,count:1});
  expect(session.snapshot().workbook.sheet(sheetId).filters?.status.range).toEqual({start:{row:0,col:0},end:{row:4,col:0}});
  expect(session.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({3:true});
  await verifyReload(session);
  await verifyHistory(session,{kind:"sheet.spliceAxis",sheetId,axis:"row",operation:"delete",index:1,count:1});
  expect(session.snapshot().workbook.sheet(sheetId).filters?.status.range).toEqual({start:{row:0,col:0},end:{row:3,col:0}});
  expect(session.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({2:true});
  const restored=session.snapshot().workbook.document();
  // Deletion keeps the grown dimension. An inverse command captures a fresh
  // evaluation; undo/redo above still restores each complete version exactly.
  expect(restored).toEqual({...before,defaultGrid:{rows:21,cols:10},
    sheets:{...before.sheets,[sheetId]:{...before.sheets[sheetId],gridRows:21}},
    results:{...before.results,evaluation:restored.results.evaluation}});
  await verifyReload(session);
});
it("removes a filter and releases filtered rows when its last column is deleted",async()=>{
  const session=await fixture(false);
  await verifyHistory(session,{kind:"sheet.spliceAxis",sheetId,axis:"column",operation:"delete",index:0,count:1});
  expect(Object.keys(session.snapshot().workbook.sheet(sheetId).filters??{})).toEqual([]);
  expect(session.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({});
  await verifyReload(session);
});

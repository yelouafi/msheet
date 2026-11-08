import {expect, it, vi} from "vitest";
import {FORMULA_FUNCTION_PACK as aggregates} from "@msheet/formula-pack-aggregates";
vi.mock("../SpreadsheetSession", () => {throw Error("Must use current session");});
import {createWorkbookSession, type WorkbookSession, type WorkbookSessionCommand} from "../runtime";
const sheetId="sheet-1";
async function history(session: WorkbookSession, command: WorkbookSessionCommand) {
  const before=session.snapshot(); expect(await session.execute(command)).toMatchObject({status:"committed"});
  const after=session.snapshot(); expect(after.history.undoDepth).toBe(before.history.undoDepth+1);
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(session.snapshot().selection).toEqual(before.selection);
  await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document()); expect(session.snapshot().selection).toEqual(after.selection);
}
it.each([false,true])("inserts before selected columns and shifts width, merge and formula owners with exact history (header: %s)",async header=>{
  const session=createWorkbookSession({rows:20,cols:10,formulaFunctionPacks:[aggregates]},error=>{throw error;});
  try {
    expect(await session.execute({kind:"cells.write",sheetId,writes:[{row:0,col:1,input:"4"},{row:0,col:2,input:"5"},{row:1,col:2,input:"=SUM(B1:C1)"}]})).toMatchObject({status:"committed"});
    expect(await session.execute({kind:"sheet.setDimensions",sheetId,axis:"column",writes:[{index:1,size:160}]})).toMatchObject({status:"committed"});
    expect(await session.execute({kind:"cells.merge",sheetId,range:{start:{row:0,col:1},end:{row:0,col:2}},mode:"all",coveredContent:"discard"})).toMatchObject({status:"committed"});
    if (header) await session.selectHeader(sheetId,{kind:"column",index:1});
    else session.select(sheetId,{activeCell:{row:0,col:1},ranges:[{start:{row:0,col:1},end:{row:19,col:1}}]});
    const count=header?2:1;
    expect(session.snapshot().selection.ranges).toEqual([{...(header ? {whole:"columns" as const} : {}),start:{row:0,col:1},end:{row:19,col:count}}]);
    await history(session,{kind:"session.spliceSelection",axis:"column",operation:"insertBefore"});
    const snapshot=session.snapshot(), sheet=snapshot.workbook.sheet(sheetId);
    expect(sheet.columnWidths[1]).toBeUndefined(); expect(sheet.columnWidths[1+count]).toBe(160);
    expect(snapshot.workbook.document().sheets[sheetId].merges[`0,${1+count}`]).toEqual({start:{row:0,col:1+count},end:{row:0,col:2+count}});
    expect(snapshot.workbook.cell(sheetId,{row:1,col:2+count})?.input).toBe(header?"=SUM(D1:E1)":"=SUM(C1:D1)");
    expect(snapshot.selection.ranges).toEqual([{...(header ? {whole:"columns" as const} : {}),start:{row:0,col:1},end:{row:19,col:count}}]);
  } finally {session.dispose();}
});
it("deletes the active column and shrinks same-sheet ranges while retaining selection and exact history",async()=>{
  const session=createWorkbookSession({rows:20,cols:10,formulaFunctionPacks:[aggregates]},error=>{throw error;});
  try {
    expect(await session.pasteText("1\t2\t3\t=SUM(B1:C1)")).toMatchObject({status:"committed"});
    session.goTo("B1");
    await history(session,{kind:"session.spliceSelection",axis:"column",operation:"delete"});
    const snapshot=session.snapshot();
    expect(snapshot.workbook.cell(sheetId,{row:0,col:1})?.input).toBe("3");
    expect(snapshot.workbook.cell(sheetId,{row:0,col:2})).toMatchObject({input:"=SUM(B1:B1)",value:{kind:"number",value:3}});
    expect(snapshot.selection.activeCell).toEqual({row:0,col:1});
  } finally {session.dispose();}
});

import {expect,it,vi} from "vitest";
vi.mock("@msheet/workbook",()=>{throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession",()=>{throw Error("Use current session");});
import {createWorkbookSession} from "../runtime";
it("creates the original named-header table with atomic outline dismissal and exact history",async()=>{
 const s=createWorkbookSession({},error=>{throw error;});try{
  await s.pasteText("Name\tAmount\nNorth\t42");s.copySelection();const before=s.snapshot(),observed:boolean[]=[];
  const off=s.subscribe(snapshot=>{if(snapshot.workbook!==before.workbook)observed.push(snapshot.clipboardOverlayVisible);});
  expect(await s.createTableFromReference("A1:B2",true)).toEqual({ok:true});off();const after=s.snapshot();
  expect(Object.values(after.workbook.tables)).toHaveLength(1);expect(Object.values(after.workbook.tables)[0]).toMatchObject({hasHeaders:true,range:{start:{row:0,col:0},end:{row:1,col:1}}});
  expect(observed).toEqual([false]);expect(after.clipboard).toBe(before.clipboard);expect(after.history.undoDepth).toBe(before.history.undoDepth+1);
  await s.undo();expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());expect(s.snapshot().selection).toEqual(before.selection);
  await s.redo();expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());expect(s.snapshot().selection).toEqual(after.selection);
  s.copySelection();const invalid=s.snapshot();expect(await s.createTableFromReference("",true)).toEqual({ok:false,code:"empty"});expect(await s.createTableFromReference("A1:B2","yes" as never)).toMatchObject({ok:false});
  expect(s.snapshot().workbook).toBe(invalid.workbook);expect(s.snapshot().history).toEqual(invalid.history);expect(s.snapshot().clipboardOverlayVisible).toBe(true);
 }finally{s.dispose();}
});
it("keeps a newer copy while table creation is pending",async()=>{
 const s=createWorkbookSession({},error=>{throw error;});try{
  s.copySelection();const pending=s.createTableFromReference("A1:B2",true);s.copySelection();const copy=s.snapshot().clipboard;
  expect(await pending).toEqual({ok:true});expect(s.snapshot().clipboard).toBe(copy);expect(s.snapshot().clipboardOverlayVisible).toBe(true);
 }finally{s.dispose();}
});
it("keeps copies created by table-creation commit subscribers",async()=>{
 const s=createWorkbookSession({},error=>{throw error;});try{
  s.copySelection();const before=s.snapshot();let copied=false;const off=s.subscribe(snapshot=>{if(!copied&&snapshot.workbook!==before.workbook){copied=true;s.copySelection();}});
  expect(await s.createTableFromReference("A1:B2",true)).toEqual({ok:true});off();expect(copied).toBe(true);expect(s.snapshot().clipboardOverlayVisible).toBe(true);
 }finally{s.dispose();}
});

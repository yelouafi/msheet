import {expect,it,vi} from "vitest";
vi.mock("@msheet/workbook",()=>{throw Error("Use current workbook");});
import {createWorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "../workbook-interaction";
const sheetId="sheet-1",range={start:{row:1,col:0},end:{row:3,col:2}};
it.each(["commit","add","formula"] as const)("handles table selection during %s",async mode=>{
 const s=createWorkbookSession({rows:20,cols:10},error=>{throw error;});const c=new WorkbookInteractionController(s,error=>{throw error;});
 try{
  if(mode!=="add")await c.dispatch({kind:"beginEdit",input:mode==="commit"?"42":"=SUM("});
  const before=s.snapshot();await c.dispatch({kind:"selectTable",sheetId,data:range,full:range,add:mode==="add"});
  if(mode==="formula"){expect(s.snapshot()).toBe(before);return;}
  expect(s.snapshot().selection).toEqual({activeCell:range.start,ranges:mode==="add"?[{start:{row:0,col:0},end:{row:0,col:0}},range]:[range]});
  if(mode==="add"){expect(s.snapshot().workbook).toBe(before.workbook);expect(s.snapshot().history).toEqual(before.history);return;}
  expect(s.snapshot().editing).toBeNull();expect(s.snapshot().workbook.cell(sheetId,{row:0,col:0})?.value).toEqual({kind:"number",value:42});
  const after=s.snapshot();expect(after.history.undoDepth).toBe(before.history.undoDepth+1);
  await s.undo();expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());expect(s.snapshot().selection).toEqual(before.selection);
  await s.redo();expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());expect(s.snapshot().selection).toEqual(after.selection);
 }finally{c.dispose();s.dispose();}
});

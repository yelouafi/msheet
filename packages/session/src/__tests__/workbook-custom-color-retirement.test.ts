import {expect,it,vi} from "vitest";
vi.mock("@msheet/workbook",()=>{throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession",()=>{throw Error("Use current session");});
import {createWorkbookSession} from "../runtime";
it("normalizes a custom color, dismisses the submitted copy and restores exact history",async()=>{
 const s=createWorkbookSession({},error=>{throw error;});try{
  s.copySelection();const before=s.snapshot();const observed:boolean[]=[];const off=s.subscribe(snapshot=>{if(snapshot.workbook!==before.workbook)observed.push(snapshot.clipboardOverlayVisible);});
  expect(await s.execute({kind:"workbook.rememberColor",color:"#ABCDEF"})).toMatchObject({status:"committed"});off();const after=s.snapshot();
  expect(after.workbook.customColors).toEqual(["#abcdef"]);expect(observed).toEqual([false]);expect(after.clipboard).toBe(before.clipboard);expect(after.history.undoDepth).toBe(before.history.undoDepth+1);
  await s.undo();expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());await s.redo();expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
 }finally{s.dispose();}
});
it("preserves copies on invalid colors and unchanged palette entries",async()=>{
 const s=createWorkbookSession({},error=>{throw error;});try{
  await s.execute({kind:"workbook.rememberColor",color:"#abcdef"});s.copySelection();const before=s.snapshot();
  expect(await s.execute({kind:"workbook.rememberColor",color:123} as never)).toMatchObject({status:"rejected"});
  expect(s.snapshot().workbook).toBe(before.workbook);expect(s.snapshot().clipboardOverlayVisible).toBe(true);
  expect(await s.execute({kind:"workbook.rememberColor",color:"#ABCDEF"})).toMatchObject({status:"unchanged"});
  expect(s.snapshot().workbook).toBe(before.workbook);expect(s.snapshot().history).toEqual(before.history);expect(s.snapshot().clipboardOverlayVisible).toBe(true);
 }finally{s.dispose();}
});
it("preserves newer copies made while remembering a color or by its commit subscriber",async()=>{
 const s=createWorkbookSession({},error=>{throw error;});try{
  s.copySelection();const pending=s.execute({kind:"workbook.rememberColor",color:"#abcdef"});s.copySelection();const newer=s.snapshot().clipboard;
  expect(await pending).toMatchObject({status:"committed"});expect(s.snapshot().clipboard).toBe(newer);expect(s.snapshot().clipboardOverlayVisible).toBe(true);
  let copied=false;const before=s.snapshot();const off=s.subscribe(snapshot=>{if(!copied&&snapshot.workbook!==before.workbook){copied=true;s.copySelection();}});
  await s.execute({kind:"workbook.rememberColor",color:"#112233"});off();expect(copied).toBe(true);expect(s.snapshot().clipboardOverlayVisible).toBe(true);
 }finally{s.dispose();}
});

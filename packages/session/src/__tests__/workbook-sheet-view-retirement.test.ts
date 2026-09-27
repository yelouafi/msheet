import {expect,it,vi} from "vitest";
vi.mock("@msheet/workbook",()=>{throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession",()=>{throw Error("Use current session");});
import {createWorkbookSession,createWorkbookPrintSettingsCommand,getWorkbookPrintSettings,getWorkbookToolbarSheetViewReadModel} from "../runtime";

it.each(["freeze","gridlines"] as const)("publishes %s with the old outline dismissed and exact history",async kind=>{
 const s=createWorkbookSession({rows:20,cols:10},error=>{throw error;});try{
  await s.execute(createWorkbookPrintSettingsCommand(s.snapshot(),{kind:"setActiveSheetPrintSettings",settings:{printGridlines:true}}));
  s.goTo("C4");s.copySelection();const before=s.snapshot(),model=getWorkbookToolbarSheetViewReadModel(before);
  const command=kind==="freeze"?model.freeze.options[0].command:model.gridlines.command;
  expect(JSON.parse(JSON.stringify(command))).toEqual(command);
  const observed:boolean[]=[];const off=s.subscribe(snapshot=>{if(snapshot.workbook!==before.workbook)observed.push(snapshot.clipboardOverlayVisible);});
  expect(await s.execute(command)).toMatchObject({status:"committed"});off();
  const after=s.snapshot();expect(getWorkbookPrintSettings(after).printGridlines).toBe(true);expect(observed).toEqual([false]);expect(after.clipboard).toBe(before.clipboard);
  expect(after.history.undoDepth).toBe(before.history.undoDepth+1);
  expect(after.workbook.sheet("sheet-1")).toMatchObject(kind==="freeze"?{frozenRows:3,frozenColumns:2}:{showGridlines:false});
  await s.undo();expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
  await s.redo();expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
  if(kind==="freeze"){
   expect(await s.execute(getWorkbookToolbarSheetViewReadModel(s.snapshot()).freeze.options[3].command)).toMatchObject({status:"committed"});
   expect(s.snapshot().workbook.sheet("sheet-1")).toMatchObject({frozenRows:0,frozenColumns:0});
  }
 }finally{s.dispose();}
});
it.each(["freeze","gridlines"] as const)("preserves newer copies and rejected %s submissions",async kind=>{
 const s=createWorkbookSession({rows:20,cols:10},error=>{throw error;});try{
  s.copySelection();const before=s.snapshot(),model=getWorkbookToolbarSheetViewReadModel(before);
  const command=kind==="freeze"?model.freeze.options[1].command:model.gridlines.command;
  expect(await s.execute({...command,...(kind==="freeze"?{rows:-1}:{visible:"yes"})} as never)).toMatchObject({status:"rejected"});
  expect(s.snapshot().workbook).toBe(before.workbook);expect(s.snapshot().clipboardOverlayVisible).toBe(true);
  const pending=s.execute(command);s.copySelection();const newer=s.snapshot().clipboard;
  expect(await pending).toMatchObject({status:"committed"});expect(s.snapshot().clipboard).toBe(newer);expect(s.snapshot().clipboardOverlayVisible).toBe(true);
  let copied=false;const current=s.snapshot();const off=s.subscribe(snapshot=>{if(!copied&&snapshot.workbook!==current.workbook){copied=true;s.copySelection();}});
  await s.execute(kind==="freeze"?getWorkbookToolbarSheetViewReadModel(current).freeze.options[3].command:getWorkbookToolbarSheetViewReadModel(current).gridlines.command);off();
  expect(copied).toBe(true);expect(s.snapshot().clipboardOverlayVisible).toBe(true);
 }finally{s.dispose();}
});

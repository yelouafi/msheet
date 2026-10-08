import {expect,it,vi} from "vitest";
vi.mock("@msheet/workbook",()=>{throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession",()=>{throw Error("Use current session");});
import {createWorkbookSession,getWorkbookToolbarFormattingReadModel} from "../runtime";
it("toggles original text styles through descriptors with exact history and outline dismissal",async()=>{
 const s=createWorkbookSession({},error=>{throw error;});try{
  await s.pasteText("text");const initial=getWorkbookToolbarFormattingReadModel(s.snapshot());
  expect(initial.textStyles.map(o=>[o.style,o.active,o.enabled])).toEqual([["bold",false,true],["italic",false,true],["underline",false,true],["strikethrough",false,true]]);
  for(const style of ["bold","italic","underline","strikethrough","bold","strikethrough"]){
   const option=getWorkbookToolbarFormattingReadModel(s.snapshot()).textStyles.find(o=>o.style===style)!;
   s.copySelection();const before=s.snapshot(),observed:boolean[]=[];const off=s.subscribe(snapshot=>{if(snapshot.workbook!==before.workbook)observed.push(snapshot.clipboardOverlayVisible);});
   expect(await s.execute(option.command)).toMatchObject({status:"committed"});off();const after=s.snapshot();
   expect(observed).toEqual([false]);expect(after.clipboard).toBe(before.clipboard);expect(after.history.undoDepth).toBe(before.history.undoDepth+1);
   expect(getWorkbookToolbarFormattingReadModel(after).textStyles.find(o=>o.style===style)!.active).toBe(!option.active);
   await s.undo();expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());await s.redo();expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
  }
  expect(s.snapshot().workbook.cell("sheet-1",{row:0,col:0})?.format).toMatchObject({bold:false,italic:true,underline:true,strikethrough:false});
  expect(initial.textStyles[0].active).toBe(false);
 }finally{s.dispose();}
});
it.each(["relative","explicit"] as const)("preserves newer copies during %s formatting",async mode=>{
 const s=createWorkbookSession({},error=>{throw error;});try{
  s.copySelection();const command=mode==="relative"?getWorkbookToolbarFormattingReadModel(s.snapshot()).textStyles[0].command:{kind:"session.formatSelection" as const,format:{bold:true}};
  const pending=s.execute(command);s.copySelection();const newer=s.snapshot().clipboard;
  expect(await pending).toMatchObject({status:"committed"});expect(s.snapshot().clipboard).toBe(newer);expect(s.snapshot().clipboardOverlayVisible).toBe(true);
 }finally{s.dispose();}
});
it("preserves rejected outlines and copies made by formatting commit subscribers",async()=>{
 const s=createWorkbookSession({},error=>{throw error;});try{
  s.copySelection();const before=s.snapshot();expect(await s.execute({kind:"session.toggleTextStyle",style:"outline"} as never)).toMatchObject({status:"rejected"});expect(s.snapshot().workbook).toBe(before.workbook);expect(s.snapshot().clipboardOverlayVisible).toBe(true);
  let copied=false;const off=s.subscribe(snapshot=>{if(!copied&&snapshot.workbook!==before.workbook){copied=true;s.copySelection();}});
  await s.formatSelection({bold:true});off();expect(copied).toBe(true);expect(s.snapshot().clipboardOverlayVisible).toBe(true);
  s.copySelection();const same=s.snapshot();expect(await s.formatSelection({bold:true})).toMatchObject({status:"unchanged"});expect(s.snapshot().clipboard).toBe(same.clipboard);expect(s.snapshot().clipboardOverlayVisible).toBe(true);
 }finally{s.dispose();}
});
it("dismisses the old outline for explicit formatting",async()=>{
 const s=createWorkbookSession({},error=>{throw error;});try{s.copySelection();const copied=s.snapshot().clipboard;expect(await s.formatSelection({italic:true})).toMatchObject({status:"committed"});expect(s.snapshot().clipboardOverlayVisible).toBe(false);expect(s.snapshot().clipboard).toBe(copied);}finally{s.dispose();}
});

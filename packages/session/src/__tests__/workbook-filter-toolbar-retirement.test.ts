import {expect,it,vi} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
vi.mock("@msheet/workbook",()=>{throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession",()=>{throw Error("Use current session");});
import {createWorkbookSession,getWorkbookToolbarFilterReadModel} from "../runtime";
async function setup(){const s=createWorkbookSession({rows:20,cols:10},error=>{throw error;});await s.pasteText("Name\tAmount\nNorth\t42");s.goTo("A1:B2");return s;}
it("creates and clears the original filter through descriptors with exact history and copy dismissal",async()=>{
 const s=await setup();try{
  const initial=getWorkbookToolbarFilterReadModel(s.snapshot());expect(initial).toMatchObject({canClearFilters:false,canCreateFilter:true,primary:{active:false,enabled:true,state:"createFilter"}});
  for(const active of [true,false]){
   s.copySelection();const before=s.snapshot(),model=getWorkbookToolbarFilterReadModel(before),observed:boolean[]=[];
   const off=s.subscribe(snapshot=>{if(snapshot.workbook!==before.workbook)observed.push(snapshot.clipboardOverlayVisible);});
   expect(await s.execute(model.primary.command!)).toMatchObject({status:"committed"});off();const after=s.snapshot();
   expect(observed).toEqual([false]);expect(after.clipboard).toBe(before.clipboard);expect(after.history.undoDepth).toBe(before.history.undoDepth+1);
   expect(getWorkbookToolbarFilterReadModel(after).primary).toMatchObject({active,enabled:true,state:active?"clearFilter":"createFilter"});
   await s.undo();expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());await s.redo();expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
  }
  s.beginEdit();expect(getWorkbookToolbarFilterReadModel(s.snapshot()).primary).toMatchObject({enabled:false,state:"editingUnavailable"});expect(initial.primary.active).toBe(false);
 }finally{s.dispose();}
});
it.each(["create","clear"] as const)("preserves a newer copy during filter %s",async mode=>{
 const s=await setup();try{
  if(mode==="clear")await s.execute(getWorkbookToolbarFilterReadModel(s.snapshot()).primary.command!);
  s.copySelection();const pending=s.execute(getWorkbookToolbarFilterReadModel(s.snapshot()).primary.command!);s.copySelection();const newer=s.snapshot().clipboard;
  expect(await pending).toMatchObject({status:"committed"});expect(s.snapshot().clipboard).toBe(newer);expect(s.snapshot().clipboardOverlayVisible).toBe(true);
 }finally{s.dispose();}
});
it("preserves copies on protected filter rejection and copies made by commit callbacks",async()=>{
 const s=await setup();try{
  const command=getWorkbookToolbarFilterReadModel(s.snapshot()).primary.command!;
  await s.execute({kind:"sheet.protect",sheetId:"sheet-1",definition:{permissions:DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}});s.copySelection();const before=s.snapshot();
  expect(await s.execute(command)).toMatchObject({status:"rejected",code:"worksheetProtected"});expect(s.snapshot().workbook).toBe(before.workbook);expect(s.snapshot().clipboardOverlayVisible).toBe(true);
  await s.execute({kind:"sheet.unprotect",sheetId:"sheet-1"});const current=s.snapshot();let copied=false;
  const off=s.subscribe(snapshot=>{if(!copied&&snapshot.workbook!==current.workbook){copied=true;s.copySelection();}});
  expect(await s.execute(command)).toMatchObject({status:"committed"});off();expect(copied).toBe(true);expect(s.snapshot().clipboardOverlayVisible).toBe(true);
 }finally{s.dispose();}
});

import {expect,it,vi} from "vitest";
vi.mock("@msheet/workbook",()=>{throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession",()=>{throw Error("Use current session");});
import {createWorkbookSession,getWorkbookToolbarTableReadModel} from "../runtime";
async function setup(){const s=createWorkbookSession({rows:20,cols:10},error=>{throw error;});await s.pasteText("Name\tAmount\nNorth\t42");s.goTo("A1:B2");await s.execute({kind:"table.create",sheetId:"sheet-1",name:"SalesData",start:{row:0,col:0},end:{row:1,col:1}});return s;}
it("dispatches original table style options and conversion with exact history and copy dismissal",async()=>{
 const s=await setup();try{
  const initial=getWorkbookToolbarTableReadModel(s.snapshot()),convert=initial.convertToRangeCommand!;
  expect(initial.activeTable?.id).toBe("table-1");expect(convert).toEqual({kind:"table.convertToRange",tableId:"table-1",hiddenHeaderPolicy:"reveal"});
  expect(initial.styleOptions!.options.map(o=>[o.id,o.checked,o.enabled])).toEqual([["headerRow",true,true],["totalRow",false,true],["bandedRows",true,true],["bandedColumns",false,true],["firstColumn",false,true],["lastColumn",false,true],["filterButton",true,true]]);
  for(const id of ["bandedColumns","totalRow","headerRow","convert"]){
   s.goTo("A2");const read=getWorkbookToolbarTableReadModel(s.snapshot());
   const command=id==="convert"?convert:read.styleOptions!.options.find(o=>o.id===id)!.command;
   s.copySelection();const before=s.snapshot(),observed:boolean[]=[];const off=s.subscribe(snapshot=>{if(snapshot.workbook!==before.workbook)observed.push(snapshot.clipboardOverlayVisible);});
   expect(await s.execute(command)).toMatchObject({status:"committed"});off();const after=s.snapshot();
   expect(observed).toEqual([false]);expect(after.clipboard).toBe(before.clipboard);expect(after.history.undoDepth).toBe(before.history.undoDepth+1);
   if(id==="convert"){expect(after.workbook.tables["table-1"]).toBeUndefined();expect(after.workbook.cell("sheet-1",{row:1,col:0})?.input).toBe("North");}
   else if(id==="totalRow")expect(after.workbook.tables["table-1"].showTotals).toBe(true);
   else expect(after.workbook.tables["table-1"].style).toMatchObject(id==="bandedColumns"?{bandedColumns:true}:{showHeaderRow:false});
   await s.undo();expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());await s.redo();expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
  }
  expect(initial.styleOptions!.options.find(o=>o.id==="bandedColumns")!.checked).toBe(false);
 }finally{s.dispose();}
});
it.each(["bandedColumns","totalRow","convert"])("preserves a newer copy during table %s",async id=>{
 const s=await setup();try{
  const read=getWorkbookToolbarTableReadModel(s.snapshot()),command=id==="convert"?read.convertToRangeCommand!:read.styleOptions!.options.find(o=>o.id===id)!.command;
  s.copySelection();const pending=s.execute(command);s.copySelection();const newer=s.snapshot().clipboard;
  expect(await pending).toMatchObject({status:"committed"});expect(s.snapshot().clipboard).toBe(newer);expect(s.snapshot().clipboardOverlayVisible).toBe(true);
 }finally{s.dispose();}
});
it("preserves rejected outlines and copies made by table commit subscribers",async()=>{
 const s=await setup();try{
  s.copySelection();const before=s.snapshot();
  expect(await s.execute({kind:"table.setStyle",tableId:"table-1",options:{unknown:true}} as never)).toMatchObject({status:"rejected"});expect(s.snapshot().workbook).toBe(before.workbook);expect(s.snapshot().clipboardOverlayVisible).toBe(true);
  let copied=false;const off=s.subscribe(snapshot=>{if(!copied&&snapshot.workbook!==before.workbook){copied=true;s.copySelection();}});
  await s.execute(getWorkbookToolbarTableReadModel(before).styleOptions!.options.find(o=>o.id==="bandedColumns")!.command);off();expect(copied).toBe(true);expect(s.snapshot().clipboardOverlayVisible).toBe(true);
 }finally{s.dispose();}
});

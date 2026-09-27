import {expect,it,vi} from "vitest";
vi.mock("@msheet/workbook",()=>{throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession",()=>{throw Error("Use current session");});
import {createWorkbookSession,getWorkbookTableResizeReadModel,getWorkbookTableTotalReadModel} from "../runtime";
import {FULL_PRESET_FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
async function setup(){const s=createWorkbookSession({formulaFunctionPacks:FULL_PRESET_FORMULA_FUNCTION_PACKS},error=>{throw error;});await s.pasteText("Name\tAmount\nNorth\t42");await s.execute({kind:"table.create",sheetId:"sheet-1",start:{row:0,col:0},end:{row:1,col:1},name:"SalesData"});return s;}
async function commandFor(s:Awaited<ReturnType<typeof setup>>,mode:"resize"|"total"){
 if(mode==="resize")return {...getWorkbookTableResizeReadModel(s.snapshot())!.command,end:{row:2,col:1}};
 const table=Object.values(s.snapshot().workbook.tables)[0];await s.execute({kind:"table.setTotalsVisible",tableId:table.id,visible:true});await s.selectCell("sheet-1",{row:s.snapshot().workbook.tables[table.id].range.end.row,col:1});
 return getWorkbookTableTotalReadModel(s.snapshot())!.options.find(o=>o.id==="sum")!.command;
}
it("resizes the original table and sets its total with atomic outline dismissal and exact history",async()=>{
 const s=await setup();try{
  for(const mode of ["resize","total"] as const){
   const command=await commandFor(s,mode);s.copySelection();const before=s.snapshot(),observed:boolean[]=[];
   const off=s.subscribe(snapshot=>{if(snapshot.workbook!==before.workbook)observed.push(snapshot.clipboardOverlayVisible);});
   expect(await s.execute(command)).toMatchObject({status:"committed"});off();const after=s.snapshot();
   expect(observed).toEqual([false]);expect(after.clipboard).toBe(before.clipboard);expect(after.history.undoDepth).toBe(before.history.undoDepth+1);
   if(mode==="resize")expect(Object.values(after.workbook.tables)[0].range).toEqual({start:{row:0,col:0},end:{row:2,col:1}});
   else {expect(after.workbook.cell("sheet-1",{row:3,col:1})?.input).toBe("=SUBTOTAL(109,SalesData[Amount])");expect(after.workbook.cell("sheet-1",{row:3,col:1})?.value).toEqual({kind:"number",value:42});}
   await s.undo();expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());await s.redo();expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
  }
 }finally{s.dispose();}
});
it.each(["resize","total"] as const)("preserves newer copies while %s is pending and during publication",async mode=>{
 const s=await setup();try{
  const command=await commandFor(s,mode);s.copySelection();const pending=s.execute(command);s.copySelection();const newer=s.snapshot().clipboard;
  expect(await pending).toMatchObject({status:"committed"});expect(s.snapshot().clipboard).toBe(newer);expect(s.snapshot().clipboardOverlayVisible).toBe(true);
  await s.undo();const fresh=await commandFor(s,mode),before=s.snapshot();let copied=false;
  const off=s.subscribe(snapshot=>{if(!copied&&snapshot.workbook!==before.workbook){copied=true;s.copySelection();}});
  expect(await s.execute(fresh)).toMatchObject({status:"committed"});off();expect(copied).toBe(true);expect(s.snapshot().clipboardOverlayVisible).toBe(true);
 }finally{s.dispose();}
});
it("preserves clipboard and document when resizing or totals reject",async()=>{
 const s=await setup();try{
  const resize=await commandFor(s,"resize"),total=await commandFor(s,"total");s.copySelection();const before=s.snapshot();
  if(resize.kind!=="session.resizeTable")throw Error("Expected resize command");
  expect(await s.execute({...resize,end:{row:-1,col:1}})).toMatchObject({status:"rejected"});
  expect(await s.execute({...total,total:{kind:"function",function:"invalid"}} as never)).toMatchObject({status:"rejected"});
  expect(s.snapshot().workbook).toBe(before.workbook);expect(s.snapshot().history).toEqual(before.history);expect(s.snapshot().clipboard).toBe(before.clipboard);expect(s.snapshot().clipboardOverlayVisible).toBe(true);
 }finally{s.dispose();}
});

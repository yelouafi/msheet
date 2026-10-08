import {expect,it,vi} from "vitest";
vi.mock("@msheet/workbook",()=>{throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession",()=>{throw Error("Use current session");});
import {createWorkbookSession} from "../runtime";
async function setup(){const s=createWorkbookSession({},error=>{throw error;});await s.pasteText("Product\tQty\tPrice\nTea\t2\t5\nCoffee\t3\t7\nTea\t2\t9\nMint\t4\t11");await s.execute({kind:"table.create",sheetId:"sheet-1",start:{row:0,col:0},end:{row:4,col:2},name:"SalesData"});return s;}
const commands=(tableId:string)=>[
 {kind:"table.rename" as const,tableId,name:"SalesByProduct"},
 {kind:"table.removeDuplicates" as const,tableId,columnIndexes:[0,1]},
 {kind:"table.sort" as const,tableId,keys:[{kind:"value" as const,col:0,order:"asc" as const}]},
];
it("renames, deduplicates and sorts the original product table with exact history",async()=>{
 const s=await setup();try{
  const id=Object.keys(s.snapshot().workbook.tables)[0];
  for(const command of commands(id)){
   s.copySelection();const before=s.snapshot(),observed:boolean[]=[];const off=s.subscribe(snapshot=>{if(snapshot.workbook!==before.workbook)observed.push(snapshot.clipboardOverlayVisible);});
   expect(await s.execute(command)).toMatchObject({status:"committed"});off();const after=s.snapshot();
   expect(observed).toEqual([false]);expect(after.clipboard).toBe(before.clipboard);expect(after.history.undoDepth).toBe(before.history.undoDepth+1);
   if(command.kind==="table.rename")expect(after.workbook.tables[id].name).toBe("SalesByProduct");
   if(command.kind==="table.removeDuplicates"){expect(after.workbook.tables[id].range.end.row).toBe(3);expect(after.workbook.cell("sheet-1",{row:3,col:0})?.input).toBe("Mint");expect(after.workbook.cell("sheet-1",{row:1,col:2})?.input).toBe("5");}
   if(command.kind==="table.sort")expect([1,2,3].map(row=>after.workbook.cell("sheet-1",{row,col:0})?.input)).toEqual(["Coffee","Mint","Tea"]);
   await s.undo();expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());await s.redo();expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
  }
  s.copySelection();const before=s.snapshot();
  for(const command of [{kind:"table.rename",tableId:id,name:"A1"},{kind:"table.removeDuplicates",tableId:id,columnIndexes:[-1]},{kind:"table.sort",tableId:id,keys:[{kind:"value",col:-1,order:"asc"}]}])expect(await s.execute(command as never)).toMatchObject({status:"rejected"});
  expect(s.snapshot().workbook).toBe(before.workbook);expect(s.snapshot().history).toEqual(before.history);expect(s.snapshot().clipboardOverlayVisible).toBe(true);
 }finally{s.dispose();}
});
it.each([0,1,2])("preserves pending and subscriber copies for table command %s",async index=>{
 const s=await setup();try{
  const command=commands(Object.keys(s.snapshot().workbook.tables)[0])[index];s.copySelection();const pending=s.execute(command);s.copySelection();const newer=s.snapshot().clipboard;
  expect(await pending).toMatchObject({status:"committed"});expect(s.snapshot().clipboard).toBe(newer);expect(s.snapshot().clipboardOverlayVisible).toBe(true);
  await s.undo();const before=s.snapshot();let copied=false;const off=s.subscribe(snapshot=>{if(!copied&&snapshot.workbook!==before.workbook){copied=true;s.copySelection();}});
  expect(await s.execute(command)).toMatchObject({status:"committed"});off();expect(copied).toBe(true);expect(s.snapshot().clipboardOverlayVisible).toBe(true);
 }finally{s.dispose();}
});

import {expect,it,vi} from "vitest";
vi.mock("@msheet/workbook",()=>{throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession",()=>{throw Error("Use current session");});
import {createWorkbookSession} from "../runtime";

it.each([
 {field:"wrapStyle",value:"wrap",clear:false},
 {field:"fontFamily",value:"Georgia, serif",clear:true},
 {field:"fontSize",value:18,clear:true},
] as const)("applies original $field formatting and preserves content through exact history",async({field,value,clear})=>{
 const s=createWorkbookSession({},error=>{throw error;});try{
  await s.pasteText("hello");
  for(const next of clear?[value,null]:[value]){
   s.copySelection();const before=s.snapshot(),observed:boolean[]=[];
   const off=s.subscribe(snapshot=>{if(snapshot.workbook!==before.workbook)observed.push(snapshot.clipboardOverlayVisible);});
   expect(await s.formatSelection({[field]:next})).toMatchObject({status:"committed"});off();const after=s.snapshot();
   const cell=after.workbook.cell("sheet-1",{row:0,col:0});
   expect(cell?.input).toBe("hello");expect(cell?.value).toBe("hello");expect(cell?.format?.[field]).toBe(next??undefined);
   expect(observed).toEqual([false]);expect(after.clipboard).toBe(before.clipboard);expect(after.history.undoDepth).toBe(before.history.undoDepth+1);
   await s.undo();expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
   await s.redo();expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
  }
 }finally{s.dispose();}
});

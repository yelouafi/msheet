import {expect,it,vi} from "vitest";
vi.mock("@msheet/workbook",()=>{throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession",()=>{throw Error("Use current session");});
import {createWorkbookSession,getWorkbookToolbarFormattingReadModel} from "../runtime";

it("derives and dispatches alignment and wrapping descriptors with exact history",async()=>{
 const s=createWorkbookSession({},error=>{throw error;});try{
  const initial=getWorkbookToolbarFormattingReadModel(s.snapshot());
  expect(initial.horizontalAligns).toEqual(["left","center","right"].map(align=>({align,active:false,enabled:true,command:{kind:"session.formatSelection",format:{align}}})));
  expect(initial.verticalAligns).toEqual(["top","middle","bottom"].map(verticalAlign=>({verticalAlign,active:false,enabled:true,command:{kind:"session.formatSelection",format:{verticalAlign}}})));
  expect(initial.wrapStyles).toEqual(["overflow","wrap","clip"].map(wrapStyle=>({wrapStyle,active:wrapStyle==="overflow",enabled:true,command:{kind:"session.formatSelection",format:{wrapStyle}}})));
  const options=[initial.horizontalAligns[1],initial.verticalAligns[2],initial.wrapStyles[1]];
  for(const option of options){
   s.copySelection();const before=s.snapshot();const observed:boolean[]=[];
   const off=s.subscribe(snapshot=>{if(snapshot.workbook!==before.workbook)observed.push(snapshot.clipboardOverlayVisible);});
   expect(await s.execute(option.command)).toMatchObject({status:"committed"});off();const after=s.snapshot();
   expect(observed).toEqual([false]);expect(after.clipboard).toBe(before.clipboard);expect(after.history.undoDepth).toBe(before.history.undoDepth+1);
   expect(after.workbook.cell("sheet-1",{row:0,col:0})?.format).toMatchObject(option.command.format);
   await s.undo();expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
   await s.redo();expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
  }
  const model=getWorkbookToolbarFormattingReadModel(s.snapshot());
  expect(model.activeCellFormat).toMatchObject({align:"center",verticalAlign:"bottom",wrapStyle:"wrap"});
  expect(model.horizontalAligns.filter(o=>o.active).map(o=>o.align)).toEqual(["center"]);
  expect(model.verticalAligns.filter(o=>o.active).map(o=>o.verticalAlign)).toEqual(["bottom"]);
  expect(model.wrapStyles.filter(o=>o.active).map(o=>o.wrapStyle)).toEqual(["wrap"]);
  expect(initial.wrapStyles[0].active).toBe(true);expect(initial.horizontalAligns[1].active).toBe(false);
  s.copySelection();const before=s.snapshot();
  expect(await s.execute({kind:"session.formatSelection",format:{wrapStyle:"balance"}} as never)).toMatchObject({status:"rejected"});
  expect(s.snapshot().workbook).toBe(before.workbook);expect(s.snapshot().history).toEqual(before.history);expect(s.snapshot().clipboardOverlayVisible).toBe(true);
 }finally{s.dispose();}
});

import {expect,it,vi} from "vitest";
vi.mock("@msheet/workbook",()=>{throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession",()=>{throw Error("Use current session");});
import {createWorkbookSession,getWorkbookToolbarMergeReadModel} from "../runtime";
const id="sheet-1",range={start:{row:0,col:0},end:{row:1,col:1}};
it.each(["all","horizontal","vertical"] as const)("merges %s with exact history and preserves anchors",async mode=>{
 const s=createWorkbookSession({rows:20,cols:10},error=>{throw error;});try{
  if(mode==="all")await s.pasteText("keep\tdiscard");
  if(mode==="horizontal")await s.pasteText("top\nbottom");
  s.goTo("A1:B2");const before=s.snapshot(),option=getWorkbookToolbarMergeReadModel(before).options.find(o=>o.mode===mode)!;
  if(mode==="all"){
   expect(option.requiresDiscard).toBe(true);expect(await s.execute(option.command!)).toMatchObject({status:"rejected"});
   expect(s.snapshot().workbook).toBe(before.workbook);
  }
  expect(await s.execute(mode==="all"?option.discardCommand!:option.command!)).toMatchObject({status:"committed"});const after=s.snapshot();
  const merges=after.workbook.sheet(id).merges;
  expect(Object.values(merges)).toEqual(mode==="all"?[range]:mode==="horizontal"?[{start:{row:0,col:0},end:{row:0,col:1}},{start:{row:1,col:0},end:{row:1,col:1}}]:[{start:{row:0,col:0},end:{row:1,col:0}},{start:{row:0,col:1},end:{row:1,col:1}}]);
  expect(after.selection).toEqual(before.selection);expect(after.history.undoDepth).toBe(before.history.undoDepth+1);
  if(mode==="all")expect(after.workbook.cell(id,{row:0,col:1})).toBeUndefined();
  if(mode==="horizontal"){expect(after.workbook.cell(id,{row:0,col:0})?.value).toBe("top");expect(after.workbook.cell(id,{row:1,col:0})?.value).toBe("bottom");}
  await s.undo();expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
  await s.redo();expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
  expect(await s.execute(getWorkbookToolbarMergeReadModel(s.snapshot()).primary.command!)).toMatchObject({status:"committed"});
  expect(s.snapshot().workbook.sheet(id).merges).toEqual({});if(mode==="all")expect(s.snapshot().workbook.cell(id,{row:0,col:0})?.value).toBe("keep");
 }finally{s.dispose();}
});
it("exposes no merge or unmerge command for disjoint selections",async()=>{
 const s=createWorkbookSession({rows:20,cols:10},error=>{throw error;});try{
  await s.execute({kind:"cells.merge",sheetId:id,range:{start:{row:2,col:2},end:{row:2,col:3}},mode:"all",coveredContent:"reject"});
  s.goTo("A1");await s.selectCell(id,{row:2,col:2},false,true);const before=s.snapshot(),read=getWorkbookToolbarMergeReadModel(before);
  expect(read.primary).toMatchObject({enabled:false,command:null});expect(read.options.every(o=>!o.enabled&&o.command===null)).toBe(true);
  expect(s.snapshot()).toBe(before);expect(Object.values(before.workbook.sheet(id).merges)).toHaveLength(1);
 }finally{s.dispose();}
});

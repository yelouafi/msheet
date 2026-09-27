import {expect,it,vi} from "vitest";
import {FORMULA_FUNCTION_PACK as arrays} from "@msheet/formula-pack-array";
vi.mock("@msheet/workbook",()=>{throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession",()=>{throw Error("Use current session");});
import {createWorkbookSession} from "../runtime";
const sheetId="sheet-1";
const create=()=>createWorkbookSession({rows:20,cols:10,formulaFunctionPacks:[arrays]},error=>{throw error;});
it("moves and extends selections without opening an editor or changing history",()=>{
 const s=create();try{
  const before=s.snapshot();s.navigate("right");s.navigate("down");
  expect(s.snapshot().selection.activeCell).toEqual({row:1,col:1});expect(s.snapshot().editing).toBeNull();
  s.navigate("left",true);expect(s.snapshot().selection).toEqual({activeCell:{row:1,col:1},ranges:[{start:{row:1,col:1},end:{row:1,col:0}}]});
  s.goTo("A1");s.navigate("right",true);s.navigate("down",true);
  expect(s.snapshot().selection).toEqual({activeCell:{row:0,col:0},ranges:[{start:{row:0,col:0},end:{row:1,col:1}}]});
  expect(s.snapshot().workbook).toBe(before.workbook);expect(s.snapshot().history).toEqual(before.history);
 }finally{s.dispose();}
});
it("skips hidden columns and anchors whole-row selection to a visible cell",async()=>{
 const s=create();try{
  await s.execute({kind:"sheet.setAxisVisibility",sheetId,axis:"column",writes:[{index:0,hidden:true},{index:1,hidden:true}]});
  const before=s.snapshot();s.goTo("A1");expect(s.snapshot().selection.activeCell).toEqual({row:0,col:0});
  s.navigate("right");expect(s.snapshot().selection.activeCell).toEqual({row:0,col:2});
  s.navigate("right");expect(s.snapshot().selection.activeCell).toEqual({row:0,col:3});
  await s.selectHeader(sheetId,{kind:"row",index:4});expect(s.snapshot().selection.activeCell).toEqual({row:4,col:2});
  expect(s.snapshot().workbook).toBe(before.workbook);expect(s.snapshot().history).toEqual(before.history);
 }finally{s.dispose();}
});
it("navigates through spill children without snapping back to the anchor",async()=>{
 const s=create();try{
  await s.execute({kind:"cells.write",sheetId,writes:[{row:0,col:0,input:"1"},{row:1,col:0,input:"2"},{row:2,col:0,input:"3"},{row:0,col:3,input:"=FILTER(A1:A3,A1:A3>0)"}]});
  expect(s.snapshot().workbook.cell(sheetId,{row:2,col:3})?.value).toEqual({kind:"number",value:3});
  const before=s.snapshot();s.goTo("D2");expect(s.snapshot().selection.activeCell).toEqual({row:1,col:3});
  s.navigate("down");expect(s.snapshot().selection.activeCell).toEqual({row:2,col:3});
  s.navigate("down");expect(s.snapshot().selection.activeCell).toEqual({row:3,col:3});
  expect(s.snapshot().workbook).toBe(before.workbook);expect(s.snapshot().history).toEqual(before.history);
 }finally{s.dispose();}
});
it("crosses merged bounds without entering covered cells",async()=>{
 const s=create();try{
  await s.execute({kind:"cells.merge",sheetId,range:{start:{row:0,col:0},end:{row:1,col:1}},mode:"all",coveredContent:"reject"});
  const before=s.snapshot();s.goTo("A1");s.navigate("right");expect(s.snapshot().selection.activeCell).toEqual({row:0,col:2});
  s.navigate("left");expect(s.snapshot().selection.activeCell).toEqual({row:0,col:0});
  s.navigate("down");expect(s.snapshot().selection.activeCell).toEqual({row:2,col:0});
  expect(s.snapshot().workbook).toBe(before.workbook);expect(s.snapshot().history).toEqual(before.history);
 }finally{s.dispose();}
});
it.each([false,true])("shrinks a merged selection by logical cells (mixed=%s)",async mixed=>{
 const s=create();try{
  if(mixed)await s.execute({kind:"cells.merge",sheetId,range:{start:{row:0,col:0},end:{row:1,col:0}},mode:"all",coveredContent:"reject"});
  await s.execute({kind:"cells.merge",sheetId,range:{start:{row:0,col:1},end:{row:0,col:mixed?2:3}},mode:"all",coveredContent:"reject"});
  const before=s.snapshot();s.goTo("A1");s.navigate("right",true);
  expect(s.snapshot().selection.ranges[0]).toEqual({start:{row:0,col:0},end:{row:mixed?1:0,col:mixed?2:3}});
  s.navigate("left",true);expect(s.snapshot().selection.ranges[0]).toEqual({start:{row:0,col:0},end:{row:mixed?1:0,col:0}});
  expect(s.snapshot().workbook).toBe(before.workbook);expect(s.snapshot().history).toEqual(before.history);
 }finally{s.dispose();}
});
it.each(["row","column","all"] as const)("anchors %s headers past hidden and collapsed axes without narrowing ranges",async kind=>{
 const s=create();try{
  for(const axis of ["row","column"] as const){
   await s.execute({kind:"sheet.setAxisVisibility",sheetId,axis,writes:[{index:0,hidden:true}]});
   await s.execute({kind:"outline.create",sheetId,axis,start:1,end:2,collapsed:true});
  }
  const before=s.snapshot();await s.selectHeader(sheetId,kind==="all"?{kind}:{kind,index:4});
  expect(s.snapshot().selection.activeCell).toEqual(kind==="row"?{row:4,col:3}:kind==="column"?{row:3,col:4}:{row:3,col:3});
  expect(s.snapshot().selectionFocus).toMatchObject(s.snapshot().selection.activeCell);
  expect(s.snapshot().selection.ranges).toEqual([{start:{row:kind==="row"?4:0,col:kind==="column"?4:0},end:{row:kind==="row"?4:19,col:kind==="column"?4:9}}]);
  expect(s.snapshot().workbook).toBe(before.workbook);expect(s.snapshot().history).toEqual(before.history);
 }finally{s.dispose();}
});

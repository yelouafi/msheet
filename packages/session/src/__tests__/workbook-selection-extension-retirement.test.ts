import {expect,it,vi} from "vitest";
vi.mock("@msheet/workbook",()=>{throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession",()=>{throw Error("Use current session");});
import {createWorkbookSession} from "../runtime";
const id="sheet-1",create=()=>createWorkbookSession({rows:20,cols:10},error=>{throw error;});
it("adds a disjoint range and extends only the latest selection",async()=>{
 const s=create();try{
  s.goTo("A1:B1");const before=s.snapshot();await s.selectCell(id,{row:2,col:2},false,true);const added=s.snapshot();
  await s.selectCell(id,{row:3,col:3},true);
  expect(s.snapshot().selection).toEqual({activeCell:{row:2,col:2},ranges:[{start:{row:0,col:0},end:{row:0,col:1}},{start:{row:2,col:2},end:{row:3,col:3}}]});
  expect(added.selection.ranges[1]).toEqual({start:{row:2,col:2},end:{row:2,col:2}});
  expect(s.snapshot().workbook).toBe(before.workbook);expect(s.snapshot().history).toEqual(before.history);
 }finally{s.dispose();}
});
it.each(["row","column"] as const)("extends %s headers while retaining intersecting merged cells",async axis=>{
 const s=create();try{
  await s.execute({kind:"cells.merge",sheetId:id,range:axis==="column"?{start:{row:4,col:1},end:{row:4,col:3}}:{start:{row:1,col:4},end:{row:3,col:4}},mode:"all",coveredContent:"reject"});
  const before=s.snapshot();await s.selectHeader(id,{kind:axis,index:2});
  expect(s.snapshot().selection.activeCell).toEqual(axis==="column"?{row:0,col:2}:{row:2,col:0});
  expect(s.snapshot().selection.ranges).toEqual([axis==="column"?{start:{row:0,col:1},end:{row:19,col:3}}:{start:{row:1,col:0},end:{row:3,col:9}}]);
  await s.selectHeader(id,{kind:axis,index:4},true);
  expect(s.snapshot().selection.ranges).toEqual([axis==="column"?{start:{row:0,col:1},end:{row:19,col:4}}:{start:{row:1,col:0},end:{row:4,col:9}}]);
  expect(s.snapshot().workbook).toBe(before.workbook);expect(s.snapshot().history).toEqual(before.history);
 }finally{s.dispose();}
});

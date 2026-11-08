import {expect,it,vi} from "vitest";
vi.mock("../SpreadsheetSession",()=>{throw Error("Use current session");});
import {createWorkbookSession} from "../runtime";
const id="sheet-1",create=()=>createWorkbookSession({rows:20,cols:10},error=>{throw error;});
it("selects all cells, a column and a row using workbook dimensions",async()=>{
 const s=create();try{
  const before=s.snapshot();await s.selectHeader(id,{kind:"all"});
  expect(s.snapshot().selection).toEqual({activeCell:{row:0,col:0},ranges:[{whole: "sheet" as const, start:{row:0,col:0},end:{row:19,col:9}}]});
  await s.selectHeader(id,{kind:"column",index:2});
  expect(s.snapshot().selection).toEqual({activeCell:{row:0,col:2},ranges:[{whole: "columns" as const, start:{row:0,col:2},end:{row:19,col:2}}]});
  await s.selectHeader(id,{kind:"row",index:3});
  expect(s.snapshot().selection).toEqual({activeCell:{row:3,col:0},ranges:[{whole: "rows" as const, start:{row:3,col:0},end:{row:3,col:9}}]});
  expect(s.snapshot().workbook).toBe(before.workbook);expect(s.snapshot().history).toEqual(before.history);
 }finally{s.dispose();}
});
it("adds a header range and extends only the latest range",async()=>{
 const s=create();try{
  const before=s.snapshot();await s.selectHeader(id,{kind:"column",index:1});await s.selectHeader(id,{kind:"column",index:3},false,true);
  const first={whole: "columns" as const, start:{row:0,col:1},end:{row:19,col:1}};
  expect(s.snapshot().selection).toEqual({activeCell:{row:0,col:3},ranges:[first,{whole: "columns" as const, start:{row:0,col:3},end:{row:19,col:3}}]});
  const added=s.snapshot();await s.selectHeader(id,{kind:"column",index:4},true);
  expect(s.snapshot().selection).toEqual({activeCell:{row:0,col:3},ranges:[first,{whole: "columns" as const, start:{row:0,col:3},end:{row:19,col:4}}]});
  expect(added.selection.ranges[1].end.col).toBe(3);
  expect(s.snapshot().workbook).toBe(before.workbook);expect(s.snapshot().history).toEqual(before.history);
 }finally{s.dispose();}
});
it("extends column and row headers from their original anchors",async()=>{
 const s=create();try{
  const before=s.snapshot();await s.selectHeader(id,{kind:"column",index:1});await s.selectHeader(id,{kind:"column",index:3},true);
  expect(s.snapshot().selection).toEqual({activeCell:{row:0,col:1},ranges:[{whole: "columns" as const, start:{row:0,col:1},end:{row:19,col:3}}]});
  await s.selectHeader(id,{kind:"row",index:2});await s.selectHeader(id,{kind:"row",index:4},true);
  expect(s.snapshot().selection).toEqual({activeCell:{row:2,col:0},ranges:[{whole: "rows" as const, start:{row:2,col:0},end:{row:4,col:9}}]});
  expect(s.snapshot().workbook).toBe(before.workbook);expect(s.snapshot().history).toEqual(before.history);
 }finally{s.dispose();}
});

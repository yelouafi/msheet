import {expect,it,vi} from "vitest";
vi.mock("@msheet/workbook",()=>{throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession",()=>{throw Error("Use current session");});
import {createWorkbookSession} from "../runtime";
const sheetId="sheet-1";
it.each([false,true])("restores committed cell text and formula dependents through history (formula=%s)",async formula=>{
 const s=createWorkbookSession({rows:20,cols:10},error=>{throw error;});try{
  if(formula)await s.execute({kind:"cells.write",sheetId,writes:[{row:0,col:0,input:"2"},{row:0,col:1,input:"=A1*3"}]});
  const before=s.snapshot();s.beginEdit(formula?"5":"hello");expect(await s.commitEdit()).toMatchObject({status:"committed"});
  const after=s.snapshot();expect(after.workbook.cell(sheetId,{row:0,col:0})?.value).toEqual(formula?{kind:"number",value:5}:"hello");
  if(formula)expect(after.workbook.cell(sheetId,{row:0,col:1})?.value).toEqual({kind:"number",value:15});
  expect(after.history.undoDepth).toBe(before.history.undoDepth+1);
  await s.undo();expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
  if(formula){expect(s.snapshot().workbook.cell(sheetId,{row:0,col:0})?.value).toEqual({kind:"number",value:2});expect(s.snapshot().workbook.cell(sheetId,{row:0,col:1})?.value).toEqual({kind:"number",value:6});}
  await s.redo();expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
  if(formula)expect(s.snapshot().workbook.cell(sheetId,{row:0,col:1})?.value).toEqual({kind:"number",value:15});
 }finally{s.dispose();}
});
it("selects and edits the merge anchor after activating a covered cell",async()=>{
 const s=createWorkbookSession({rows:20,cols:10},error=>{throw error;});try{
  await s.execute({kind:"cells.write",sheetId,writes:[{row:0,col:0,input:"merge"}]});
  expect(await s.execute({kind:"cells.merge",sheetId,range:{start:{row:0,col:0},end:{row:1,col:1}},mode:"all",coveredContent:"reject"})).toMatchObject({status:"committed"});
  const before=s.snapshot();await s.selectCell(sheetId,{row:0,col:1});
  expect(s.snapshot().selection).toEqual({activeCell:{row:0,col:0},ranges:[{start:{row:0,col:0},end:{row:1,col:1}}]});
  s.beginEdit();expect(s.snapshot().editing).toMatchObject({cell:{row:0,col:0},input:"merge"});
  expect(s.snapshot().workbook).toBe(before.workbook);expect(s.snapshot().history).toEqual(before.history);
 }finally{s.dispose();}
});

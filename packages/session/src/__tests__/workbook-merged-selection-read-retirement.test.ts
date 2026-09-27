import {expect,it,vi} from "vitest";
import {getSelectionBounds} from "@msheet/core/selection";
vi.mock("@msheet/workbook",()=>{throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession",()=>{throw Error("Use current session");});
import {createWorkbookSession,getWorkbookToolbarMergeReadModel,getWorkbookToolbarBordersReadModel} from "../runtime";
it("exposes merge-aware selection and border state through current read models",async()=>{
 const s=createWorkbookSession({rows:20,cols:10},error=>{throw error;});try{
  await s.execute({kind:"cells.write",sheetId:"sheet-1",writes:[{row:0,col:0,input:"merge"}]});
  await s.execute({kind:"cells.merge",sheetId:"sheet-1",range:{start:{row:0,col:0},end:{row:1,col:1}},mode:"all",coveredContent:"reject"});
  await s.selectCell("sheet-1",{row:0,col:1});const before=s.snapshot();
  expect(getSelectionBounds(before.selection)).toEqual({topLeft:{row:0,col:0},bottomRight:{row:1,col:1}});
  expect(before.selection.ranges).toEqual([{start:{row:0,col:0},end:{row:1,col:1}}]);
  const merge=getWorkbookToolbarMergeReadModel(before);expect(merge.hasMerge).toBe(true);
  expect(merge.options.find(option=>option.mode==="all")?.enabled).toBe(false);
  expect(merge.primary).toMatchObject({active:true,enabled:true,command:{kind:"cells.unmerge"}});
  const borders=getWorkbookToolbarBordersReadModel(before);expect(borders.hasSelectionBorders).toBe(false);
  expect(await s.execute(borders.presets.find(preset=>preset.preset==="outer")!.command)).toMatchObject({status:"committed"});
  const after=s.snapshot();expect(getWorkbookToolbarBordersReadModel(after).hasSelectionBorders).toBe(true);
  expect(getWorkbookToolbarBordersReadModel(before)).toEqual(borders);expect(getWorkbookToolbarMergeReadModel(before)).toEqual(merge);
  await s.undo();expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
  await s.redo();expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
 }finally{s.dispose();}
});

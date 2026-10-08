import {expect,it,vi} from "vitest";
import {FULL_PRESET_FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
vi.mock("@msheet/workbook",()=>{throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession",()=>{throw Error("Use current session");});
import {createWorkbookSession,getWorkbookTableTotalReadModel} from "../runtime";
it("tabs through calculated table data and grows before totals with exact history",async()=>{
 const s=createWorkbookSession({rows:20,cols:10,formulaFunctionPacks:FULL_PRESET_FORMULA_FUNCTION_PACKS},error=>{throw error;});try{
  await s.pasteText("Product\tQty\tPrice\tAmount\nTea\t2\t5\t\nCoffee\t3\t7\t");
  await s.execute({kind:"table.create",sheetId:"sheet-1",name:"SalesData",start:{row:0,col:0},end:{row:2,col:3}});
  s.goTo("D2");s.beginEdit("=[@Qty]*[@Price]");await s.commitEdit();
  await s.execute({kind:"table.setTotalsVisible",tableId:"table-1",visible:true});s.goTo("D4");
  await s.execute(getWorkbookTableTotalReadModel(s.snapshot())!.options.find(o=>o.id==="sum")!.command);
  s.goTo("A2");await s.tab();expect(s.snapshot().selection.activeCell).toEqual({row:1,col:1});
  s.goTo("D2");await s.tab();expect(s.snapshot().selection.activeCell).toEqual({row:2,col:0});
  await s.tab(true);expect(s.snapshot().selection.activeCell).toEqual({row:1,col:3});
  s.goTo("D3");const before=s.snapshot();expect(await s.tab()).toMatchObject({status:"committed"});const after=s.snapshot();
  expect(after.workbook.tables["table-1"].range).toEqual({start:{row:0,col:0},end:{row:4,col:3}});
  expect(after.selection).toEqual({activeCell:{row:3,col:0},ranges:[{start:{row:3,col:0},end:{row:3,col:0}}]});
  expect(after.workbook.cell("sheet-1",{row:3,col:3})?.input).toBe("=[@Qty]*[@Price]");
  expect(after.workbook.cell("sheet-1",{row:4,col:0})?.input).toBe("Total");
  expect(after.workbook.cell("sheet-1",{row:4,col:3})?.input).toBe("=SUBTOTAL(109,SalesData[Amount])");
  expect(after.workbook.cell("sheet-1",{row:4,col:3})?.value).toEqual({kind:"number",value:31});
  expect(after.history.undoDepth).toBe(before.history.undoDepth+1);
  await s.undo();expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());expect(s.snapshot().selection).toEqual(before.selection);
  await s.redo();expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());expect(s.snapshot().selection).toEqual(after.selection);
 }finally{s.dispose();}
});
it("tabs forward and backward outside a table without history",async()=>{
 const s=createWorkbookSession({rows:20,cols:10},error=>{throw error;});try{
  const before=s.snapshot();await s.tab();expect(s.snapshot().selection.activeCell).toEqual({row:0,col:1});await s.tab(true);
  expect(s.snapshot().selection).toEqual(before.selection);expect(s.snapshot().editing).toBeNull();expect(s.snapshot().workbook).toBe(before.workbook);expect(s.snapshot().history).toEqual(before.history);
 }finally{s.dispose();}
});

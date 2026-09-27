import {expect,it,vi} from "vitest";
import {getCellBorderStyle} from "@msheet/core/borders";
vi.mock("@msheet/workbook",()=>{throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession",()=>{throw Error("Use current session");});
import {createWorkbookSession} from "../runtime";
import {RANGE_MUTATION_CASE_SEEDS,ReplayableRangeMutationCase} from "./helpers/range-mutation-metamorphic";
const sheetId="sheet-1";
it.each(RANGE_MUTATION_CASE_SEEDS.slice(0,4))("clears hidden and filtered rows with exact history for seed %s",async seed=>{
 const s=createWorkbookSession({rows:24,cols:12},error=>{throw error;});try{
  const all=new ReplayableRangeMutationCase(seed).boolean();
  expect(await s.pasteText("Status\nOpen\nClosed\nOpen\nClosed")).toMatchObject({status:"committed"});
  s.goTo("A2:A5");await s.formatSelection({bgColor:"#dcfce7",bold:true});
  await s.execute({kind:"cells.borders",sheetId,writes:[{row:2,col:0,side:"left",style:{color:"#16a34a",lineStyle:"solid",width:2}}]});
  await s.execute({kind:"sheet.setAxisVisibility",sheetId,axis:"row",writes:[{index:2,hidden:true}]});
  expect(await s.execute({kind:"filter.set",target:{kind:"range",sheetId},range:{start:{row:0,col:0},end:{row:4,col:0}},criteria:{0:{type:"equals",value:"Open"}}})).toMatchObject({status:"committed"});
  expect(s.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({2:true,4:true});s.clearHistory();const before=s.snapshot();
  expect(await s.clearSelection(all?"all":"content")).toMatchObject({status:"committed"});const after=s.snapshot(),sheet=after.workbook.sheet(sheetId);
  expect(Array.from({length:4},(_,i)=>after.workbook.cell(sheetId,{row:i+1,col:0})?.input??"")).toEqual(["","","",""]);
  expect(sheet.hiddenRows).toEqual({2:true});expect(sheet.filteredRows).toEqual({1:true,2:true,3:true,4:true});
  expect(after.workbook.cell(sheetId,{row:0,col:0})?.input).toBe("Status");
  if(all){expect(after.workbook.cell(sheetId,{row:1,col:0})?.format).toBeUndefined();expect(getCellBorderStyle(sheet.borderEdges,2,0,"left")).toBeUndefined();}
  else{expect(after.workbook.cell(sheetId,{row:1,col:0})?.format).toMatchObject({bgColor:"#dcfce7",bold:true});expect(getCellBorderStyle(sheet.borderEdges,2,0,"left")).toMatchObject({color:"#16a34a",width:2});}
  expect(after.history.undoDepth).toBe(1);expect(after.history.redoDepth).toBe(0);
  await s.undo();expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());expect(s.snapshot().selection).toEqual(before.selection);
  await s.redo();expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());expect(s.snapshot().selection).toEqual(after.selection);
 }finally{s.dispose();}
});
it("rejects clearing PivotTable output without changing history, selection or copied data",async()=>{
 const s=createWorkbookSession({rows:24,cols:12},error=>{throw error;});try{
  await s.pasteText("Region\tSales\nNorth\t10\nSouth\t20");const sourceId="range-mutation-pivot-source",field1=`${sourceId}:field:1`,field2=`${sourceId}:field:2`;
  expect(await s.execute({kind:"pivot.create",name:"Report",sheetId,anchor:{row:7,col:0},source:{kind:"range",sheetId,range:{start:{row:0,col:0},end:{row:2,col:1}},fieldIds:[field1,field2]},definition:{rowFieldIds:[field1],columnFieldIds:[],filters:[],measures:[{id:"range-mutation-sales-sum",sourceFieldId:field2,caption:"Sum of Sales",summarizeBy:"sum"}]}})).toMatchObject({status:"committed"});
  s.goTo("F1");await s.pasteText("paste source");expect(s.copySelection()).toMatchObject({status:"copied"});s.goTo("A9");const before=s.snapshot();
  expect(await s.clearSelection("all")).toMatchObject({status:"rejected",code:"pivotResultCell"});
  const after=s.snapshot();expect(after.workbook).toBe(before.workbook);expect(after.history).toEqual(before.history);expect(after.selection).toEqual(before.selection);expect(after.clipboard).toBe(before.clipboard);expect(after.clipboardOverlayVisible).toBe(true);
 }finally{s.dispose();}
});
it("clears a calculated-column override and shifts it through row insertion with exact history",async()=>{
 const s=createWorkbookSession({rows:20,cols:10},error=>{throw error;});try{
  await s.pasteText("Product\tQty\tPrice\tAmount\nTea\t2\t5\t\nCoffee\t3\t7\t");await s.execute({kind:"table.create",sheetId,name:"SalesData",start:{row:0,col:0},end:{row:2,col:3}});
  s.goTo("D2");const original=s.snapshot();s.beginEdit("=[@Qty]*[@Price]");expect(await s.commitEdit()).toMatchObject({status:"committed"});const calculated=s.snapshot();
  expect(calculated.workbook.tables["table-1"].columns[3].calculatedFormula).toBe("=[@Qty]*[@Price]");
  for(const [row,value] of [[1,10],[2,21]])expect(calculated.workbook.cell(sheetId,{row,col:3})).toMatchObject({input:"=[@Qty]*[@Price]",value:{kind:"number",value}});
  await s.undo();expect(s.snapshot().workbook.document()).toEqual(original.workbook.document());await s.redo();expect(s.snapshot().workbook.document()).toEqual(calculated.workbook.document());
  s.goTo("D3");expect(await s.clearSelection("content")).toMatchObject({status:"committed"});const cleared=s.snapshot();
  expect(cleared.workbook.tables["table-1"].columns[3].calculatedFormulaOverrides).toEqual({2:true});expect(cleared.workbook.cell(sheetId,{row:2,col:3})?.input??"").toBe("");
  await s.undo();expect(s.snapshot().workbook.document()).toEqual(calculated.workbook.document());await s.redo();expect(s.snapshot().workbook.document()).toEqual(cleared.workbook.document());
  expect(await s.execute({kind:"table.spliceRows",tableId:"table-1",operation:"insert",index:1,count:1})).toMatchObject({status:"committed"});
  s.goTo("B3:C3");await s.pasteText("4\t6");
  expect(s.snapshot().workbook.cell(sheetId,{row:2,col:3})).toMatchObject({input:"=[@Qty]*[@Price]",value:{kind:"number",value:24}});
  expect(s.snapshot().workbook.cell(sheetId,{row:3,col:3})?.input??"").toBe("");expect(s.snapshot().workbook.tables["table-1"].columns[3].calculatedFormulaOverrides).toEqual({3:true});
 }finally{s.dispose();}
});

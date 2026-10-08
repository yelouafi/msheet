import {afterEach, expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Must use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Must use current session");});
import {createWorkbookSession, createWorkbookChartEditor, getWorkbookPivotChartInsertionReadModel, getWorkbookPivotChartFieldsReadModel, type WorkbookSession} from "../runtime";
const sessions: WorkbookSession[] = [];
afterEach(() => sessions.splice(0).forEach(session => session.dispose()));
const source = "sheet-1", report = "sheet-2", pivotId = "pivot-1", objectId = "object-1";
async function fixture() {
  const session = createWorkbookSession({rows:30,cols:14},error=>{throw error;}); sessions.push(session);
  expect(await session.pasteText("Region\tProduct\tSales\nEast\tApples\t10\nEast\tPears\t20\nWest\tApples\t5")).toMatchObject({status:"committed"});
  expect(await session.createSheet("Report")).toMatchObject({status:"committed"});
  expect(await session.execute({kind:"pivot.create",sheetId:report,name:"PivotTable1",anchor:{row:2,col:0},
    source:{kind:"range",sheetId:source,range:{start:{row:0,col:0},end:{row:3,col:2}},fieldIds:["region","product","sales"],refreshPolicy:"manual"},
    definition:{rowFieldIds:["region"],columnFieldIds:["product"],filters:[],measures:[{id:"sales-sum",caption:"Sum of Sales",sourceFieldId:"sales",summarizeBy:"sum"}]},
  })).toMatchObject({status:"committed"});
  session.goTo("A3");
  return session;
}
async function insert(session: WorkbookSession) {
  const read=getWorkbookPivotChartInsertionReadModel(session.snapshot(),pivotId);
  expect(read.enabled).toBe(true); if(!read.enabled) throw Error("Expected insertion");
  expect(read.definition.chart).toMatchObject({title:"PivotTable1",pivotChart:true,source:{kind:"pivotTableResult",pivotTableId:pivotId}});
  expect(await session.execute({kind:"session.insertChart",expectedRevision:read.expectedRevision,definition:{...read.definition,anchor:{cell:{row:2,col:5},offsetX:0,offsetY:0,width:420,height:260}}})).toMatchObject({status:"committed"});
}
async function filter(session: WorkbookSession, item: string, removeColumn=false) {
  const definition=session.snapshot().workbook.document().pivotTables[pivotId].definition;
  expect(await session.execute({kind:"pivot.setDefinitions",updates:[{pivotId,definition:{...definition,columnFieldIds:removeColumn?[]:definition.columnFieldIds,
    filters:[{fieldId:"product",id:"product-filter",items:[item],kind:"items",mode:"include"}]}}]})).toMatchObject({status:"committed"});
}
it("inserts with exact history, synchronizes field buttons and opens the owning report",async()=>{
  const session=await fixture(), before=session.snapshot(); await insert(session); const inserted=session.snapshot();
  expect(inserted.history.undoDepth).toBe(before.history.undoDepth+1);
  expect(getWorkbookPivotChartFieldsReadModel(inserted,objectId)).toMatchObject({pivotTableName:"PivotTable1",fields:[{area:"axis",label:"Region"},{area:"legend",label:"Product"},{area:"values",label:"Sum of Sales"}]});
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  await session.redo(); expect(session.snapshot().workbook.document()).toEqual(inserted.workbook.document());
  await filter(session,"Apples",true);
  const fields=getWorkbookPivotChartFieldsReadModel(session.snapshot(),objectId)!;
  expect(fields.fields).toMatchObject([{area:"filters",isFiltered:true,label:"Product"},{area:"axis",isFiltered:false,label:"Region"},{area:"values",isFiltered:false,label:"Sum of Sales"}]);
  const data=session.snapshot().workbook.chartData(objectId)!;
  expect(data.categories.map(category=>category.text)).toEqual(["East","West"]);
  expect(data.series.map(series=>series.points.map(point=>point.y.numericValue))).toEqual([[10,5]]);
  session.selectSheetObject(objectId);
  const command=getWorkbookPivotChartFieldsReadModel(session.snapshot(),objectId)!.fields.find(field=>field.area==="axis")!.command!;
  await session.execute(command);
  expect(session.snapshot()).toMatchObject({activeSheetId:report,selectedSheetObjectId:null,selection:{activeCell:{row:2,col:0}}});
});
it("rejects source/series mutation while allowing presentation edits",async()=>{
  const session=await fixture(); await insert(session); const editor=createWorkbookChartEditor(session,objectId);
  try {
    const before=session.snapshot(), reference={sheetId:report,range:{start:{row:0,col:0},end:{row:1,col:0}}};
    await expect(editor.commands.updateSource(objectId,undefined)).rejects.toThrow("PivotChart");
    await expect(editor.commands.setCategorySource(objectId,reference)).rejects.toThrow("PivotChart");
    expect(await editor.commands.moveSeries(objectId,0,1)).toBe(false);
    expect(await editor.commands.setSeriesRange(objectId,0,"values",reference)).toBe(false);
    expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toEqual(before.history);
    expect(await editor.commands.setTitle(objectId,"Updated PivotChart")).toBe(true);
    expect(session.snapshot().workbook.object(objectId)?.chart).toMatchObject({title:"Updated PivotChart",source:{kind:"pivotTableResult",pivotTableId:pivotId}});
  } finally {editor.dispose();}
});
it("edits a filtered surviving series by semantic identity with exact undo/redo",async()=>{
  const session=await fixture(); await insert(session); const editor=createWorkbookChartEditor(session,objectId);
  try {
    const initial=session.snapshot().workbook.chartData(objectId)!, apple=initial.series.find(series=>series.name==="Apples")!, pear=initial.series.find(series=>series.name==="Pears")!;
    expect(apple.semanticKey).toBeTruthy(); expect(pear.semanticKey).toBeTruthy();
    expect(await editor.commands.setSeriesColor(objectId,0,"#111111")).toBe(true);
    expect(await editor.commands.setSeriesColor(objectId,1,"#222222")).toBe(true);
    expect(session.snapshot().workbook.object(objectId)?.chart?.series).toMatchObject([{color:"#111111",semanticKey:apple.semanticKey},{color:"#222222",semanticKey:pear.semanticKey}]);
    await filter(session,"Pears");
    expect(session.snapshot().workbook.chartData(objectId)?.series).toMatchObject([{color:"#222222",semanticKey:pear.semanticKey}]);
    expect(editor.read()?.series).toMatchObject([{color:"#222222",semanticKey:pear.semanticKey}]);
    const before=session.snapshot();
    expect(await editor.commands.setSeriesName(objectId,0,{kind:"text",text:"Filtered Pears"})).toBe(true);
    const after=session.snapshot();
    expect(after.history.undoDepth).toBe(before.history.undoDepth+1);
    expect(after.workbook.object(objectId)?.chart?.series).toMatchObject([{color:"#111111",semanticKey:apple.semanticKey},{color:"#222222",name:"Filtered Pears",semanticKey:pear.semanticKey}]);
    expect(after.workbook.chartData(objectId)?.series[0]?.name).toBe("Filtered Pears");
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(session.snapshot().workbook.chartData(objectId)?.series[0]?.name).toBe("Pears");
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document()); expect(session.snapshot().workbook.chartData(objectId)?.series[0]?.name).toBe("Filtered Pears");
  } finally {editor.dispose();}
});

import {expect,it,vi} from "vitest";
vi.mock("@msheet/workbook",()=>{throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession",()=>{throw Error("Use current session");});
import {createWorkbookSession,getWorkbookFormulaReferencesReadModel} from "../runtime";
const sheetId="sheet-1";
it.each([false,true])("extracts structured table references with special names=%s",async special=>{
  const session=createWorkbookSession({rows:20,cols:10},error=>{throw error;});
  try {
    const rows=special?[["Product","Sales Amount","Tax %"],["Tea","10","1"],["Coffee","20","2"]]:[["Product","Qty","Amount"],["Tea","3",""],["Coffee","7",""]];
    await session.execute({kind:"cells.write",sheetId,writes:rows.flatMap((values,row)=>values.map((input,col)=>({row,col,input})))});
    expect((await session.execute({kind:"table.create",sheetId,name:"SalesData",start:{row:0,col:0},end:{row:2,col:2}})).status).toBe("committed");
    session.goTo("C2");session.beginEdit(special?"=[@[Sales Amount]]+SUM(SalesData[[#Data],[Sales Amount]:[Tax %]])":"=[@Qty]+SUM(SalesData[Qty])");
    const before=session.snapshot(),read=getWorkbookFormulaReferencesReadModel(before);expect(read.status).toBe("available");if(read.status!=="available")throw Error("Expected refs");
    expect(read.refs).toMatchObject([{label:special?"[@[Sales Amount]]":"[@Qty]",cells:[{row:1,col:1},{row:1,col:1}]},{label:special?"SalesData[[#Data],[Sales Amount]:[Tax %]]":"SalesData[Qty]",cells:[{row:1,col:1},{row:2,col:special?2:1}]}]);
    expect(read.refs).toHaveLength(2);expect(session.snapshot()).toBe(before);
    session.setEditInput("plain");expect(getWorkbookFormulaReferencesReadModel(before)).toEqual(read);
  }finally{session.dispose();}
});
it("excludes a hidden header from current-table and explicit header highlights",async()=>{
  const session=createWorkbookSession({rows:20,cols:10},error=>{throw error;});
  try {
    await session.pasteText("Product\tQty\tAmount\nTea\t3\t\nCoffee\t7\t");
    expect((await session.execute({kind:"table.create",sheetId,name:"SalesData",start:{row:0,col:0},end:{row:2,col:2}})).status).toBe("committed");
    expect((await session.execute({kind:"table.setStyle",tableId:"table-1",options:{showHeaderRow:false}})).status).toBe("committed");
    session.goTo("C1");session.beginEdit("=[Qty]");expect(getWorkbookFormulaReferencesReadModel(session.snapshot())).toMatchObject({status:"available",refs:[]});
    session.cancelEdit();session.goTo("C2");session.beginEdit("=SUM(SalesData[#All])+SUM(SalesData[#Headers])");
    expect(getWorkbookFormulaReferencesReadModel(session.snapshot())).toMatchObject({status:"available",refs:[{label:"SalesData[#All]",cells:[{row:1,col:0},{row:2,col:2}]}]});
    const read=getWorkbookFormulaReferencesReadModel(session.snapshot());if(read.status!=="available")throw Error("Expected refs");expect(read.refs).toHaveLength(1);
  }finally{session.dispose();}
});

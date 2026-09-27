import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook",()=>{throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession",()=>{throw Error("Use current session");});
import {createWorkbookSession,getWorkbookFormulaBarReadModel,getWorkbookNameBoxReadModel} from "../runtime";
const sheetId="sheet-1";
it("serves selection labels, exact names and formula-bar drafts without mutating the workbook",async()=>{
  const session=createWorkbookSession({rows:20,cols:10},error=>{throw error;});
  try {
    const initial=getWorkbookNameBoxReadModel(session.snapshot());expect(initial).toMatchObject({label:"A1",selectionLabel:"A1",activeCellLabel:"A1"});
    const start={row:1,col:1},end={row:2,col:2};session.select(sheetId,{activeCell:start,ranges:[{start,end}]});
    expect(getWorkbookNameBoxReadModel(session.snapshot())).toMatchObject({selectionLabel:"B2:C3",activeCellLabel:"B2",hasSingleRange:true});
    expect((await session.execute({kind:"name.setRange",name:"Block",sheetId,start,end})).status).toBe("committed");
    expect(getWorkbookNameBoxReadModel(session.snapshot())).toMatchObject({label:"Block",selectionLabel:"B2:C3",activeCellLabel:"B2",hasSingleRange:true});
    expect(session.snapshot().selection).toMatchObject({activeCell:start,ranges:[{start,end}]});
    await session.execute({kind:"cells.write",sheetId,writes:[{row:0,col:0,input:"hello"}]});session.goTo("A1");
    const before=session.snapshot();expect(getWorkbookFormulaBarReadModel(before).input).toBe("hello");
    session.beginEdit("draft");expect(getWorkbookFormulaBarReadModel(session.snapshot())).toMatchObject({input:"draft",editing:true,nameBox:{enabled:false}});
    expect(session.snapshot().workbook).toBe(before.workbook);expect(session.snapshot().history).toEqual(before.history);
    session.cancelEdit();expect(getWorkbookFormulaBarReadModel(session.snapshot()).input).toBe("hello");expect(initial.label).toBe("A1");
  }finally{session.dispose();}
});
it("shows worksheet-scoped names only on their owning sheet",async()=>{
  const session=createWorkbookSession({rows:20,cols:10},error=>{throw error;});
  try {
    const start={row:2,col:2};
    expect((await session.execute({kind:"name.setRange",name:"LocalCell",sheetId,start,scope:{kind:"worksheet",sheetId}})).status).toBe("committed");
    session.select(sheetId,{activeCell:start,ranges:[{start,end:start}]});
    expect(getWorkbookNameBoxReadModel(session.snapshot()).label).toBe("LocalCell");
    expect(getWorkbookFormulaBarReadModel(session.snapshot()).nameBox.label).toBe("LocalCell");
    await session.createSheet("Other");const other=session.snapshot().activeSheetId;expect(other).not.toBe(sheetId);
    session.select(other,{activeCell:start,ranges:[{start,end:start}]});expect(getWorkbookNameBoxReadModel(session.snapshot()).label).toBe("C3");
    session.activateSheet(sheetId);expect(getWorkbookNameBoxReadModel(session.snapshot()).label).toBe("LocalCell");
  }finally{session.dispose();}
});

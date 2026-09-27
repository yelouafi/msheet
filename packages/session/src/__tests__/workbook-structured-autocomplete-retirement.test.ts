import {expect,it,vi} from "vitest";
vi.mock("@msheet/workbook",()=>{throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession",()=>{throw Error("Use current session");});
import {createWorkbookSession,getWorkbookFormulaAssistReadModel} from "../runtime";
it("applies current-row and explicit structured suggestions with exact caret placement",async()=>{
  const session=createWorkbookSession({rows:20,cols:10},error=>{throw error;});const sheetId="sheet-1";
  const suggestions=()=>{const read=getWorkbookFormulaAssistReadModel(session.snapshot());expect(read.status).toBe("available");if(read.status!=="available")throw Error("Expected assist");return read.result.autocomplete!.suggestions;};
  const apply=(label:string)=>{const suggestion=suggestions().find(item=>item.label===label);expect(suggestion).toBeDefined();expect(session.applyFormulaCompletion(suggestion!.key)).toBe(true);};
  try {
    await session.pasteText("Product\tQty\tAmount\nTea\t3\t");
    expect((await session.execute({kind:"table.create",sheetId,name:"SalesData",start:{row:0,col:0},end:{row:1,col:2}})).status).toBe("committed");
    session.goTo("C2");const before=session.snapshot();session.beginEdit("=[@");session.setEditSelection(3,3);
    expect(suggestions()).toContainEqual(expect.objectContaining({kind:"tableColumn",label:"Qty",detail:"",insertText:"[@Qty]"}));
    apply("Qty");expect(session.snapshot().editing).toMatchObject({input:"=[@Qty]",selectionStart:7,selectionEnd:7});
    expect(session.snapshot().workbook).toBe(before.workbook);expect(session.snapshot().history).toEqual(before.history);
    session.cancelEdit();session.goTo("A5");session.beginEdit("=SalesData[");session.setEditSelection(11,11);
    expect(suggestions()).toContainEqual(expect.objectContaining({kind:"structuredReference",label:"@ - This Row",detail:"",insertText:"SalesData[@",continueAutocomplete:true}));
    expect(suggestions()).toContainEqual(expect.objectContaining({kind:"tableColumn",label:"Qty",detail:"",insertText:"SalesData[Qty]"}));
    apply("@ - This Row");expect(session.snapshot().editing).toMatchObject({input:"=SalesData[@",selectionStart:12,selectionEnd:12});
    expect(suggestions()).toContainEqual(expect.objectContaining({kind:"tableColumn",label:"Qty",detail:"",insertText:"SalesData[@Qty]"}));
    apply("Qty");expect(session.snapshot().editing).toMatchObject({input:"=SalesData[@Qty]",selectionStart:16,selectionEnd:16});
    expect(session.snapshot().workbook).toBe(before.workbook);expect(session.snapshot().history).toEqual(before.history);
  }finally{session.dispose();}
});

import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Must use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Must use current session");});
import {createWorkbookSession, loadWorkbookSession, getWorkbookAutofillReadModel} from "../runtime";
it("preserves slash-date meaning across date-order settings, autofill, history and reload",async()=>{
  const session=createWorkbookSession({rows:20,cols:10,settings:{locale:"en-US"}},error=>{throw error;});
  const sheetId="sheet-1", start={row:0,col:0}, end={row:1,col:0};
  try {
    await session.execute({kind:"cells.write",sheetId,writes:[{...start,input:"2/1/2024"},{...end,input:"2/2/2024"}]});
    const original=session.snapshot();
    expect(original.workbook.cell(sheetId,start)?.value).toEqual({kind:"number",value:45323});
    expect(await session.execute({kind:"workbook.setSettings",settings:{dateOrderPreference:"dmy"}})).toMatchObject({status:"committed"});
    const changed=session.snapshot();
    expect(changed.workbook.cell(sheetId,start)?.value).toEqual({kind:"number",value:45323});
    // Authored input is retained; editor presentation uses the current date order.
    expect(changed.workbook.cell(sheetId,start)?.input).toBe("2/1/2024");
    expect(changed.workbook.cellEditorInput(sheetId,start)).toBe("1/2/2024");
    session.beginEdit(); expect(session.snapshot().editing?.input).toBe("1/2/2024"); session.cancelEdit();
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(original.workbook.document());
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(changed.workbook.document());
    session.select(sheetId,{activeCell:start,ranges:[{start,end}]});
    const model=getWorkbookAutofillReadModel(session.snapshot());
    expect(await session.execute({...model!.command,target:{row:3,col:0}})).toMatchObject({status:"committed"});
    const filled=session.snapshot();
    expect(filled.workbook.cell(sheetId,{row:2,col:0})).toMatchObject({input:"3/2/2024",value:{kind:"number",value:45325}});
    expect(filled.workbook.cell(sheetId,{row:3,col:0})).toMatchObject({input:"4/2/2024",value:{kind:"number",value:45326}});
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(changed.workbook.document());
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(filled.workbook.document());
    const loaded=loadWorkbookSession(filled.workbook.document(),{},error=>{throw error;});
    expect(loaded.status).toBe("loaded"); if(loaded.status!=="loaded") throw Error(loaded.message);
    try {
      expect(loaded.session.snapshot().workbook.document()).toEqual(filled.workbook.document());
      expect(loaded.session.snapshot().workbook.cellEditorInput(sheetId,start)).toBe("1/2/2024");
      expect(loaded.session.snapshot().workbook.cell(sheetId,{row:3,col:0})?.value).toEqual({kind:"number",value:45326});
    } finally {loaded.session.dispose();}
  } finally {session.dispose();}
});

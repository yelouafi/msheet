import {expect,it,vi} from "vitest";
vi.mock("@msheet/workbook",()=>{throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession",()=>{throw Error("Use current session");});
import {createWorkbookSession,getWorkbookCommandCatalogReadModel} from "../runtime";
it("commits typed text to the active cell with exact history",async()=>{
  const session=createWorkbookSession({rows:20,cols:10},error=>{throw error;});
  try {
    const before=session.snapshot();session.beginEdit("5");session.insertEditText("0");
    expect(session.snapshot().editing).toMatchObject({cell:{row:0,col:0},input:"50",selectionStart:2,selectionEnd:2});
    expect(session.snapshot().workbook).toBe(before.workbook);expect(await session.commitEdit()).toMatchObject({status:"committed"});
    const after=session.snapshot();expect(after.workbook.cell("sheet-1",{row:0,col:0})?.value).toEqual({kind:"number",value:50});expect(after.history.undoDepth).toBe(before.history.undoDepth+1);
    await session.undo();expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());await session.redo();expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  }finally{session.dispose();}
});
it("owns editor state, clipboard dismissal and commit without legacy descriptors",async()=>{
  const session=createWorkbookSession({rows:20,cols:10},error=>{throw error;});
  try {
    expect(session.copySelection().status).toBe("copied");const before=session.snapshot();expect(before.clipboardOverlayVisible).toBe(true);
    session.beginEdit("draft");expect(session.snapshot()).toMatchObject({editing:{cell:{row:0,col:0},input:"draft",selectionStart:5,selectionEnd:5},clipboardOverlayVisible:false});
    expect(session.snapshot().clipboard).toBe(before.clipboard);
    session.setEditInput("draft text",5,10);expect(session.snapshot().editing).toMatchObject({input:"draft text",selectionStart:5,selectionEnd:10});
    const selected=session.snapshot();session.setEditSelection(5,10);expect(session.snapshot()).toBe(selected);
    expect(session.setFormulaAssistIndex("signature",3)).toBe(false);expect(session.applyFormulaCompletion("unknown")).toBe(false);expect(session.snapshot()).toBe(selected);
    expect(session.snapshot().workbook).toBe(before.workbook);expect(session.snapshot().history).toEqual(before.history);
    expect(await session.commitEdit()).toMatchObject({status:"committed"});const after=session.snapshot();expect(after.workbook.cell("sheet-1",{row:0,col:0})?.value).toBe("draft text");
    expect(await session.commitEdit()).toBeNull();expect(session.snapshot()).toBe(after);
    await session.undo();expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());await session.redo();expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  }finally{session.dispose();}
});
it("exposes history commands for a typed cell and restores the exact document",async()=>{
  const session=createWorkbookSession({rows:20,cols:10},error=>{throw error;});
  try {
    const before=session.snapshot();
    const historyItem=(id:string)=>getWorkbookCommandCatalogReadModel(session.snapshot()).items.find(item=>item.id===id)!;
    expect(historyItem("undo").enabled).toBe(false);
    session.beginEdit("5");expect(await session.commitEdit()).toMatchObject({status:"committed"});
    const after=session.snapshot();expect(after.workbook.cell("sheet-1",{row:0,col:0})?.value).toEqual({kind:"number",value:5});
    expect(historyItem("undo")).toMatchObject({enabled:true,operation:{kind:"history",direction:"undo"}});
    await session.undo();expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(historyItem("undo").enabled).toBe(false);expect(historyItem("redo")).toMatchObject({enabled:true,operation:{kind:"history",direction:"redo"}});
    await session.redo();expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
    expect(historyItem("redo").enabled).toBe(false);
  }finally{session.dispose();}
});

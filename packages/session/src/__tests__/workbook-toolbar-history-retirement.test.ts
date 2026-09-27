import {expect,it,vi} from "vitest";
vi.mock("@msheet/workbook",()=>{throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession",()=>{throw Error("Use current session");});
import {createWorkbookSession} from "../runtime";

it("copies A, pastes A and B, and restores exact documents through history",async()=>{
 const s=createWorkbookSession({},error=>{throw error;});try{
  await s.pasteText("A");const initial=s.snapshot();
  expect(s.copySelection()).toMatchObject({status:"copied",text:"A"});
  expect(s.snapshot().clipboard?.mode).toBe("copy");expect(s.snapshot().clipboardOverlayVisible).toBe(true);
  expect(s.snapshot().workbook).toBe(initial.workbook);expect(s.snapshot().history).toBe(initial.history);
  await s.selectCell("sheet-1",{row:1,col:0});const before=s.snapshot();
  expect(await s.execute({kind:"session.pasteClipboard"})).toMatchObject({status:"committed"});const pasted=s.snapshot();
  expect(pasted.workbook.cell("sheet-1",{row:1,col:0})?.value).toBe("A");expect(pasted.clipboardOverlayVisible).toBe(false);expect(pasted.clipboard).toBe(before.clipboard);
  expect(pasted.history.undoDepth).toBe(before.history.undoDepth+1);
  await s.undo();expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());await s.redo();expect(s.snapshot().workbook.document()).toEqual(pasted.workbook.document());
  await s.selectCell("sheet-1",{row:2,col:0});const beforeText=s.snapshot();
  expect(await s.execute({kind:"session.pasteText",text:"B"})).toMatchObject({status:"committed"});const after=s.snapshot();
  expect(after.workbook.cell("sheet-1",{row:2,col:0})?.value).toBe("B");expect(after.history.undoDepth).toBe(beforeText.history.undoDepth+1);
  await s.undo();expect(s.snapshot().workbook.document()).toEqual(beforeText.workbook.document());expect(s.snapshot().workbook.cell("sheet-1",{row:2,col:0})).toBeUndefined();
  await s.redo();expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
  s.beginEdit("=");const editing=s.snapshot();
  expect(s.copySelection()).toMatchObject({status:"rejected",code:"editingUnavailable"});
  expect(await s.execute({kind:"session.pasteSpecial",options:{mode:"unsupported"}} as never)).toMatchObject({status:"rejected"});
  expect(s.snapshot().workbook).toBe(editing.workbook);expect(s.snapshot().history).toEqual(editing.history);expect(s.snapshot().editing).toEqual(editing.editing);expect(s.snapshot().clipboard).toBe(editing.clipboard);
 }finally{s.dispose();}
});

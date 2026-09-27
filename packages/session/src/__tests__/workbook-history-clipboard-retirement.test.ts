import {expect,it,vi} from "vitest";
vi.mock("@msheet/workbook",()=>{throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession",()=>{throw Error("Use current session");});
import {createWorkbookSession} from "../runtime";
const create=()=>createWorkbookSession({rows:20,cols:10},error=>{throw error;});
it("dismisses the clipboard outline without discarding copied data",async()=>{
 const s=create();try{
  await s.pasteText("A");expect(s.copySelection().status).toBe("copied");const before=s.snapshot();
  expect(before.clipboardOverlayVisible).toBe(true);s.dismissClipboardOverlay();
  expect(s.snapshot().clipboardOverlayVisible).toBe(false);expect(s.snapshot().clipboard).toBe(before.clipboard);
  expect(s.snapshot().workbook).toBe(before.workbook);expect(s.snapshot().history).toEqual(before.history);
 }finally{s.dispose();}
});
it("dismisses copied outlines after undo and redo while retaining clipboard data",async()=>{
 const s=create();try{
  s.beginEdit("123");await s.commitEdit();s.copySelection();let copied=s.snapshot().clipboard;
  expect(s.snapshot().clipboardOverlayVisible).toBe(true);await s.undo();
  expect(s.snapshot().clipboardOverlayVisible).toBe(false);expect(s.snapshot().clipboard).toBe(copied);
  s.copySelection();copied=s.snapshot().clipboard;expect(s.snapshot().clipboardOverlayVisible).toBe(true);await s.redo();
  expect(s.snapshot().clipboardOverlayVisible).toBe(false);expect(s.snapshot().clipboard).toBe(copied);
  expect(s.snapshot().workbook.cell("sheet-1",{row:0,col:0})?.value).toEqual({kind:"number",value:123});
 }finally{s.dispose();}
});
it.each(["undo","redo"] as const)("preserves a newer copy made before %s completion",async direction=>{
 const s=create();try{
  await s.pasteText("123");if(direction==="redo")await s.undo();s.copySelection();
  const pending=s[direction]();s.copySelection();const newer=s.snapshot().clipboard;
  expect(await pending).toMatchObject({status:"committed"});expect(s.snapshot().clipboard).toBe(newer);expect(s.snapshot().clipboardOverlayVisible).toBe(true);
 }finally{s.dispose();}
});
it.each(["undo","redo"] as const)("preserves a copy created by a %s commit subscriber",async direction=>{
 const s=create();try{
  await s.pasteText("123");if(direction==="redo")await s.undo();s.copySelection();
  const revision=s.snapshot().workbook.revision;let copied=false;
  const unsubscribe=s.subscribe(snapshot=>{if(!copied&&snapshot.workbook.revision!==revision){copied=true;s.copySelection();}});
  expect(await s[direction]()).toMatchObject({status:"committed"});unsubscribe();
  expect(copied).toBe(true);expect(s.snapshot().clipboardOverlayVisible).toBe(true);
 }finally{s.dispose();}
});
it("preserves clipboard state when no history step exists",async()=>{
 const s=create();try{
  s.copySelection();const before=s.snapshot();expect(await s.undo()).toBeNull();expect(await s.redo()).toBeNull();
  expect(s.snapshot()).toBe(before);
 }finally{s.dispose();}
});

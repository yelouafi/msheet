import {expect,it,vi} from "vitest";
vi.mock("@msheet/workbook",()=>{throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession",()=>{throw Error("Use current session");});
import {createWorkbookSession} from "../runtime";
const settings={currencySymbol:"€",dateOrderPreference:"dmy" as const,decimalSeparator:",",functionLanguage:"fr" as const,locale:"fr-FR",thousandsSeparator:" "};
it("publishes settings with the submitted outline dismissed and exact history",async()=>{
 const s=createWorkbookSession({},error=>{throw error;});try{
  await s.pasteText("1.5");s.copySelection();const before=s.snapshot(),observed:boolean[]=[];
  const off=s.subscribe(snapshot=>{if(snapshot.workbook!==before.workbook)observed.push(snapshot.clipboardOverlayVisible);});
  expect(await s.execute({kind:"workbook.setSettings",settings})).toMatchObject({status:"committed"});off();
  const after=s.snapshot();expect(after.workbook.settings).toMatchObject(settings);expect(after.workbook.settings).not.toHaveProperty("displayLanguage");
  expect(after.workbook.cell("sheet-1",{row:0,col:0})?.value).toEqual({kind:"number",value:1.5});
  expect(observed).toEqual([false]);expect(after.clipboard).toBe(before.clipboard);expect(after.history.undoDepth).toBe(before.history.undoDepth+1);
  await s.undo();expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
  await s.redo();expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
 }finally{s.dispose();}
});
it("rejects invalid settings and leaves no-op settings and outlines unchanged",async()=>{
 const s=createWorkbookSession({},error=>{throw error;});try{
  s.copySelection();const before=s.snapshot();
  for(const patch of [{functionLanguage:"es"},{functionLanguage:"invalid"},{displayLanguage:"fr"}]){
   expect(await s.execute({kind:"workbook.setSettings",settings:patch} as never)).toMatchObject({status:"rejected"});
   expect(s.snapshot().workbook).toBe(before.workbook);expect(s.snapshot().clipboardOverlayVisible).toBe(true);
  }
  expect(await s.execute({kind:"workbook.setSettings",settings:{}})).toMatchObject({status:"unchanged"});
  expect(s.snapshot().workbook).toBe(before.workbook);expect(s.snapshot().history).toEqual(before.history);expect(s.snapshot().clipboardOverlayVisible).toBe(true);
 }finally{s.dispose();}
});
it("retains newer copies during settings submission and from commit subscribers",async()=>{
 const s=createWorkbookSession({},error=>{throw error;});try{
  s.copySelection();const pending=s.execute({kind:"workbook.setSettings",settings});s.copySelection();const newer=s.snapshot().clipboard;
  expect(await pending).toMatchObject({status:"committed"});expect(s.snapshot().clipboard).toBe(newer);expect(s.snapshot().clipboardOverlayVisible).toBe(true);
  const before=s.snapshot();let copied=false;const off=s.subscribe(snapshot=>{if(!copied&&snapshot.workbook!==before.workbook){copied=true;s.copySelection();}});
  await s.execute({kind:"workbook.setSettings",settings:{currencySymbol:"£"}});off();
  expect(copied).toBe(true);expect(s.snapshot().clipboardOverlayVisible).toBe(true);
 }finally{s.dispose();}
});
it("rejects an unknown legacy toolbar command without state changes",async()=>{
 const s=createWorkbookSession({},error=>{throw error;});try{
  const before=s.snapshot();expect(await s.execute({kind:"notToolbar"} as never)).toMatchObject({status:"rejected"});expect(s.snapshot()).toBe(before);
 }finally{s.dispose();}
});

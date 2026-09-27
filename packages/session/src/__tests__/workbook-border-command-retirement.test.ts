import {expect,it,vi} from "vitest";
vi.mock("@msheet/workbook",()=>{throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession",()=>{throw Error("Use current session");});
import {createWorkbookSession,getWorkbookToolbarBordersReadModel} from "../runtime";

it("applies the original border descriptor and style with atomic outline dismissal and exact history",async()=>{
 const s=createWorkbookSession({},error=>{throw error;});try{
  s.select("sheet-1",{activeCell:{row:0,col:0},ranges:[{start:{row:0,col:0},end:{row:1,col:1}}]});
  s.copySelection();const initial=s.snapshot();
  s.setBorderStyle({color:"#123456"});s.setBorderStyle({width:2});s.setBorderStyle({lineStyle:"dashed"});
  const model=getWorkbookToolbarBordersReadModel(s.snapshot());
  expect(model.style).toEqual({color:"#123456",width:2,lineStyle:"dashed"});
  expect(s.snapshot().workbook).toBe(initial.workbook);expect(s.snapshot().history).toBe(initial.history);
  expect(s.snapshot().clipboardOverlayVisible).toBe(true);
  const before=s.snapshot(),observed:boolean[]=[];
  const off=s.subscribe(snapshot=>{if(snapshot.workbook!==before.workbook)observed.push(snapshot.clipboardOverlayVisible);});
  expect(await s.execute(model.presets.find(p=>p.preset==="outer")!.command)).toMatchObject({status:"committed"});off();
  const after=s.snapshot();expect(observed).toEqual([false]);expect(after.clipboard).toBe(before.clipboard);
  expect(getWorkbookToolbarBordersReadModel(after).hasSelectionBorders).toBe(true);
  expect(after.history.undoDepth).toBe(before.history.undoDepth+1);
  expect(Object.keys(after.workbook.sheet("sheet-1").borderEdges)).toHaveLength(8);
  expect(after.workbook.sheet("sheet-1").borderEdges["h:0:0"]).toMatchObject({end:{style:model.style}});
  await s.undo();expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
  await s.redo();expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
  expect(model.hasSelectionBorders).toBe(false);
 }finally{s.dispose();}
});
it("preserves newer copies while applying borders and copies made by commit subscribers",async()=>{
 const s=createWorkbookSession({},error=>{throw error;});try{
  s.copySelection();const pending=s.applyBorderPreset("outer");s.copySelection();const newer=s.snapshot().clipboard;
  expect(await pending).toMatchObject({status:"committed"});expect(s.snapshot().clipboard).toBe(newer);expect(s.snapshot().clipboardOverlayVisible).toBe(true);
  const before=s.snapshot();let copied=false;
  const off=s.subscribe(snapshot=>{if(!copied&&snapshot.workbook!==before.workbook){copied=true;s.copySelection();}});
  expect(await s.applyBorderPreset("none")).toMatchObject({status:"committed"});off();
  expect(copied).toBe(true);expect(s.snapshot().clipboardOverlayVisible).toBe(true);
 }finally{s.dispose();}
});
it("preserves workbook and copy outlines for invalid or unchanged border operations",async()=>{
 const s=createWorkbookSession({},error=>{throw error;});try{
  s.copySelection();const before=s.snapshot();
  expect(()=>s.setBorderStyle({lineStyle:"wavy"} as never)).toThrow("Invalid border style");
  expect(()=>s.setBorderStyle({width:Number.NaN})).toThrow("Invalid border style");
  expect(s.snapshot()).toBe(before);
  expect(await s.execute({kind:"session.borderPreset",preset:"diagonal"} as never)).toMatchObject({status:"rejected"});
  expect(await s.applyBorderPreset("none")).toMatchObject({status:"unchanged"});
  expect(s.snapshot().workbook).toBe(before.workbook);expect(s.snapshot().history).toEqual(before.history);
  expect(s.snapshot().clipboard).toBe(before.clipboard);expect(s.snapshot().clipboardOverlayVisible).toBe(true);
 }finally{s.dispose();}
});

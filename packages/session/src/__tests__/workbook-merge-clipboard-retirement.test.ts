import {expect,it,vi} from "vitest";
vi.mock("../SpreadsheetSession",()=>{throw Error("Use current session");});
import {createWorkbookSession,getWorkbookToolbarMergeReadModel} from "../runtime";
it("publishes merge descriptors and dismisses the submitted copy outline after merge and split",async()=>{
 const s=createWorkbookSession({rows:20,cols:10},error=>{throw error;});try{
  s.goTo("A1:B2");const read=getWorkbookToolbarMergeReadModel(s.snapshot());expect(read.primary).toMatchObject({enabled:true,active:false,command:{kind:"cells.merge",mode:"all"}});
  expect(read.options.map(o=>[o.mode,o.enabled])).toEqual([["all",true],["horizontal",true],["vertical",true]]);
  for(let i=0;i<2;i++){
   s.goTo("D4");expect(s.copySelection()).toMatchObject({status:"copied"});s.goTo("A1:B2");const copied=s.snapshot().clipboard;expect(s.snapshot().clipboardOverlayVisible).toBe(true);
   expect(await s.execute(getWorkbookToolbarMergeReadModel(s.snapshot()).primary.command!)).toMatchObject({status:"committed"});
   expect(getWorkbookToolbarMergeReadModel(s.snapshot()).hasMerge).toBe(i===0);
   expect(s.snapshot().clipboardOverlayVisible).toBe(false);expect(s.snapshot().clipboard).toBe(copied);
  }
  const unchanged=s.snapshot().workbook;
  expect(await s.execute({...getWorkbookToolbarMergeReadModel(s.snapshot()).primary.command!,mode:"diagonal"} as never)).toMatchObject({status:"rejected"});
  expect(s.snapshot().workbook).toBe(unchanged);
  expect(getWorkbookToolbarMergeReadModel(s.snapshot()).options).toHaveLength(3);
  s.beginEdit();expect(getWorkbookToolbarMergeReadModel(s.snapshot()).options.every(o=>!o.enabled)).toBe(true);
 }finally{s.dispose();}
});
it.each(["merge","split","confirm"] as const)("preserves a newer copy during %s",async mode=>{
 const s=createWorkbookSession({rows:20,cols:10},error=>{throw error;});try{
  if(mode==="confirm")await s.pasteText("keep\tdiscard");s.goTo("A1:B2");
  if(mode==="split")await s.execute(getWorkbookToolbarMergeReadModel(s.snapshot()).primary.command!);
  s.goTo("D4");expect(s.copySelection()).toMatchObject({status:"copied"});s.goTo("A1:B2");const model=getWorkbookToolbarMergeReadModel(s.snapshot());
  const pending=s.execute(mode==="confirm"?model.primary.discardCommand!:model.primary.command!);s.goTo("E5");expect(s.copySelection()).toMatchObject({status:"copied"});const newer=s.snapshot().clipboard;
  expect(await pending).toMatchObject({status:"committed"});expect(s.snapshot().clipboard).toBe(newer);expect(s.snapshot().clipboardOverlayVisible).toBe(true);
 }finally{s.dispose();}
});
it("preserves rejected outlines and dismisses confirmed discard before publishing",async()=>{
 const s=createWorkbookSession({rows:20,cols:10},error=>{throw error;});try{
  await s.pasteText("keep\tdiscard");s.goTo("A1:B2");s.copySelection();const before=s.snapshot(),model=getWorkbookToolbarMergeReadModel(before);
  expect(await s.execute(model.primary.command!)).toMatchObject({status:"rejected"});expect(s.snapshot().clipboardOverlayVisible).toBe(true);expect(s.snapshot().workbook).toBe(before.workbook);
  const observed:boolean[]=[];const unsubscribe=s.subscribe(snapshot=>{if(snapshot.workbook!==before.workbook)observed.push(snapshot.clipboardOverlayVisible);});
  expect(await s.execute(model.primary.discardCommand!)).toMatchObject({status:"committed"});unsubscribe();
  expect(observed).toEqual([false]);expect(s.snapshot().clipboard).toBe(before.clipboard);
 }finally{s.dispose();}
});
it("preserves a copy created by a merge commit subscriber",async()=>{
 const s=createWorkbookSession({rows:20,cols:10},error=>{throw error;});try{
  s.goTo("A1:B2");s.copySelection();const before=s.snapshot();let copied=false;
  const unsubscribe=s.subscribe(snapshot=>{if(!copied&&snapshot.workbook!==before.workbook){copied=true;s.goTo("D4");expect(s.copySelection()).toMatchObject({status:"copied"});}});
  await s.execute(getWorkbookToolbarMergeReadModel(before).primary.command!);unsubscribe();
  expect(copied).toBe(true);expect(s.snapshot().clipboardOverlayVisible).toBe(true);
 }finally{s.dispose();}
});

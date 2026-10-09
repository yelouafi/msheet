import {expect,it,vi} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
vi.mock("../SpreadsheetSession",()=>{throw Error("Use current session");});
import {createWorkbookSession,createWorkbookDataValidationEditor,getWorkbookToolbarClearReadModel} from "../runtime";
const sheetId="sheet-1";
async function spill(formatted=true){
 const s=createWorkbookSession({rows:20,cols:10,formulaFunctionPacks:FORMULA_FUNCTION_PACKS},error=>{throw error;});
 if(formatted){await s.formatSelection({bold:true});s.goTo("A2");await s.formatSelection({italic:true});s.goTo("A1");}
 await s.pasteText("=SEQUENCE(2,1)");
 expect(s.snapshot().workbook.cell(sheetId,{row:1,col:0})?.spill?.kind).toBe("child");return s;
}
it.each(["content","all","formatting","unformatted"] as const)("rejects spill-child %s clear without document or history leakage",async mode=>{
 const s=await spill(mode!=="unformatted");try{
  s.goTo("A2");const before=s.snapshot();let publications=0;const off=s.subscribe(snapshot=>{if(snapshot.workbook!==before.workbook)publications++;});
  expect(await s.clearSelection(mode==="unformatted"?"formatting":mode)).toMatchObject({status:"rejected",code:"spillChildDestination",spill:{coord:{row:1,col:0},anchor:{row:0,col:0}}});off();
  expect(s.snapshot().workbook).toBe(before.workbook);expect(s.snapshot().history).toEqual(before.history);expect(publications).toBe(0);
 }finally{s.dispose();}
});
it.each(["content","all","formatting"] as const)("clears spill %s with exact history and one document publication",async mode=>{
 const s=await spill();try{
  s.goTo(mode==="content"?"A1":"A1:A2");const before=s.snapshot();let publications=0;const off=s.subscribe(snapshot=>{if(snapshot.workbook!==before.workbook)publications++;});
  expect(await s.clearSelection(mode)).toMatchObject({status:"committed"});off();const after=s.snapshot();
  expect(publications).toBe(1);expect(after.history.undoDepth).toBe(before.history.undoDepth+1);
  for(const row of [0,1]){
   const cell=after.workbook.cell(sheetId,{row,col:0});
   if(mode==="all")expect(cell).toBeUndefined();
   else if(mode==="formatting"){expect(cell?.format).toBeUndefined();expect(cell?.spill?.kind).toBe(row===0?"anchor":"child");}
   else {expect(cell?.spill).toBeUndefined();expect(row===0?cell?.format?.bold:cell?.format?.italic).toBe(true);}
  }
  await s.undo();expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
  await s.redo();expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
 }finally{s.dispose();}
});
it("propagates list-validation clear failures, removes rules with clear-all, and reports warnings",async()=>{
 const s=createWorkbookSession({},error=>{throw error;});try{
  await s.pasteText("North");await s.formatSelection({bold:true});
  await createWorkbookDataValidationEditor(s).dispatchCommand({kind:"applyListRule",values:["North"],allowBlank:false,invalidBehavior:"reject"});
  s.copySelection();const before=s.snapshot();
  expect(await s.execute(getWorkbookToolbarClearReadModel(before).options[0].command)).toMatchObject({status:"rejected",code:"dataValidation"});
  expect(s.snapshot().workbook).toBe(before.workbook);expect(s.snapshot().history).toEqual(before.history);expect(s.snapshot().clipboardOverlayVisible).toBe(true);
  expect(s.snapshot().validationFeedback).toMatchObject({kind:"error",issue:{row:0,col:0}});
  expect(await s.clearSelection("all")).toMatchObject({status:"committed"});const cleared=s.snapshot();
  expect(cleared.workbook.cell(sheetId,{row:0,col:0})).toBeUndefined();expect(cleared.workbook.sheet(sheetId).dataValidationRules??[]).toHaveLength(0);
  expect(cleared.history.undoDepth).toBe(before.history.undoDepth+1);expect(cleared.clipboardOverlayVisible).toBe(false);
  await s.undo();expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());await s.redo();expect(s.snapshot().workbook.document()).toEqual(cleared.workbook.document());
  s.goTo("B1");await s.pasteText("North");await createWorkbookDataValidationEditor(s).dispatchCommand({kind:"applyListRule",values:["North"],allowBlank:false,invalidBehavior:"warn"});
  expect(await s.clearSelection("content")).toMatchObject({status:"committed"});expect(s.snapshot().validationFeedback).toMatchObject({kind:"warning",issue:{row:0,col:1}});
  expect(s.snapshot().workbook.cell(sheetId,{row:0,col:1})?.input??"").toBe("");
 }finally{s.dispose();}
});
it("clears content through toolbar descriptors and disables all clear modes during editing",async()=>{
 const s=createWorkbookSession({},error=>{throw error;});try{
  await s.pasteText("42");await s.formatSelection({bold:true});s.copySelection();const read=getWorkbookToolbarClearReadModel(s.snapshot());
  expect(read.options.map(o=>[o.id,o.enabled])).toEqual([["content",true],["formatting",true],["all",true]]);expect(read.primary.id).toBe("formatting");
  expect(await s.execute(read.options[0].command)).toMatchObject({status:"committed"});expect(s.snapshot().clipboardOverlayVisible).toBe(false);
  expect(s.snapshot().workbook.cell(sheetId,{row:0,col:0})?.input??"").toBe("");expect(s.snapshot().workbook.cell(sheetId,{row:0,col:0})?.format?.bold).toBe(true);
  expect(await s.execute({kind:"session.clearSelection",mode:"invalid"} as never)).toMatchObject({status:"rejected"});
  s.beginEdit();const editing=s.snapshot();expect(getWorkbookToolbarClearReadModel(editing).options).toHaveLength(3);expect(getWorkbookToolbarClearReadModel(editing).options.every(o=>!o.enabled)).toBe(true);
  expect(await s.clearSelection("all")).toMatchObject({status:"unchanged"});expect(s.snapshot()).toBe(editing);
 }finally{s.dispose();}
});

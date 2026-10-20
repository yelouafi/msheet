import {expect,it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as defaults} from "@msheet/core/protection";
import {createWorkbookSession,loadWorkbookSession} from "../workbook-session";
import {createWorkbookProtectionCommand as command,getWorkbookProtectionReadModel as model,getWorkbookCellLockReadModel as locks,WORKBOOK_PROTECTION_PERMISSIONS} from "../workbook-protection";
import {getWorkbookNoteReadModel} from "../workbook-note";
import {getWorkbookCommandCatalogReadModel} from "../workbook-command-catalog";
const sheetId="sheet-1",at={row:1,col:0},formula={row:1,col:1};
const create=()=>createWorkbookSession({rows:12,cols:8},()=>{});
async function fixture(){const s=create();await s.pasteText("Input\tTotal\n10\t=A2*2");s.goTo("A2");await s.formatSelection({locked:false,bold:true});await s.execute({kind:"cells.annotate",sheetId,writes:[{...formula,note:{author:"Ada",text:"Formula note"},hyperlink:{kind:"external",target:"https://example.com"}}]});return s;}
const protect=(s:ReturnType<typeof create>,permissions={...defaults})=>s.execute(command(s.snapshot(),{kind:"protect",permissions}));
it("authors passwordless policy and cell locks as exact single history steps preserving content and annotations",async()=>{
 const s=await fixture();try{
  const before=s.snapshot(),captured=before.workbook.document();expect(locks(before)).toBe("unlocked");expect((await protect(s)).status).toBe("committed");
  expect(s.snapshot().history.undoDepth).toBe(before.history.undoDepth+1);expect(model(s.snapshot())).toMatchObject({protected:true,canUnprotect:true,canLock:false});
  expect(s.snapshot().workbook.cell(sheetId,formula)).toMatchObject({input:"=A2*2",note:{author:"Ada",text:"Formula note"},hyperlink:{target:"https://example.com"}});
  await s.undo();expect(s.snapshot().workbook.document()).toEqual(captured);await s.redo();
  const protectedDoc=s.snapshot().workbook.document();await s.execute(command(s.snapshot(),{kind:"unprotect"}));expect(s.snapshot().workbook.sheet(sheetId).protection).toBeUndefined();
  await s.undo();expect(s.snapshot().workbook.document()).toEqual(protectedDoc);await s.redo();
  s.goTo("A2:B2");expect(locks(s.snapshot())).toBe("mixed");const depth=s.snapshot().history.undoDepth;
  expect((await s.execute(command(s.snapshot(),{kind:"lockCells",locked:true}))).status).toBe("committed");expect(s.snapshot().history.undoDepth).toBe(depth+1);expect(locks(s.snapshot())).toBe("locked");
  await s.undo();expect(locks(s.snapshot())).toBe("mixed");await s.redo();expect(locks(s.snapshot())).toBe("locked");
  expect(s.snapshot().workbook.cell(sheetId,formula)?.note?.text).toBe("Formula note");expect(s.snapshot().workbook.cell(sheetId,at)?.format?.bold).toBe(true);
 }finally{s.dispose();}
});
it("summarizes default blanks, overlapping/disjoint selections and merged anchors",async()=>{
 const s=create();try{
  expect(locks(s.snapshot())).toBe("locked");await s.formatSelection({locked:false});expect(locks(s.snapshot())).toBe("unlocked");s.goTo("A1:B1");expect(locks(s.snapshot())).toBe("mixed");
  await s.execute({kind:"cells.merge",sheetId,range:{start:{row:0,col:0},end:{row:0,col:1}},mode:"all",coveredContent:"reject"});expect(locks(s.snapshot())).toBe("unlocked");
  s.select(sheetId,{activeCell:{row:0,col:1},ranges:[{start:{row:0,col:1},end:{row:0,col:1}},{start:{row:0,col:0},end:{row:0,col:1}}]});expect(locks(s.snapshot())).toBe("unlocked");
  await s.execute(command(s.snapshot(),{kind:"lockCells",locked:true}));expect(locks(s.snapshot())).toBe("locked");
  s.select(sheetId,{activeCell:{row:0,col:0},ranges:[{start:{row:0,col:0},end:{row:0,col:1}},{start:{row:3,col:3},end:{row:3,col:3}}]});
  await s.execute(command(s.snapshot(),{kind:"lockCells",locked:false}));expect(locks(s.snapshot())).toBe("unlocked");s.goTo("D4:E4");expect(locks(s.snapshot())).toBe("mixed");
 }finally{s.dispose();}
});
it("rejects stale and queued navigation targets, editing and protected lock changes without history",async()=>{
 const s=create();try{
  const old=command(s.snapshot(),{kind:"lockCells",locked:false});s.goTo("B2");expect(await s.execute(old)).toMatchObject({status:"rejected",code:"selectionChanged"});
  const queued=s.execute(command(s.snapshot(),{kind:"lockCells",locked:false}));s.goTo("C3");expect(await queued).toMatchObject({status:"rejected",code:"selectionChanged"});expect(s.snapshot().history.undoDepth).toBe(0);
  const stale=command(s.snapshot(),{kind:"protect",permissions:defaults});await s.pasteText("x");const before=s.snapshot();expect(await s.execute(stale)).toMatchObject({status:"rejected",code:"staleRevision"});expect(s.snapshot().workbook).toBe(before.workbook);
  s.beginEdit("draft");expect(model(s.snapshot()).canOpen).toBe(false);expect(await s.execute(command(s.snapshot(),{kind:"lockCells",locked:false}))).toMatchObject({status:"rejected",code:"editing"});s.cancelEdit();
  await protect(s,{...defaults,formatCells:true});const protectedBefore=s.snapshot();
  expect(await s.execute(command(s.snapshot(),{kind:"lockCells",locked:false}))).toMatchObject({status:"rejected",code:"worksheetProtected"});expect(s.snapshot().history).toEqual(protectedBefore.history);expect(s.snapshot().workbook).toBe(protectedBefore.workbook);
 }finally{s.dispose();}
});
it.each(["legacy","modern"] as const)("preserves imported %s verifiers and range policies on unavailable UI commands",async kind=>{
 const s=create();try{
  const doc=JSON.parse(JSON.stringify(s.snapshot().workbook.document())),verifier=kind==="legacy"?{kind,hash:"ABCD"}:{kind,algorithm:"SHA-512",hashValue:"YWJjZA==",saltValue:"ZWZnaA==",spinCount:100000};
  doc.sheets[sheetId].protection={permissions:{...defaults,selectLockedCells:false,autoFilter:true,editScenarios:true},verifier,editableRanges:[{name:"Inputs",ranges:[{start:at,end:at}],access:{kind:"open"}}]};
  const loaded=loadWorkbookSession(doc,{},()=>{});expect(loaded.status).toBe("loaded");if(loaded.status!=="loaded")throw Error(loaded.message);
  try{const session=loaded.session,before=session.snapshot();expect(model(before)).toMatchObject({canOpen:true,canUnprotect:false,verificationRequired:true,editableRangeCount:1});
   expect(await session.execute(command(before,{kind:"unprotect"}))).toMatchObject({status:"rejected",code:"protectionVerificationRequired"});expect((await protect(session)).status).toBe("rejected");
   expect((await session.execute(command(session.snapshot(),{kind:"lockCells",locked:false}))).status).toBe("rejected");expect(session.snapshot().workbook).toBe(before.workbook);expect(session.snapshot().history).toEqual(before.history);
   expect(session.snapshot().workbook.document().sheets[sheetId].protection).toEqual(doc.sheets[sheetId].protection);
  }finally{loaded.session.dispose();}
 }finally{s.dispose();}
});
it("enforces draft commits, atomic text/rich paste, fill, clearing, formatting, structure and readable notes",async()=>{
 const s=await fixture();try{
  // Excel 16.114, 2026-10-20, native keyboard: unlocked A2=12 makes A2*2=24;
  // locked formula edits reject; deliberate Unprotect permits revising its formula.
  // Same session draft/commit path serves grid typing and formula-bar input.
  await protect(s);s.goTo("A2");s.beginEdit("12");expect((await s.commitEdit())?.status).toBe("committed");expect(s.snapshot().workbook.cell(sheetId,formula)?.value).toEqual({kind:"number",value:24});
  s.goTo("B2");s.beginEdit("=99");const doc=s.snapshot().workbook.document(),depth=s.snapshot().history.undoDepth;expect((await s.commitEdit())?.status).toBe("rejected");s.cancelEdit();expect(s.snapshot().workbook.document()).toEqual(doc);expect(s.snapshot().history.undoDepth).toBe(depth);
  expect(getWorkbookNoteReadModel(s.snapshot()).options.map(o=>[o.id,o.enabled])).toEqual([["note.view",true],["note.edit",false],["note.delete",false]]);
  s.goTo("A2");const before=s.snapshot();expect((await s.pasteText("80\t90")).status).toBe("rejected");expect(s.snapshot()).toBe(before);
  s.copySelection();s.goTo("B2");const rich=s.snapshot();expect((await s.pasteClipboard()).status).toBe("rejected");expect(s.snapshot()).toBe(rich);
  s.goTo("A2:B2");const fill=s.snapshot();expect((await s.fillSelection({kind:"copy",direction:"right"})).status).toBe("rejected");expect(s.snapshot()).toBe(fill);
  expect((await s.clearSelection("content")).status).toBe("rejected");expect((await s.clearSelection("all")).status).toBe("rejected");
  s.goTo("A2");expect((await s.formatSelection({italic:true})).status).toBe("rejected");expect((await s.clearSelection("formatting")).status).toBe("rejected");
  expect((await s.execute({kind:"sheet.spliceAxis",sheetId,axis:"row",operation:"insert",index:2,count:1})).status).toBe("rejected");expect((await s.clearSelection("content")).status).toBe("committed");
  await s.execute(command(s.snapshot(),{kind:"unprotect"}));await protect(s,{...defaults,formatCells:true,editObjects:true,insertRows:true});expect((await s.formatSelection({italic:true})).status).toBe("committed");
  s.goTo("B2");expect((await s.execute(getWorkbookNoteReadModel(s.snapshot(),{author:"Other",text:"Allowed note edit"}).command!)).status).toBe("committed");expect(s.snapshot().workbook.cell(sheetId,formula)?.note).toEqual({author:"Ada",text:"Allowed note edit"});
  expect((await s.execute({kind:"sheet.spliceAxis",sheetId,axis:"row",operation:"insert",index:5,count:1})).status).toBe("committed");expect((await s.execute({kind:"sheet.spliceAxis",sheetId,axis:"column",operation:"delete",index:5,count:1})).status).toBe("rejected");
 }finally{s.dispose();}
});
it("publishes only approved permissions and guarded selection commands in the finder",async()=>{
 const s=create();try{
  expect(WORKBOOK_PROTECTION_PERMISSIONS).toHaveLength(11);expect(WORKBOOK_PROTECTION_PERMISSIONS).not.toContain("autoFilter");expect(WORKBOOK_PROTECTION_PERMISSIONS).not.toContain("selectLockedCells");
  const options=getWorkbookCommandCatalogReadModel(s.snapshot()).items.filter(i=>["lock-cells","unlock-cells"].includes(i.id));expect(options).toHaveLength(2);
  expect((await s.execute(options.find(i=>i.id==="unlock-cells")!.command!)).status).toBe("committed");expect(locks(s.snapshot())).toBe("unlocked");await protect(s);
  expect(getWorkbookCommandCatalogReadModel(s.snapshot()).items.filter(i=>["lock-cells","unlock-cells"].includes(i.id)).map(i=>i.enabled)).toEqual([false,false]);
 }finally{s.dispose();}
});

it("reports read limits as unavailable and rejects lock materialization without changing history",async()=>{
 const s=createWorkbookSession({rows:12,cols:8,calculationLimits:{maxCellReads:1}},()=>{});try{
  s.goTo("A1:B2");const before=s.snapshot();expect(locks(before)).toBe("unavailable");
  expect(await s.execute(command(before,{kind:"lockCells",locked:false}))).toMatchObject({status:"rejected",code:"calculationLimit"});
  expect(s.snapshot().workbook).toBe(before.workbook);expect(s.snapshot().history).toEqual(before.history);
 }finally{s.dispose();}
});

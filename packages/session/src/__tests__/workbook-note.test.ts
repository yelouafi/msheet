import {expect,it} from "vitest";
import {createWorkbookSession,loadWorkbookSession} from "../workbook-session";
import {getWorkbookNoteReadModel} from "../workbook-note";
import {getWorkbookContextMenuReadModel} from "../workbook-context-menu";
import {getWorkbookCommandCatalogReadModel} from "../workbook-command-catalog";
const point = {row:0,col:0}, sheetId="sheet-1";
const model = (session:ReturnType<typeof createWorkbookSession>,text="First\n<b>plain</b>",author="Ada") => getWorkbookNoteReadModel(session.snapshot(),{author,text});
it("authors formula and blank-cell notes without replacing content, format, links or calculation; exact one-step history",async()=>{
  const session=createWorkbookSession({},()=>{});
  try {
    await session.execute({kind:"cells.write",sheetId,writes:[{...point,input:"=2+3"}]});
    await session.execute({kind:"cells.format",sheetId,writes:[{...point,format:{bold:true}}]});
    await session.execute({kind:"cells.annotate",sheetId,writes:[{...point,hyperlink:{kind:"external",target:"https://example.com"}}]});
    const before=session.snapshot().workbook.document(), depth=session.snapshot().history.undoDepth;
    expect((await session.execute(model(session).command!)).status).toBe("committed");
    expect(session.snapshot().history.undoDepth).toBe(depth+1);
    expect(session.snapshot().workbook.cell(sheetId,point)).toMatchObject({input:"=2+3",value:{kind:"number",value:5},note:{author:"Ada",text:"First\n<b>plain</b>"}});
    expect(session.snapshot().workbook.format(sheetId,point).format?.bold).toBe(true);
    expect(session.snapshot().workbook.cell(sheetId,point)?.hyperlink).toEqual({kind:"external",target:"https://example.com"});
    expect(session.snapshot().workbook.document().results.cells).toEqual(before.results.cells);
    expect(session.snapshot().workbook.document().results.formulaEvaluations).toEqual(before.results.formulaEvaluations);
    await session.undo();expect(session.snapshot().workbook.document()).toEqual(before);
    await session.redo();expect(model(session).note?.author).toBe("Ada");
    expect((await session.execute(model(session,"Edited","Imposter").command!)).status).toBe("committed");
    expect(model(session).note).toEqual({author:"Ada",text:"Edited"});
    session.goTo("C4");expect((await session.execute(model(session,"", "msheet").command!)).status).toBe("committed");
    expect(session.snapshot().workbook.cell(sheetId,{row:3,col:2})).toMatchObject({input:"",value:null,note:{author:"msheet",text:""}});
    expect(getWorkbookContextMenuReadModel(session.snapshot(),"cell").sections.find(s=>s.id==="note")?.items.map(i=>i.id)).toEqual(["note.view","note.edit","note.delete"]);
    expect(getWorkbookCommandCatalogReadModel(session.snapshot()).items.find(i=>i.id==="delete-note")?.enabled).toBe(true);
    const loaded=loadWorkbookSession(session.snapshot().workbook.document(),{},()=>{});
    expect(loaded.status).toBe("loaded");if(loaded.status!=="loaded")throw Error(loaded.message);
    try {loaded.session.goTo("C4");expect(model(loaded.session).note).toEqual({author:"msheet",text:""});}
    finally{loaded.session.dispose();}
    await session.execute(getWorkbookNoteReadModel(session.snapshot()).removeCommand!);
    expect(session.snapshot().workbook.cell(sheetId,{row:3,col:2})).toBeUndefined();
    await session.undo();expect(model(session).note?.text).toBe("");
  }finally{session.dispose();}
});
it("rejects stale/changed targets and invalid authors without history or earlier writes",async()=>{
  const session=createWorkbookSession({},()=>{});
  try {
    expect(model(session,"x"," ").command).toBeNull();
    const command=model(session).command!;session.goTo("B2");
    expect(await session.execute(command)).toMatchObject({status:"rejected",code:"notActiveCell"});
    session.goTo("A1");await session.execute({kind:"sheet.spliceAxis",sheetId,axis:"row",operation:"insert",index:0,count:1});
    const before=session.snapshot();expect(await session.execute(command)).toMatchObject({status:"rejected",code:"staleRevision"});
    expect(session.snapshot().workbook).toBe(before.workbook);expect(session.snapshot().history).toEqual(before.history);
    session.beginEdit("unfinished");expect(model(session).editEnabled).toBe(false);session.cancelEdit();
    expect(model(session).target.row).toBe(1);
  }finally{session.dispose();}
});

it("keeps threaded data separate, preserves coexistence, and enforces protection without hiding readable notes",async()=>{
  const session=createWorkbookSession({},()=>{});
  const thread={persons:[{id:"11111111-1111-4111-8111-111111111111",displayName:"Reviewer"}],comments:[{id:"22222222-2222-4222-8222-222222222222",personId:"11111111-1111-4111-8111-111111111111",createdAt:"2026-10-20T10:00:00.000Z",text:"Thread only"}]};
  try {
    await session.execute({kind:"cells.annotate",sheetId,writes:[{...point,commentThread:thread}]});
    const blocked=model(session).command;expect(blocked).toBeNull();expect(model(session).reason).toBe("threaded");
    const before=session.snapshot();
    expect(await session.execute({kind:"session.editNote",sheetId,...point,expectedRevision:before.workbook.revision,draft:{author:"Ada",text:"No conversion"}})).toMatchObject({status:"rejected",code:"threaded"});
    expect(session.snapshot().workbook).toBe(before.workbook);
    await session.execute({kind:"cells.annotate",sheetId,writes:[{...point,note:{author:"Original",text:"Legacy note"}}]});
    await session.execute(model(session,"Edited","Other").command!);
    expect(session.snapshot().workbook.cell(sheetId,point)).toMatchObject({note:{author:"Original",text:"Edited"},commentThread:thread});
    await session.execute(getWorkbookNoteReadModel(session.snapshot()).removeCommand!);
    expect(session.snapshot().workbook.cell(sheetId,point)?.commentThread).toEqual(thread);
    await session.undo();expect(model(session).note?.text).toBe("Edited");
    const document=JSON.parse(JSON.stringify(session.snapshot().workbook.document()));
    const {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS:permissions}=await import("@msheet/core/protection");
    document.sheets[sheetId].protection={permissions};
    const loaded=loadWorkbookSession(document,{},()=>{});expect(loaded.status).toBe("loaded");if(loaded.status!=="loaded")throw Error(loaded.message);
    try {
      expect(model(loaded.session).reason).toBe("protected");
      expect(getWorkbookNoteReadModel(loaded.session.snapshot()).options.map(i=>({id:i.id,enabled:i.enabled}))).toEqual([{id:"note.view",enabled:true},{id:"note.edit",enabled:false},{id:"note.delete",enabled:false}]);
      expect(loaded.session.snapshot().workbook.cell(sheetId,point)?.commentThread).toEqual(thread);
    }finally{loaded.session.dispose();}
  }finally{session.dispose();}
});

it("retains note ownership through rich copy, cut/move, sorting, both axis edits, and rejected placement",async()=>{
  const session=createWorkbookSession({rows:12,cols:8},()=>{});
  const note={author:"Ada",text:"Moves with 2"};
  const at=(row:number,col=0)=>session.snapshot().workbook.cell(sheetId,{row,col})?.note;
  try {
    await session.pasteText("2\n1");session.goTo("A1");await session.execute(model(session,note.text,note.author).command!);
    session.copySelection();session.goTo("C1");expect((await session.pasteClipboard()).status).toBe("committed");expect(at(0,2)).toEqual(note);
    session.cutSelection();session.goTo("D2");expect((await session.pasteClipboard()).status).toBe("committed");expect(at(0,2)).toBeUndefined();expect(at(1,3)).toEqual(note);
    await session.execute({kind:"range.sort",sheetId,range:{start:point,end:{row:1,col:0}},hasHeaders:false,keys:[{kind:"value",col:0,order:"asc"}]});
    expect(at(0)).toBeUndefined();expect(at(1)).toEqual(note);
    await session.execute({kind:"sheet.spliceAxis",sheetId,axis:"row",operation:"insert",index:0,count:1});expect(at(2)).toEqual(note);
    await session.execute({kind:"sheet.spliceAxis",sheetId,axis:"column",operation:"insert",index:0,count:1});expect(at(2,1)).toEqual(note);
    await session.execute({kind:"sheet.spliceAxis",sheetId,axis:"row",operation:"delete",index:0,count:1});
    await session.execute({kind:"sheet.spliceAxis",sheetId,axis:"column",operation:"delete",index:0,count:1});expect(at(1)).toEqual(note);
    session.goTo("A2");session.copySelection();
    await session.execute({kind:"cells.merge",sheetId,range:{start:{row:5,col:0},end:{row:5,col:1}},mode:"all",coveredContent:"reject"});session.goTo("A6");
    const before=session.snapshot();expect((await session.pasteClipboard()).status).toBe("rejected");expect(session.snapshot()).toBe(before);expect(at(1)).toEqual(note);
    session.goTo("A2");const unchanged=session.snapshot().history;
    expect((await session.execute(model(session,note.text,note.author).command!)).status).toBe("unchanged");expect(session.snapshot().history).toEqual(unchanged);
  }finally{session.dispose();}
});

it("rejects queued navigation and preserves the annotation-only protection permission",async()=>{
  const session=createWorkbookSession({},()=>{});
  try {
    const command=model(session).command!,pending=session.execute(command);session.goTo("B2");
    expect(await pending).toMatchObject({status:"rejected",code:"notActiveCell"});expect(session.snapshot().history.undoDepth).toBe(0);
    session.goTo("A1");const before=session.snapshot();
    expect(await session.execute({...model(session).command!,draft:{author:" ",text:"Invalid author"}})).toMatchObject({status:"rejected",code:"invalidNote"});
    expect(session.snapshot().workbook).toBe(before.workbook);expect(session.snapshot().history).toEqual(before.history);
    const document=JSON.parse(JSON.stringify(before.workbook.document()));
    const {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS:permissions}=await import("@msheet/core/protection");
    document.sheets[sheetId].protection={permissions:{...permissions,editObjects:true}};
    const loaded=loadWorkbookSession(document,{},()=>{});expect(loaded.status).toBe("loaded");if(loaded.status!=="loaded")throw Error(loaded.message);
    try {
      expect(model(loaded.session).editEnabled).toBe(true);
      expect((await loaded.session.execute(model(loaded.session).command!)).status).toBe("committed");
      expect(model(loaded.session).note?.author).toBe("Ada");
    }finally{loaded.session.dispose();}
  }finally{session.dispose();}
});

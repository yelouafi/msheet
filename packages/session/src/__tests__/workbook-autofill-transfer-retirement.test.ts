import {presentCellFormat} from "@msheet/core/cell-format";
import {expect, it, vi} from "vitest";
import {getCellBorderStyle} from "@msheet/core/borders";
import type {CellCommentThread} from "@msheet/core/types";
vi.mock("../SpreadsheetSession",()=>{throw Error("Use current session");});
import {createWorkbookSession, getWorkbookAutofillReadModel, loadWorkbookSession} from "../runtime";
const THREAD: CellCommentThread = {
  persons: [{
    id: "11111111-1111-4111-8111-111111111111",
    displayName: "Ada",
  }],
  comments: [{
    id: "22222222-2222-4222-8222-222222222222",
    personId: "11111111-1111-4111-8111-111111111111",
    createdAt: "2026-08-22T00:00:00.000Z",
    text: "Autofill copy",
  }],
};

it.each([false,true])("transfers autofill metadata with series=%s",async series=>{
  const session=createWorkbookSession({rows:8,cols:4},error=>{throw error;});
  const sheetId="sheet-1", origin={row:0,col:0}, target={row:series?2:1,col:0};
  try {
    await session.execute({kind:"cells.write",sheetId,writes:series?[{...origin,input:"1"},{row:1,col:0,input:"2"},{...target,input:"destination"}]:[{...origin,input:"label"},{...target,input:"destination"}]});
    if(!series)await session.execute({kind:"cells.format",sheetId,writes:[{...origin,format:{bold:true,locked:false,hiddenFormula:true}}]});
    const annotation={hyperlink:{kind:"external" as const,target:series?"https://example.test/destination":"https://example.test/source"},note:{author:series?"Destination":"Ada",text:series?"Keep me":"Source note"},commentThread:THREAD};
    await session.execute({kind:"cells.annotate",sheetId,writes:[{...(series?target:origin),...annotation},...(!series?[{...target,note:{author:"Destination",text:"Replace me"}}]:[])]});
    const color=series?"#16a34a":"#ef4444";
    await session.execute({kind:"cells.borders",sheetId,writes:[{...origin,side:"top",style:{color,width:2,lineStyle:"solid"}},...(!series?[{...target,side:"right" as const,style:{color:"#2563eb",width:1,lineStyle:"dashed" as const}}]:[])]});
    await session.execute({kind:"conditionalFormat.create",sheetId,definition:{ranges:[{start:origin,end:{row:series?1:0,col:0}}],condition:{type:"formula",formula:series?"=A1>0":'=A1="label"'},format:series?{bgColor:"#dcfce7"}:{bold:true}}});
    if(!series)await session.execute({kind:"conditionalFormat.create",sheetId,definition:{ranges:[{start:target,end:target}],condition:{type:"formula",formula:"=FALSE"},format:{italic:true}}});
    session.select(sheetId,{activeCell:origin,ranges:[{start:origin,end:{row:series?1:0,col:0}}]});const before=session.snapshot();
    expect((await session.execute({...getWorkbookAutofillReadModel(before)!.command,target})).status).toBe("committed");
    const after=session.snapshot(), cell=after.workbook.cell(sheetId,target)!;
    expect(cell).toMatchObject({input:series?"3":"label",hyperlink:annotation.hyperlink,note:annotation.note,...(!series?{format:{bold:true,locked:false,hiddenFormula:true}}:{})});
    if(series)expect(cell.commentThread).toEqual(THREAD);
    else {
      expect(cell.commentThread?.persons).toEqual(THREAD.persons);
      expect(cell.commentThread?.comments[0]).toMatchObject({personId:THREAD.comments[0].personId,createdAt:THREAD.comments[0].createdAt,text:"Autofill copy"});
      expect(cell.commentThread?.comments[0].id).not.toBe(THREAD.comments[0].id);
      expect(Object.isFrozen(cell.commentThread)).toBe(true);
      expect(after.workbook.cell(sheetId,origin)?.commentThread).toEqual(THREAD);
    }
    expect(getCellBorderStyle(after.workbook.sheet(sheetId).borderEdges,target.row,0,"top")).toMatchObject({color,width:2,lineStyle:"solid"});
    expect(getCellBorderStyle(after.workbook.sheet(sheetId).borderEdges,target.row,0,"right")).toBeUndefined();
    expect(after.workbook.sheet(sheetId).conditionalFormats?.filter(rule=>rule.ranges.some(range=>range.start.row===target.row))).toMatchObject([{ranges:[{start:target,end:target}],condition:{type:"formula",formula:series?"=A1>0":'=A1="label"'},format:series?{bgColor:"#dcfce7"}:{bold:true}}]);
    expect(after.history.undoDepth).toBe(before.history.undoDepth+1);
    await session.undo();expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await session.redo();expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
    const loaded=loadWorkbookSession(after.workbook.document(),{},error=>{throw error;});expect(loaded.status).toBe("loaded");if(loaded.status!=="loaded")throw Error(loaded.message);
    try{expect(loaded.session.snapshot().workbook.document()).toEqual(after.workbook.document());}finally{loaded.session.dispose();}
    // Retained formula bindings must follow the destination, not the unchanged donor.
    if(!series)await session.execute({kind:"cells.format",sheetId,writes:[{...target,format:{bold:false}}]});
    expect(presentCellFormat(session.snapshot().workbook.format(sheetId,target).format)).toMatchObject(series?{bgColor:"#dcfce7"}:{bold:true});
    await session.execute({kind:"cells.edit",sheetId,...target,input:series?"0":"different"});
    if(series)expect(presentCellFormat(session.snapshot().workbook.format(sheetId,target).format)?.bgColor).toBeUndefined();
    else expect(presentCellFormat(session.snapshot().workbook.format(sheetId,target).format)?.bold).toBe(false);
  } finally {session.dispose();}
});

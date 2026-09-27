import {afterEach, expect, it, vi} from "vitest";
vi.mock("@msheet/workbook",()=>{throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession",()=>{throw Error("Use current session");});
import {createWorkbookSession, getWorkbookAutofillReadModel, loadWorkbookSession, type WorkbookSession} from "../runtime";
const sheetId="sheet-1", sessions:WorkbookSession[]=[];
const range=(start:number,end=start,col=0)=>({start:{row:start,col},end:{row:end,col}});
function setup(rows=20){const session=createWorkbookSession({rows,cols:6},error=>{throw error;});sessions.push(session);return session;}
afterEach(()=>{for(const session of sessions.splice(0)) session.dispose();});
async function seeds(session:WorkbookSession){expect((await session.execute({kind:"cells.write",sheetId,writes:[{row:0,col:0,input:"1"},{row:1,col:0,input:"2"}]})).status).toBe("committed");}
async function list(session:WorkbookSession,start:number,end:number,values:string[],allowBlank=false){expect((await session.execute({kind:"dataValidation.create",sheetId,definition:{ranges:[range(start,end)],condition:{kind:"list",source:{kind:"literal",values}},allowBlank,invalidBehavior:"reject"}})).status).toBe("committed");}
function select(session:WorkbookSession,end=1){session.select(sheetId,{activeCell:{row:0,col:0},ranges:[range(0,end)]});}
function fill(session:WorkbookSession,row:number){const model=getWorkbookAutofillReadModel(session.snapshot());expect(model).not.toBeNull();return session.execute({...model!.command,target:{row,col:0}});}
async function history(session:WorkbookSession,before:ReturnType<WorkbookSession["snapshot"]>){const after=session.snapshot();expect(after.history.undoDepth).toBe(before.history.undoDepth+1);await session.undo();expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());expect(session.snapshot().selection).toEqual(before.selection);await session.redo();expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());expect(session.snapshot().selection).toEqual(after.selection);const loaded=loadWorkbookSession(after.workbook.document(),{},error=>{throw error;});expect(loaded.status).toBe("loaded");if(loaded.status!=="loaded")throw Error(loaded.message);try{expect(loaded.session.snapshot().workbook.document()).toEqual(after.workbook.document());}finally{loaded.session.dispose();}}
it("tiles partial validation coverage and clears uncovered destination rules",async()=>{
  const session=setup();await seeds(session);
  await session.execute({kind:"cells.write",sheetId,writes:[1,3,5].map((value,row)=>({row,col:5,input:String(value)}))});
  const source={kind:"range" as const,sheetId,range:range(0,2,5)};
  expect((await session.execute({kind:"dataValidation.create",sheetId,definition:{ranges:[range(0)],condition:{kind:"list",source},allowBlank:false,invalidBehavior:"reject"}})).status).toBe("committed");
  await list(session,2,5,["old"],true);select(session);const before=session.snapshot();
  expect((await fill(session,5)).status).toBe("committed");
  expect([2,3,4,5].map(row=>session.snapshot().workbook.cell(sheetId,{row,col:0})?.value)).toEqual([3,4,5,6].map(value=>({kind:"number",value})));
  for(const row of [2,4])expect(session.snapshot().workbook.dataValidation(sheetId,{row,col:0})?.rule.condition).toEqual({kind:"list",source});
  for(const row of [3,5])expect(session.snapshot().workbook.dataValidation(sheetId,{row,col:0})).toBeNull();
  await history(session,before);
});
it("publishes one complete 5000-row validated fill and records one history entry",async()=>{
  const session=setup(5000);await session.execute({kind:"cells.write",sheetId,writes:[{row:0,col:0,input:"1"}]});await list(session,0,0,["1"]);select(session,0);
  const before=session.snapshot(), published=new Set<ReturnType<WorkbookSession["snapshot"]>["workbook"]>();
  const unsubscribe=session.subscribe(snapshot=>{if(snapshot.workbook!==before.workbook)published.add(snapshot.workbook);});
  expect((await fill(session,4999)).status).toBe("committed");unsubscribe();
  expect(published.size).toBe(1);
  expect(session.snapshot().workbook.document().sheets[sheetId].dataValidationRules).toHaveLength(2);
  for(const workbook of published){expect(workbook.cell(sheetId,{row:4999,col:0})?.input).toBe("1");expect(workbook.dataValidation(sheetId,{row:4999,col:0})?.rule.ranges).toEqual([range(1,4999)]);}
  await history(session,before);
});
it("rejects an invalid series without changing destination cells, validation, selection or history",async()=>{
  const session=setup();await seeds(session);
  expect((await session.execute({kind:"dataValidation.create",sheetId,definition:{ranges:[range(0,1)],allowBlank:false,invalidBehavior:"reject",condition:{kind:"number",mode:"wholeNumber",operator:"lessThan",operand:{kind:"literal",value:3}}}})).status).toBe("committed");
  await session.execute({kind:"cells.write",sheetId,writes:[{row:2,col:0,input:"keep"}]});await list(session,2,3,["keep"],true);select(session);const before=session.snapshot();
  expect(await fill(session,3)).toMatchObject({status:"rejected",code:"dataValidation"});
  expect(session.snapshot().workbook).toBe(before.workbook);expect(session.snapshot().history).toEqual(before.history);expect(session.snapshot().selection).toEqual(before.selection);
  expect(session.snapshot().workbook.cell(sheetId,{row:2,col:0})?.input).toBe("keep");expect(session.snapshot().workbook.cell(sheetId,{row:3,col:0})).toBeUndefined();
});
it("undoes and redoes autofilled cells and validation as one operation",async()=>{
  const session=setup();await seeds(session);await list(session,0,1,["1","2","3","4"]);select(session);const before=session.snapshot();
  expect((await fill(session,3)).status).toBe("committed");
  for(const row of [2,3]){expect(session.snapshot().workbook.cell(sheetId,{row,col:0})?.value).toEqual({kind:"number",value:row+1});expect(session.snapshot().workbook.dataValidation(sheetId,{row,col:0})?.rule.condition).toMatchObject({kind:"list"});}
  await history(session,before);
});

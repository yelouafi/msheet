import {afterEach, expect, it, vi} from "vitest";
import {FORMULA_FUNCTION_PACK as logical} from "@msheet/formula-pack-logical";
import {normalizeBounds} from "@msheet/core/bounds";
vi.mock("@msheet/workbook",()=>{throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession",()=>{throw Error("Use current session");});
import {createWorkbookSession, getWorkbookAutofillReadModel, loadWorkbookSession, type WorkbookSession} from "../runtime";
const sheetId="sheet-1", sessions:WorkbookSession[]=[];
function setup(){const session=createWorkbookSession({rows:20,cols:10,formulaFunctionPacks:[logical]},error=>{throw error;});sessions.push(session);return session;}
afterEach(()=>{for(const session of sessions.splice(0))session.dispose();});
async function history(session:WorkbookSession,before:ReturnType<WorkbookSession["snapshot"]>){
  const after=session.snapshot();expect(after.history.undoDepth).toBe(before.history.undoDepth+1);
  await session.undo();expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());expect(session.snapshot().selection).toEqual(before.selection);
  await session.redo();expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());expect(session.snapshot().selection).toEqual(after.selection);
  const loaded=loadWorkbookSession(after.workbook.document(),{formulaFunctionPacks:[logical]},error=>{throw error;});expect(loaded.status).toBe("loaded");if(loaded.status!=="loaded")throw Error(loaded.message);
  try{expect(loaded.session.snapshot().workbook.document()).toEqual(after.workbook.document());}finally{loaded.session.dispose();}
}
it.each([
  ["up",{row:2,col:4},"=AND(E3=$J$1,Gate=$J$1)",{row:2,col:4}],
  ["down",{row:6,col:4},"=AND(E6=$J$1,Gate=$J$1)",{row:5,col:4}],
  ["left",{row:4,col:2},"=AND(C5=$J$1,Gate=$J$1)",{row:4,col:2}],
  ["right",{row:4,col:6},"=AND(F5=$J$1,Gate=$J$1)",{row:4,col:5}],
] as const)("tiles validation %s preserving absolute and named references",async (_direction,target,formula,formulaAnchor)=>{
  const session=setup(), origin={row:4,col:4}, gate={row:0,col:9};
  await session.execute({kind:"cells.write",sheetId,writes:[{...gate,input:"1"},{...origin,input:"1"}]});
  expect((await session.execute({kind:"name.setRange",name:"Gate",sheetId,start:gate,end:gate})).status).toBe("committed");
  expect((await session.execute({kind:"dataValidation.create",sheetId,definition:{ranges:[{start:origin,end:origin}],condition:{kind:"customFormula",formula:"=AND(E5=$J$1,Gate=$J$1)",formulaAnchor:origin},allowBlank:false,invalidBehavior:"reject"}})).status).toBe("committed");
  const bounds=normalizeBounds({start:target,end:target.row===4?{row:4,col:target.col<4?3:5}:{row:target.row<4?3:5,col:4}}), extension={start:bounds.topLeft,end:bounds.bottomRight};
  expect((await session.execute({kind:"dataValidation.create",sheetId,definition:{ranges:[extension],condition:{kind:"list",source:{kind:"literal",values:["old"]}},allowBlank:true,invalidBehavior:"reject"}})).status).toBe("committed");
  session.select(sheetId,{activeCell:origin,ranges:[{start:origin,end:origin}]});const before=session.snapshot();
  expect((await session.execute({...getWorkbookAutofillReadModel(before)!.command,target})).status).toBe("committed");
  expect(session.snapshot().workbook.cell(sheetId,target)?.input).toBe("1");
  expect(session.snapshot().workbook.dataValidation(sheetId,target)?.rule).toMatchObject({ranges:[extension],condition:{kind:"customFormula",formula,formulaAnchor}});
  await history(session,before);const valid=session.snapshot();
  expect(await session.execute({kind:"cells.edit",sheetId,...target,input:"2"})).toMatchObject({status:"rejected",code:"dataValidation"});
  expect(session.snapshot().workbook).toBe(valid.workbook);expect(session.snapshot().history).toEqual(valid.history);
});
it.each(["row","col"] as const)("preserves valid %s tile references alongside broken boundary references",async axis=>{
  const session=setup(), coord=(index:number)=>axis==="row"?{row:index,col:0}:{row:0,col:index};
  await session.execute({kind:"cells.write",sheetId,writes:[3,5].map(index=>({...coord(index),input:"1"}))});
  const origin=coord(5), formula=axis==="row"?"=AND(A6=1,A4=1)":"=AND(F1=1,D1=1)";
  expect((await session.execute({kind:"dataValidation.create",sheetId,definition:{ranges:[{start:origin,end:origin}],condition:{kind:"customFormula",formula,formulaAnchor:origin},allowBlank:false,invalidBehavior:"reject"}})).status).toBe("committed");
  session.select(sheetId,{activeCell:origin,ranges:[{start:origin,end:origin}]});const before=session.snapshot();
  expect((await session.execute({...getWorkbookAutofillReadModel(before)!.command,target:coord(0)})).status).toBe("committed");
  const workbook=session.snapshot().workbook;
  // Current rules retain a per-cell formula binding rather than splitting at #REF.
  expect(workbook.document().sheets[sheetId].dataValidationRules).toHaveLength(2);
  const copied=workbook.dataValidation(sheetId,coord(1))!.rule;
  expect(copied.ranges).toEqual([{start:coord(0),end:coord(4)}]);
  expect(copied.condition.kind==="customFormula"?copied.condition.formula:"").toContain("#REF!");
  expect(copied.formulaBindings).toMatchObject([{bindings:[{
    basis:{formula,anchor:origin},range:{start:coord(0),end:coord(4)},
    transforms:[{kind:"copy",axis,sourceIndex:5}],
  }]}]);
  await history(session,before);const valid=session.snapshot();
  expect(await session.execute({kind:"cells.edit",sheetId,...coord(4),input:"2"})).toMatchObject({status:"rejected",code:"dataValidation"});
  expect(session.snapshot().workbook).toBe(valid.workbook);expect(session.snapshot().history).toEqual(valid.history);expect(session.snapshot().workbook.cell(sheetId,coord(4))?.input).toBe("1");
  for(const index of [2,3,4]) {
    expect(await session.execute({kind:"cells.edit",sheetId,...coord(index),input:"2"})).toMatchObject({status:"rejected",code:"dataValidation"});
    expect(await session.execute({kind:"cells.edit",sheetId,...coord(index),input:"1.0"})).toMatchObject({status:"committed"});
  }
});
it("shifts relative cell formulas and expands selection downward",async()=>{
  const session=setup(), origin={row:0,col:1}, target={row:2,col:1};
  await session.execute({kind:"cells.write",sheetId,writes:[...[10,20,30].map((value,row)=>({row,col:0,input:String(value)})),{...origin,input:"=A1"}]});
  session.select(sheetId,{activeCell:origin,ranges:[{start:origin,end:origin}]});const before=session.snapshot();
  expect((await session.execute({...getWorkbookAutofillReadModel(before)!.command,target})).status).toBe("committed");
  for(const row of [1,2])expect(session.snapshot().workbook.cell(sheetId,{row,col:1})).toMatchObject({input:`=A${row+1}`,value:{kind:"number",value:(row+1)*10}});
  expect(session.snapshot().selection.ranges).toEqual([{start:origin,end:target}]);await history(session,before);
});
it("rebases numeric validation operands across repeated tiles",async()=>{
  const session=setup(), origin={row:0,col:0}, end={row:1,col:0};
  await session.execute({kind:"cells.write",sheetId,writes:[{...origin,input:"1"},{...end,input:"2"},...[0,1,2,3].map((value,row)=>({row,col:1,input:String(value)})),{row:0,col:2,input:"10"}]});
  expect((await session.execute({kind:"dataValidation.create",sheetId,definition:{ranges:[{start:origin,end}],condition:{kind:"number",mode:"decimal",operator:"between",operand:{kind:"formula",formula:"=B1"},operand2:{kind:"formula",formula:"=$C$1"},formulaAnchor:origin},allowBlank:false,invalidBehavior:"reject"}})).status).toBe("committed");
  session.select(sheetId,{activeCell:origin,ranges:[{start:origin,end}]});const before=session.snapshot();
  expect((await session.execute({...getWorkbookAutofillReadModel(before)!.command,target:{row:3,col:0}})).status).toBe("committed");
  expect(session.snapshot().workbook.dataValidation(sheetId,{row:2,col:0})?.rule.condition).toEqual({kind:"number",mode:"decimal",operator:"between",operand:{kind:"formula",formula:"=B3"},operand2:{kind:"formula",formula:"=$C$1"},formulaAnchor:{row:2,col:0}});
  for(const row of [2,3])expect(session.snapshot().workbook.cell(sheetId,{row,col:0})?.value).toEqual({kind:"number",value:row+1});
  await history(session,before);
  for(const row of [2,3])for(const input of ["0","11"])expect(await session.execute({kind:"cells.edit",sheetId,row,col:0,input})).toMatchObject({status:"rejected",code:"dataValidation"});
});
it("reanchors a clipped upward validation tile inside the worksheet",async()=>{
  const session=setup(), origin={row:1,col:0}, end={row:3,col:0}, target={row:0,col:0};
  await session.execute({kind:"cells.write",sheetId,writes:[{row:0,col:5,input:"1"},...[1,2,3].map(row=>({row,col:0,input:"1"}))]});
  expect((await session.execute({kind:"dataValidation.create",sheetId,definition:{ranges:[{start:origin,end}],condition:{kind:"customFormula",formula:"=A2=$F$1",formulaAnchor:origin},allowBlank:false,invalidBehavior:"reject"}})).status).toBe("committed");
  session.select(sheetId,{activeCell:origin,ranges:[{start:origin,end}]});const before=session.snapshot();
  expect((await session.execute({...getWorkbookAutofillReadModel(before)!.command,target})).status).toBe("committed");
  expect(session.snapshot().workbook.cell(sheetId,target)?.input).toBe("1");
  expect(session.snapshot().workbook.dataValidation(sheetId,target)?.rule.condition).toEqual({kind:"customFormula",formula:"=A1=$F$1",formulaAnchor:target});
  await history(session,before);
  expect(await session.execute({kind:"cells.edit",sheetId,...target,input:"2"})).toMatchObject({status:"rejected",code:"dataValidation"});
});

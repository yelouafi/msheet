import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Must use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Must use current session");});
import {createWorkbookSession, loadWorkbookSession, getWorkbookAutofillReadModel} from "../runtime";

it.each([
  {name:"integer", locale:"en-US", inputs:["1","2"], expected:["3","4","5"], value:5},
  {name:"decimal", locale:"en-US", inputs:["0.1","0.2"], expected:["0.3","0.4","0.5"], value:0.5},
  {name:"US dates", locale:"en-US", inputs:["1/1/2024","1/2/2024"], expected:["1/3/2024","1/4/2024","1/5/2024"], value:45296},
  {name:"GB dates", locale:"en-GB", inputs:["1/1/2024","2/1/2024"], expected:["3/1/2024","4/1/2024"], value:45295},
])("extends $name series with exact input, value and selection history", async ({locale, inputs, expected, value}) => {
  const session=createWorkbookSession({rows:20,cols:10,settings:{locale}},error=>{throw error;});
  const sheetId="sheet-1", start={row:0,col:0}, end={row:1,col:0};
  try {
    expect(await session.execute({kind:"cells.write",sheetId,writes:inputs.map((input,row)=>({row,col:0,input}))})).toMatchObject({status:"committed"});
    session.select(sheetId,{activeCell:start,ranges:[{start,end}]});
    const before=session.snapshot(), target={row:expected.length+1,col:0};
    const model=getWorkbookAutofillReadModel(before);
    expect(model).not.toBeNull();
    expect(await session.execute({...model!.command,target})).toMatchObject({status:"committed"});
    const after=session.snapshot();
    expect(expected.map((_,index)=>after.workbook.cell(sheetId,{row:index+2,col:0})?.input)).toEqual(expected);
    expect(after.workbook.cell(sheetId,target)?.value).toEqual({kind:"number",value});
    expect(after.selection.ranges).toEqual([{start,end:target}]);
    await session.undo();
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().selection).toEqual(before.selection);
    await session.redo();
    expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
    expect(session.snapshot().selection).toEqual(after.selection);
    const loaded=loadWorkbookSession(after.workbook.document(),{},error=>{throw error;});
    expect(loaded.status).toBe("loaded"); if(loaded.status!=="loaded") throw Error(loaded.message);
    const reopened=loaded.session;
    try {expect(reopened.snapshot().workbook.document()).toEqual(after.workbook.document());}
    finally {reopened.dispose();}
  } finally {session.dispose();}
});

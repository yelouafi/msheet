import {expect, it} from "vitest";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {readStoredCell} from "../internal/cell-store";
import type {AuthoredCell, WorkbookSettings} from "../model/workbook";
const sheetId="sheet-1";
it.each([
  {name:"date order", inputs:["2/1/2024","2/2/2024"], settings:{dateOrderPreference:"dmy"}, expected:["3/2/2024","4/2/2024"], values:[45325,45326]},
  {name:"numeric separators", inputs:["1.5","2.5"], settings:{locale:"fr-FR",decimalSeparator:","}, expected:["3,5","4,5"], values:[3.5,4.5]},
] satisfies {name:string;inputs:string[];settings:Partial<WorkbookSettings>;expected:string[];values:number[]}[])("autofill uses committed values after changing $name",async ({inputs,settings,expected,values})=>{
  const runtime=new WorkbookRuntime({rows:10,cols:5},error=>{throw error;});
  await runtime.execute({kind:"cells.write",sheetId,writes:inputs.map((input,row)=>({row,col:0,input}))});
  await runtime.execute({kind:"workbook.setSettings",settings});
  const before=runtime.read().state;
  const outcome=await runtime.execute({kind:"range.autofill",sheetId,source:{start:{row:0,col:0},end:{row:1,col:0}},target:{row:3,col:0}});
  expect(outcome.status).toBe("committed");
  for(let i=0;i<2;i++) {
    const stored=readStoredCell<AuthoredCell>(runtime.read().state.document.sheets[sheetId].cells,i+2,0);
    expect(stored.present && stored.value.content).toMatchObject({kind:"literal",input:expected[i],value:{kind:"number",value:values[i]}});
  }
  const after=runtime.read().state;
  if(outcome.status!=="committed") throw Error("Expected committed autofill");
  await runtime.restore(outcome.commit.history,"undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(outcome.commit.history,"redo"); expect(runtime.read().state).toBe(after);
});
it.each([
  {inputs:["'1","'2"]},
  {inputs:["2/1/2024","45324"]},
])("repeats text or mixed numeric/temporal lanes without inventing a series: %j",async ({inputs})=>{
  const runtime=new WorkbookRuntime({rows:10,cols:5},error=>{throw error;});
  await runtime.execute({kind:"cells.write",sheetId,writes:inputs.map((input,row)=>({row,col:0,input}))});
  await runtime.execute({kind:"workbook.setSettings",settings:{dateOrderPreference:"dmy",locale:"fr-FR",decimalSeparator:","}});
  const cells=runtime.read().state.document.sheets[sheetId].cells;
  const source=[0,1].map(row=>readStoredCell<AuthoredCell>(cells,row,0));
  expect((await runtime.execute({kind:"range.autofill",sheetId,source:{start:{row:0,col:0},end:{row:1,col:0}},target:{row:3,col:0}})).status).toBe("committed");
  for(let i=0;i<2;i++) expect(readStoredCell<AuthoredCell>(runtime.read().state.document.sheets[sheetId].cells,i+2,0)).toEqual(source[i]);
});

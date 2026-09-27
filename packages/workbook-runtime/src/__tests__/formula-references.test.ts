import { expect, it } from "vitest";
import { createWorkbookRuntime, CalculationLimitError } from "../index";
const sheetId = "sheet-1", cell = {row: 0, col: 0};

it("captures compact cross-sheet named areas and qualified worksheet scope", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Other"});
  expect((await runtime.execute({kind: "name.setFormula", sheetId, name: "Areas", baseCell: cell,
    refersTo: "=(Sheet1!$A$1:$A$1000000000,Other!$C$3)"})).status).toBe("committed");
  await runtime.execute({kind: "name.setRange", sheetId: "sheet-2", name: "Local", start: {row: 4, col: 2},
    scope: {kind: "worksheet", sheetId: "sheet-2"}});
  const before = runtime.snapshot();
  const refs = before.formulaReferences(sheetId, cell, "=Areas+Other!Local");
  expect(refs.map(ref => ref.sheet)).toEqual(["Sheet1", "Other", "Other"]);
  expect(refs[0].cells).toEqual([cell, {row: 999999999, col: 0}]);
  expect(refs[0].color).toBe(refs[1].color);
  expect(refs[2].cells[0]).toEqual({row: 4, col: 2});
  expect(Object.isFrozen(refs[0].cells[0])).toBe(true);
  await runtime.execute({kind: "name.remove", name: "Areas"});
  expect(before.formulaReferences(sheetId, cell, "=Areas+Other!Local")).toEqual(refs);
  expect(runtime.snapshot().formulaReferences(sheetId, cell, "=Areas")).toEqual([]);
});

it("handles full-sheet draft references and propagates exhausted resolver budgets", () => {
  const runtime = createWorkbookRuntime({}, () => {}), snapshot = runtime.snapshot();
  for (const input of ["=SUM(A1:XFD1048576)", "=SUM(A1:XFD1048576,"]) {
    expect(snapshot.formulaReferences(sheetId, cell, input)[0].cells).toEqual([cell, {row: 1048575, col: 16383}]);
  }
  expect(snapshot.formulaReferences(sheetId, cell, "plain text")).toEqual([]);
  expect(() => snapshot.formulaReferences(sheetId, {row: -1, col: 0}, "=A1")).toThrow(RangeError);
  const limited = createWorkbookRuntime({calculationLimits: {maxExpressionSteps: 25}}, () => {}).snapshot();
  expect(() => limited.formulaReferences(sheetId, cell, "='LongName'!Missing")).toThrow(CalculationLimitError);
  expect(limited.formulaReferences(sheetId, cell, "=A1")).toHaveLength(1);
});
it("clips structured highlights to visible table bounds without changing calculation semantics",async()=>{
  const runtime=createWorkbookRuntime({rows:10,cols:5},error=>{throw error;});
  try {
    await runtime.execute({kind:"cells.write",sheetId,writes:[{row:0,col:0,input:"Qty"},{row:1,col:0,input:"3"},{row:2,col:0,input:"7"}]});
    await runtime.execute({kind:"table.create",sheetId,name:"SalesData",start:cell,end:{row:2,col:0}});
    const shown=runtime.snapshot();
    expect(shown.formulaReferences(sheetId,cell,"=SalesData[#Headers]")).toHaveLength(1);
    await runtime.execute({kind:"table.setStyle",tableId:"table-1",options:{showHeaderRow:false}});
    const hidden=runtime.snapshot();
    expect(hidden.formulaReferences(sheetId,cell,"=[Qty]")).toEqual([]);
    expect(hidden.formulaReferences(sheetId,{row:1,col:0},"=SalesData[#All]+SalesData[#Headers]")).toMatchObject([{label:"SalesData[#All]",cells:[{row:1,col:0},{row:2,col:0}]}]);
    expect(hidden.formulaReferences(sheetId,{row:1,col:0},"=SalesData[#Headers]")).toEqual([]);
    expect(hidden.formulaReferences(sheetId,{row:1,col:0},"=[@Qty]")[0].cells).toEqual([{row:1,col:0},{row:1,col:0}]);
    await runtime.execute({kind:"cells.write",sheetId,writes:[{row:5,col:2,input:"=SalesData[[#Headers],[Qty]]"}]});
    expect(runtime.snapshot().cell(sheetId,{row:5,col:2})?.value).toBe("Qty");
    expect(shown.formulaReferences(sheetId,cell,"=SalesData[#Headers]")).toHaveLength(1);
  }finally{runtime.dispose();}
});

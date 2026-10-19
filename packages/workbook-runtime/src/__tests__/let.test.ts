import {expect,it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime,loadWorkbookRuntime} from "../index";
const sheetId="sheet-1",options={rows:20,cols:10,formulaFunctionPacks:FORMULA_FUNCTION_PACKS};

it("recalculates LET dependents, copies/fills relative references and strictly reloads",async()=>{
  const runtime=createWorkbookRuntime(options,error=>{throw error;});
  try {
    expect((await runtime.execute({kind:"cells.write",sheetId,writes:[
      {row:0,col:0,input:"2"},{row:1,col:0,input:"4"},{row:2,col:0,input:"6"},
      {row:0,col:1,input:"=LET(x,A1,x*3)"},{row:0,col:2,input:"=B1+1"},
      {row:5,col:1,input:"=LET(x,{1,2;3,4},x+x)"},{row:10,col:0,input:"=LET(x,A11,42)"},
    ]})).status).toBe("committed");
    const cell=(row:number,col:number)=>runtime.snapshot().cell(sheetId,{row,col});
    expect(cell(0,1)?.value).toEqual({kind:"number",value:6});
    expect(cell(0,2)?.value).toEqual({kind:"number",value:7});
    expect(cell(10,0)?.value).toEqual({kind:"number",value:42});
    expect(cell(6,2)?.value).toEqual({kind:"number",value:8});
    expect((await runtime.execute({kind:"range.fill",sheetId,range:{start:{row:0,col:1},end:{row:2,col:1}},options:{kind:"copy",direction:"down"}})).status).toBe("committed");
    expect(cell(2,1)?.input).toBe("=LET(x,A3,x*3)");expect(cell(2,1)?.value).toEqual({kind:"number",value:18});
    expect((await runtime.execute({kind:"range.copy",sourceSheetId:sheetId,sourceRange:{start:{row:0,col:1},end:{row:0,col:1}},targetSheetId:sheetId,targetStart:{row:3,col:1}})).status).toBe("committed");
    expect(cell(3,1)?.input).toBe("=LET(x,A4,x*3)");
    expect((await runtime.execute({kind:"cells.write",sheetId,writes:[{row:0,col:0,input:"5"}]})).status).toBe("committed");
    expect(cell(0,1)?.value).toEqual({kind:"number",value:15});expect(cell(0,2)?.value).toEqual({kind:"number",value:16});
    const after=runtime.snapshot().document();
    const loaded=loadWorkbookRuntime(after,options,error=>{throw error;});expect(loaded.status).toBe("loaded");
    if(loaded.status!=="loaded")throw Error(loaded.message);
    try{expect(loaded.runtime.snapshot().document()).toEqual(after);}finally{loaded.runtime.dispose();}
  }finally{runtime.dispose();}
});

it("retains volatile evaluation tracking and enforces per-formula resources inside LET",async()=>{
  const runtime=createWorkbookRuntime({...options,calculationLimits:{maxExpressionSteps:25,maxArrayCells:10}},()=>{});
  try{
    expect((await runtime.execute({kind:"cells.write",sheetId,writes:[
      {row:0,col:0,input:"=LET(x,RAND(),x-x)"},{row:0,col:1,input:"=LET(x,NOW(),x-x)"},
      {row:0,col:2,input:"=LET(x,SEQUENCE(100),x+x)"},{row:0,col:3,input:"=A1+1"},
    ]})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId,{row:0,col:0})?.value).toEqual({kind:"number",value:0});
    expect(runtime.snapshot().cell(sheetId,{row:0,col:1})?.value).toEqual({kind:"number",value:0});
    expect(runtime.snapshot().cell(sheetId,{row:0,col:2})?.value).toEqual({kind:"error",type:"#CALC!"});
    expect(runtime.snapshot().volatileDependentFormulas()).toEqual([{sheetId,row:0,col:0},{sheetId,row:0,col:1},{sheetId,row:0,col:3}]);
  }finally{runtime.dispose();}
});

// Excel16.114,2026-10-19,reference-compositions probe.
it("preserves single-cell LET reference identity for ordinary compositions",async()=>{
  const runtime=createWorkbookRuntime({...options,rows:20,cols:30},error=>{throw error;});
  try{
    expect((await runtime.execute({kind:"cells.write",sheetId,writes:[
      {row:1,col:25,input:"10"},{row:2,col:25,input:"20"},
      {row:0,col:0,input:"=LET(x,Z2,ROW(x))"},
      {row:0,col:1,input:"=LET(x,Z2,ISREF(x))"},
      {row:0,col:2,input:"=LET(x,Z2,SUM(OFFSET(x,1,0)))"},
      {row:0,col:3,input:"=LET(x,Z1,x)"},
    ]})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId,{row:0,col:0})?.value).toEqual({kind:"number",value:2});
    expect(runtime.snapshot().cell(sheetId,{row:0,col:1})?.value).toBe(true);
    expect(runtime.snapshot().cell(sheetId,{row:0,col:2})?.value).toEqual({kind:"number",value:20});
    expect(runtime.snapshot().cell(sheetId,{row:0,col:3})?.value).toEqual({kind:"number",value:0});
    expect((await runtime.execute({kind:"cells.write",sheetId,writes:[{row:2,col:25,input:"30"}]})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId,{row:0,col:2})?.value).toEqual({kind:"number",value:30});
  }finally{runtime.dispose();}
});

it("projects blank reference results as zero while preserving blank identity inside LET",async()=>{
  const runtime=createWorkbookRuntime(options,error=>{throw error;});
  try{
    expect((await runtime.execute({kind:"cells.write",sheetId,writes:[
      {row:0,col:0,input:"=LET(x,F1,x)"},{row:0,col:1,input:"=ISBLANK(A1)"},
      {row:0,col:2,input:"=ISBLANK(LET(x,F1,x))"},{row:0,col:3,input:"=LET(x,F1,COUNTA(x))"},
      {row:3,col:0,input:"=F1:F2"},{row:3,col:1,input:"=A5+1"},
    ]})).status).toBe("committed");
    const read=(row:number,col:number)=>runtime.snapshot().cell(sheetId,{row,col})?.value;
    expect(read(0,0)).toEqual({kind:"number",value:0});expect(read(0,1)).toBe(false);expect(read(0,2)).toBe(true);expect(read(0,3)).toEqual({kind:"number",value:0});
    expect(read(4,0)).toEqual({kind:"number",value:0});expect(read(3,1)).toEqual({kind:"number",value:1});
    expect((await runtime.execute({kind:"cells.write",sheetId,writes:[{row:1,col:5,input:"7"}]})).status).toBe("committed");
    expect(read(4,0)).toEqual({kind:"number",value:7});expect(read(3,1)).toEqual({kind:"number",value:8});
    expect((await runtime.execute({kind:"cells.write",sheetId,writes:[{row:1,col:5,input:""}]})).status).toBe("committed");
    expect(read(4,0)).toEqual({kind:"number",value:0});
    const loaded=loadWorkbookRuntime(runtime.snapshot().document(),options,error=>{throw error;});expect(loaded.status).toBe("loaded");
    if(loaded.status!=="loaded")throw Error(loaded.message);
    try{expect(loaded.runtime.snapshot().cell(sheetId,{row:4,col:0})?.value).toEqual({kind:"number",value:0});}finally{loaded.runtime.dispose();}
  }finally{runtime.dispose();}
});

it("uses lexical callable contexts and keeps local functions out of workbook name resolution",async()=>{
  const runtime=createWorkbookRuntime(options,error=>{throw error;});
  try{
    for(const [name,refersTo] of [["x","=5"],["f","=LAMBDA(y,x+y)"]])expect((await runtime.execute({kind:"name.setFormula",name,refersTo,sheetId,baseCell:{row:0,col:0}})).status).toBe("committed");
    expect((await runtime.execute({kind:"cells.write",sheetId,writes:[
      {row:0,col:0,input:"=LET(f,LAMBDA(x,x+1),f(3))"},
      {row:0,col:1,input:"=LET(f,LAMBDA(x,x+1),g,f,g(3))"},
      {row:0,col:2,input:"=LET(x,2,f,LAMBDA(y,x+y),LET(x,20,f(3)))"},
      {row:0,col:3,input:"=LET(f,2,f(3))"},
      {row:1,col:0,input:"=LET(f,2,[0]!f(3))"},
      {row:1,col:1,input:"=LET(x,2,f(1))"},
      {row:1,col:2,input:"=LET(SUM,LAMBDA(x,x+1),SUM(3))"},
    ]})).status).toBe("committed");
    for(const [row,col,value] of [[0,0,4],[0,1,4],[0,2,5],[1,0,8],[1,1,6],[1,2,3]])expect(runtime.snapshot().cell(sheetId,{row,col})?.value).toEqual({kind:"number",value});
    expect(runtime.snapshot().cell(sheetId,{row:0,col:3})?.value).toEqual({kind:"error",type:"#VALUE!"});
  }finally{runtime.dispose();}
});

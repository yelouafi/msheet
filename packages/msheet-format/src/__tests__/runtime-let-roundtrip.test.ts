import {expect,it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime,loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
it("strictly roundtrips LET values, authored formulas and spills through native bytes",async()=>{
  const options={formulaFunctionPacks:FORMULA_FUNCTION_PACKS},runtime=createWorkbookRuntime({...options,rows:20,cols:10},error=>{throw error;});
  try{
    expect((await runtime.execute({kind:"cells.write",sheetId:"sheet-1",writes:[{row:0,col:0,input:"=LET(x,2,x*3)"},{row:1,col:0,input:"=LET(f,LAMBDA(x,x+1),f(3))"},{row:3,col:0,input:"=LET(x,{1,2;3,4},x+x)"}]})).status).toBe("committed");
    const adapter=new RuntimeMsheetFormatAdapter(options),document=runtime.snapshot().document();
    const exported=await adapter.export(document),imported=await adapter.import(exported.bytes);
    expect(exported.diagnostics).toEqual([]);expect(imported.diagnostics).toEqual([]);expect(imported.document).toEqual(document);
    const loaded=loadWorkbookRuntime(imported.document,options,error=>{throw error;});
    expect(loaded.status).toBe("loaded");if(loaded.status!=="loaded")throw Error(loaded.message);
    try{expect(loaded.runtime.snapshot().cell("sheet-1",{row:1,col:0})?.value).toEqual({kind:"number",value:4});expect(loaded.runtime.snapshot().cell("sheet-1",{row:0,col:0})?.value).toEqual({kind:"number",value:6});expect(loaded.runtime.snapshot().cell("sheet-1",{row:4,col:1})?.value).toEqual({kind:"number",value:8});}finally{loaded.runtime.dispose();}
  }finally{runtime.dispose();}
});

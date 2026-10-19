import {expect,it} from "vitest";
import {functionsXlsx} from "../../../../docs/fixtures/spreadsheet-readiness/read.mjs";
import {readOoxmlArchive} from "@msheet/ooxml";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime,loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {parseRuntimeXlsxWorkbook,serializeRuntimeXlsxWorkbook} from "../runtime";
const options={formulaFunctionPacks:FORMULA_FUNCTION_PACKS};
it("reopens the readiness LET fixture and preserves LET scopes/spills in XLSX",async()=>{
  const fixture=await parseRuntimeXlsxWorkbook(functionsXlsx,options);
  const loaded=loadWorkbookRuntime(fixture.document,options,()=>{});
  expect(loaded.status).toBe("loaded");if(loaded.status!=="loaded")throw Error(loaded.message);
  try{
    const snapshot=loaded.runtime.snapshot(),id=snapshot.sheets[0].id;
    for(const [row,col,value] of [[4,1,6],[6,1,10],[7,1,5],[8,1,2],[8,2,4]])
      expect(snapshot.cell(id,{row,col})?.value).toEqual({kind:"number",value});
    expect(snapshot.cell(id,{row:5,col:1})).toMatchObject({value:"Invoice",formulaHyperlinkTarget:"https://example.com"});
    expect(snapshot.cell(id,{row:9,col:1})).toMatchObject({value:"https://example.com",formulaHyperlinkTarget:"https://example.com"});
    expect(snapshot.cell(id,{row:10,col:1})?.value).toEqual({kind:"number",value:12});
    expect(snapshot.cell(id,{row:11,col:1})).toMatchObject({value:"Same",formulaHyperlinkTarget:"https://example.com"});
    expect(snapshot.cell(id,{row:12,col:1})).toMatchObject({value:"LET control",formulaHyperlinkTarget:"#B5"});
  }finally{loaded.runtime.dispose();}
  const runtime=createWorkbookRuntime({...options,rows:20,cols:10},error=>{throw error;});
  try{
    expect((await runtime.execute({kind:"cells.write",sheetId:"sheet-1",writes:[
      {row:0,col:0,input:"2"},{row:0,col:1,input:"=LET(x,A1,x*3)"},
      {row:3,col:1,input:"=LET(x,{1,2;3,4},x+x)"},
      {row:8,col:1,input:"=LET(x,2,LAMBDA(y,x+y)(3))"},
      {row:10,col:1,input:"=LET(f,LAMBDA(x,x+1),f(3))"},
      {row:11,col:1,input:"=LET(SUM,LAMBDA(x,x+1),SUM(3))"},
    ]})).status).toBe("committed");
    expect(runtime.snapshot().serializationReadModel().isFormulaFunction("SUM")).toBe(true);
    expect(runtime.snapshot().serializationReadModel().isFormulaFunction("f")).toBe(false);
    const document=runtime.snapshot().document(),exported=await serializeRuntimeXlsxWorkbook(document,options);
    expect(exported.warnings).toEqual([]);
    const archive=await readOoxmlArchive(exported.bytes),xml=new TextDecoder().decode(archive.parts.get("xl/worksheets/sheet1.xml"));
    expect(xml).toContain("_xlfn.LET(_xlpm.x,A1,_xlpm.x*3)");
    expect(xml).toContain("_xlfn.LET(_xlpm.f,_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1),_xlpm.f(3))");
    expect(xml).toContain("_xlfn.LET(_xlpm.SUM,_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1),SUM(3))");
    expect(xml).toContain("_xlfn.LET(_xlpm.x,{1,2;3,4},_xlpm.x+_xlpm.x)");
    const imported=await parseRuntimeXlsxWorkbook(exported.bytes,options,document.results.evaluation);
    expect(imported.warnings).toEqual([]);
    const restored=loadWorkbookRuntime(imported.document,options,error=>{throw error;});
    expect(restored.status).toBe("loaded");if(restored.status!=="loaded")throw Error(restored.message);
    try{
      for(const [row,col,value] of [[0,1,6],[4,2,8],[8,1,5],[10,1,4],[11,1,3]])expect(restored.runtime.snapshot().cell("sheet-1",{row,col})?.value).toEqual({kind:"number",value});
      expect(restored.runtime.snapshot().cell("sheet-1",{row:0,col:1})?.input).toBe("=LET(x,A1,x*3)");
    }finally{restored.runtime.dispose();}
  }finally{runtime.dispose();}
});

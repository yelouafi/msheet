import {expect,it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime,loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
it("losslessly saves formula-link result metadata in native bytes and rejects invalid cached targets",async()=>{
 const options={formulaFunctionPacks:FORMULA_FUNCTION_PACKS},runtime=createWorkbookRuntime({...options,rows:12,cols:8},error=>{throw error;});
 try{
  expect((await runtime.execute({kind:'cells.write',sheetId:'sheet-1',writes:[{row:0,col:0,input:'https://example.test/current'},{row:0,col:1,input:'=LET(x,HYPERLINK(A1,"Same"),x)'}]})).status).toBe('committed');
  const document=runtime.snapshot().document(),adapter=new RuntimeMsheetFormatAdapter(options),bytes=await adapter.export(document),reopened=await adapter.import(bytes.bytes);
  expect(reopened.diagnostics).toEqual([]);expect(reopened.document).toEqual(document);
  const loaded=loadWorkbookRuntime(reopened.document,options,error=>{throw error;});expect(loaded.status).toBe('loaded');if(loaded.status!=='loaded')throw Error(loaded.message);
  try{expect(loaded.runtime.snapshot().cell('sheet-1',{row:0,col:1})).toMatchObject({value:'Same',formulaHyperlinkTarget:'https://example.test/current'});}finally{loaded.runtime.dispose();}
  const invalid=JSON.parse(JSON.stringify(document));invalid.results.cells['sheet-1'].find((entry:{row:number,col:number})=>entry.row===0&&entry.col===1).data.hyperlinkTarget=12;
  expect(loadWorkbookRuntime(invalid,options,()=>{}).status).toBe('rejected');
 }finally{runtime.dispose();}
});

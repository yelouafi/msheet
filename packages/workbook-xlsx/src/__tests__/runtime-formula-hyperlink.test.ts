import {expect,it} from "vitest";
import {readOoxmlArchive} from "@msheet/ooxml";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime,loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {parseRuntimeXlsxWorkbook,serializeRuntimeXlsxWorkbook} from "../runtime";
it("roundtrips formula navigation without converting destinations into authored XLSX annotations",async()=>{
 const options={formulaFunctionPacks:FORMULA_FUNCTION_PACKS},runtime=createWorkbookRuntime({...options,rows:20,cols:10},error=>{throw error;});
 try{
  expect((await runtime.execute({kind:'cells.write',sheetId:'sheet-1',writes:[{row:0,col:0,input:'https://example.test/current'},{row:1,col:0,input:'TRUE'},{row:0,col:1,input:'=IF(A2,LET(x,HYPERLINK(A1,"Same"),x),"Same")'}]})).status).toBe('committed');
  const exported=await serializeRuntimeXlsxWorkbook(runtime.snapshot().document(),options);expect(exported.warnings).toEqual([]);
  const archive=await readOoxmlArchive(exported.bytes),xml=new TextDecoder().decode(archive.parts.get('xl/worksheets/sheet1.xml'));
  expect(xml).toContain('HYPERLINK(A1,"Same")');expect(xml).not.toContain('<hyperlink');
  const imported=await parseRuntimeXlsxWorkbook(exported.bytes,options),loaded=loadWorkbookRuntime(imported.document,options,error=>{throw error;});
  expect(loaded.status).toBe('loaded');if(loaded.status!=='loaded')throw Error(loaded.message);
  try{
   const restored=loaded.runtime;expect(restored.snapshot().cell('sheet-1',{row:0,col:1})).toMatchObject({value:'Same',formulaHyperlinkTarget:'https://example.test/current'});
   expect(restored.snapshot().cell('sheet-1',{row:0,col:1})?.hyperlink).toBeUndefined();
   expect((await restored.execute({kind:'cells.write',sheetId:'sheet-1',writes:[{row:1,col:0,input:'FALSE'}]})).status).toBe('committed');
   expect(restored.snapshot().cell('sheet-1',{row:0,col:1})).toMatchObject({value:'Same'});expect(restored.snapshot().cell('sheet-1',{row:0,col:1})?.formulaHyperlinkTarget).toBeUndefined();
   expect((await restored.execute({kind:'cells.write',sheetId:'sheet-1',writes:[{row:0,col:1,input:'Same'}]})).status).toBe('committed');
   expect(restored.snapshot().cell('sheet-1',{row:0,col:1})?.hyperlink).toBeUndefined();expect(restored.snapshot().cell('sheet-1',{row:0,col:1})?.formulaHyperlinkTarget).toBeUndefined();
  }finally{loaded.runtime.dispose();}
 }finally{runtime.dispose();}
});

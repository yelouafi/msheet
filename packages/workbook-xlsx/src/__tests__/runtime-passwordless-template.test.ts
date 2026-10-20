import {expect,it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as permissions} from "@msheet/core/protection";
import {createWorkbookRuntime,loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeWorkbookXlsxAdapter} from "../runtime";
it("reopens an authored passwordless template with input permissions, locked formulas, notes and explicit unprotect intact",async()=>{
 const runtime=createWorkbookRuntime({rows:12,cols:8},()=>{}),sheetId="sheet-1";
 try{
  await runtime.execute({kind:"cells.write",sheetId,writes:[{row:1,col:0,input:"10"},{row:1,col:1,input:"=A2*2"}]});
  await runtime.execute({kind:"cells.format",sheetId,writes:[{row:1,col:0,format:{locked:false,bgColor:"#FFFF00"}},{row:1,col:1,format:{displayFormat:"0.00"}}]});
  await runtime.execute({kind:"cells.annotate",sheetId,writes:[{row:1,col:1,note:{author:"Ada",text:"Formula"}}]});
  await runtime.execute({kind:"sheet.protect",sheetId,definition:{permissions:{...permissions,formatRows:true,insertRows:true}}});
  const adapter=new RuntimeWorkbookXlsxAdapter({}),exported=await adapter.export(runtime.snapshot().document()),imported=await adapter.import(exported.bytes);
  expect(exported.diagnostics).toEqual([]);expect(imported.diagnostics).toEqual([]);
  const loaded=loadWorkbookRuntime(imported.document,{},()=>{});expect(loaded.status).toBe("loaded");if(loaded.status!=="loaded")throw Error(loaded.message);
  try{
   const r=loaded.runtime;expect(r.snapshot().sheet(sheetId).protection).toEqual({permissions:{...permissions,formatRows:true,insertRows:true}});
   expect((await r.execute({kind:"cells.write",sheetId,writes:[{row:1,col:0,input:"12"}]})).status).toBe("committed");expect(r.snapshot().cell(sheetId,{row:1,col:1})?.value).toEqual({kind:"number",value:24});
   const before=r.snapshot();expect(await r.execute({kind:"cells.write",sheetId,writes:[{row:1,col:0,input:"90"},{row:1,col:1,input:"=99"}]})).toMatchObject({status:"rejected",code:"worksheetProtected"});expect(r.snapshot()).toBe(before);
   expect(r.snapshot().cell(sheetId,{row:1,col:1})).toMatchObject({input:"=A2*2",note:{author:"Ada",text:"Formula"},format:{displayFormat:"0.00"}});
   expect((await r.execute({kind:"sheet.unprotect",sheetId})).status).toBe("committed");expect((await r.execute({kind:"cells.write",sheetId,writes:[{row:1,col:1,input:"=A2*3"}]})).status).toBe("committed");expect(r.snapshot().cell(sheetId,{row:1,col:1})?.value).toEqual({kind:"number",value:36});
  }finally{loaded.runtime.dispose();}
 }finally{runtime.dispose();}
});

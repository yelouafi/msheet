import {expect,it} from "vitest";
import fixture from "./fixtures/excel-protected-empty-table.json";
import {decodeBase64} from "../binary-base64";
import {RuntimeWorkbookXlsxAdapter} from "../runtime";
import {loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
const options={formulaFunctionPacks:FORMULA_FUNCTION_PACKS};
it("uses Excel's existing empty table AutoFilter after import and another XLSX exchange",async()=>{
 const adapter=new RuntimeWorkbookXlsxAdapter(options);
 let imported=await adapter.import(decodeBase64(fixture.base64)!);
 for(let exchange=0;exchange<2;exchange++){
  const loaded=loadWorkbookRuntime(imported.document,options,()=>{});expect(loaded.status).toBe("loaded");if(loaded.status!=="loaded")throw Error(loaded.message);
  const r=loaded.runtime;try{
   const tables=Object.values(r.snapshot().tables);expect(tables).toHaveLength(1);const t=tables[0],sheetId=t.sheetId;
   expect(t.filter).toBeUndefined();expect(t.style?.showFilterButtons).toBe(true);expect(t.showTotals).toBe(true);
   expect(r.snapshot().sheet(sheetId).protection?.permissions).toMatchObject({autoFilter:true,sort:true});
   const target={kind:"table" as const,sheetId,tableId:t.id},before=r.snapshot();
   expect(r.snapshot().sortProtection(sheetId,{start:{row:1,col:0},end:{row:3,col:1}})).toBe("allowed");
   expect((await r.execute({kind:"filter.set",target,criteria:{0:{type:"equals",value:"A"}}})).status).toBe("committed");
   expect(r.snapshot().sheet(sheetId).filteredRows).toEqual({1:true,3:true});
   expect(r.snapshot().cell(sheetId,{row:4,col:1})?.value).toEqual({kind:"number",value:10});
   expect((await r.execute({kind:"filter.set",target,criteria:{}})).status).toBe("committed");
   expect(r.snapshot().cell(sheetId,{row:4,col:1})?.value).toEqual({kind:"number",value:60});
   expect((await r.execute({kind:"filter.remove",target})).status).toBe("rejected");
   const bytes=(await adapter.export(before.document())).bytes;
   imported=await adapter.import(bytes);
  }finally{r.dispose();}
 }
});

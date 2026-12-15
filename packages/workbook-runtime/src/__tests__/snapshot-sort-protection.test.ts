import {expect,it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as defaults} from "@msheet/core/protection";
import {createWorkbookRuntime,loadWorkbookRuntime} from "../index";
const sheetId="sheet-1",body={start:{row:1,col:0},end:{row:3,col:1}};
async function document() {
 const runtime=createWorkbookRuntime({rows:10,cols:3},()=>{});
 await runtime.execute({kind:"cells.write",sheetId,writes:[{row:0,col:0,input:"Kind"},{row:1,col:0,input:"B"},{row:2,col:0,input:"A"},{row:3,col:0,input:"C"}]});
 await runtime.execute({kind:"filter.set",target:{kind:"range",sheetId},range:{start:{row:0,col:0},end:body.end},criteria:{0:{type:"notEquals",value:"A"}}});
 await runtime.execute({kind:"cells.formatRanges",sheetId,ranges:[body],format:{locked:false}});
 const doc=JSON.parse(JSON.stringify(runtime.snapshot().document()));
 doc.sheets[sheetId].protection={permissions:{...defaults,sort:true}};
 return doc;
}
it("inspects authored locks in all body cells including blank off-key and filtered-out cells, without changing the snapshot",async()=>{
 const doc=await document();
 const read=(d=doc,limits={})=>{const loaded=loadWorkbookRuntime(d,{calculationLimits:limits},()=>{});if(loaded.status!=="loaded")throw Error("Expected load");return loaded.runtime.snapshot();};
 const s=read();expect(s.sheet(sheetId).filteredRows).toEqual({2:true});expect(s.sortProtection(sheetId,body)).toBe("allowed");expect(s.sortProtection(sheetId,{start:body.end,end:body.start})).toBe("allowed");
 expect(s.sortProtection(sheetId,{start:{row:0,col:0},end:body.end})).toBe("worksheetProtected");
 const blank=doc.sheets[sheetId].cells.find((c:{row:number;col:number})=>c.row===2&&c.col===1);blank.data.format.locked=true;
 expect(read().sortProtection(sheetId,body)).toBe("worksheetProtected");
 doc.sheets[sheetId].protection.editableRanges=[{name:"Open",ranges:[{start:{row:2,col:1},end:{row:2,col:1}}],access:{kind:"open"}}];
 expect(read().sortProtection(sheetId,body)).toBe("allowed");
 doc.sheets[sheetId].protection.editableRanges[0].access={kind:"password",verifier:{kind:"legacy",hash:"ABCD"}};
 expect(read().sortProtection(sheetId,body)).toBe("worksheetProtected");
 expect(read(await document(),{maxCellReads:2}).sortProtection(sheetId,body)).toBe("calculationLimit");
 expect(()=>s.sortProtection(sheetId,{...body,sheet:sheetId})).toThrow("local");
 expect(()=>s.sortProtection(sheetId,{...body,end:{row:10,col:1}})).toThrow();
 expect(s.sortProtection(sheetId,body)).toBe("allowed");
});

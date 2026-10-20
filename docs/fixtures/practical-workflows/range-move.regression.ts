// Original Orders cut/paste regression. The retained worksheet filter and
// partial aggregate reference must both work; no full-block workaround.
import assert from 'node:assert/strict';
import {parseRuntimeXlsxWorkbook} from '@msheet/workbook-xlsx/runtime';
import {loadWorkbookRuntime} from '@msheet/workbook-runtime';
import {FORMULA_FUNCTION_PACKS} from '@msheet/formula-packs-full-preset';
const options={formulaFunctionPacks:FORMULA_FUNCTION_PACKS};
const parsed=await parseRuntimeXlsxWorkbook(new Uint8Array(await Bun.file(new URL('./operations.xlsx',import.meta.url)).arrayBuffer()),options);
const loaded=loadWorkbookRuntime(parsed.document,options,error=>{throw error;});
assert.equal(loaded.status,'loaded');if(loaded.status!=='loaded')throw Error(loaded.message);
const runtime=loaded.runtime;
try {
  const sheetId=runtime.snapshot().sheets.find(s=>s.name==='Orders')!.id;
  const before=runtime.snapshot().document();
  const result=await runtime.execute({kind:'range.move',sourceSheetId:sheetId,targetSheetId:sheetId,sourceRange:{start:{row:1,col:5},end:{row:1,col:7}},targetStart:{row:3,col:5}});
  console.log(JSON.stringify(result.status==='rejected'?result:{status:result.status}));
  if(result.status==='rejected')assert.deepEqual(runtime.snapshot().document(),before);
  assert.equal(result.status,'committed');
  assert.deepEqual(runtime.snapshot().document().sheets[sheetId].filters,before.sheets[sheetId].filters);
  assert.equal(runtime.snapshot().cell(sheetId,{row:1,col:11})?.input,'=SUM(H3:H62)');
  assert.ok(Math.abs((runtime.snapshot().cell(sheetId,{row:1,col:11})?.value as any).value-3814.89)<1e-8);
  assert.equal((runtime.snapshot().cell(sheetId,{row:3,col:7})?.value as any)?.value,10.2);
} finally {runtime.dispose();}

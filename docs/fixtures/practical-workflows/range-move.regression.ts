// Desired-behavior regression for the currently unsupported filtered range move.
// It fails as observed; --workaround clears the filter and moves the full
// referenced calculation block, avoiding partial reference intersections.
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
  if(process.argv.includes('--workaround')||process.argv.includes('--without-filter'))await runtime.execute({kind:'filter.remove',target:{kind:'range',sheetId}});
  const before=runtime.snapshot().document();
  const workaround=process.argv.includes('--workaround');
  const result=await runtime.execute({kind:'range.move',sourceSheetId:sheetId,targetSheetId:sheetId,sourceRange:{start:{row:1,col:5},end:{row:workaround?61:1,col:7}},targetStart:workaround?{row:1,col:13}:{row:3,col:5}});
  console.log(JSON.stringify(result.status==='rejected'?result:{status:result.status}));
  if(result.status==='rejected')assert.deepEqual(runtime.snapshot().document(),before);
  assert.equal(result.status,'committed');
  assert.equal((runtime.snapshot().cell(sheetId,workaround?{row:1,col:15}:{row:3,col:7})?.value as any)?.value,10.2);
} finally {runtime.dispose();}

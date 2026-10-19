// Failed at the assessment baseline; passes with atomic insertion rejection.
// Run explicitly with Bun; owning-layer tests also cover this contract.
import assert from 'node:assert/strict';
import {createWorkbookRuntime} from '@msheet/workbook-runtime';

const runtime=createWorkbookRuntime({rows:3,cols:5},error=>{throw error;});
try {
  await runtime.execute({kind:'cells.write',sheetId:'sheet-1',writes:[
    {row:0,col:0,input:'ID'},{row:1,col:0,input:'first-sale'},
    {row:2,col:0,input:'last-sale'},
  ]});
  const before=runtime.snapshot().document();
  const result=await runtime.execute({kind:'sheet.spliceAxis',sheetId:'sheet-1',axis:'row',operation:'insert',index:1,count:1});
  const after=runtime.snapshot().document();
  const values=after.sheets['sheet-1'].cells.map(cell=>cell.data.content).filter(content=>content.kind==='literal').map(content=>content.value);
  console.log(JSON.stringify({status:result.status,rows:after.sheets['sheet-1'].gridRows,values}));
  // A full canvas is an implementation boundary, not authorization to discard
  // an ordinary user's record. Reject atomically or retain it in a grown grid.
  assert.ok(values.includes('last-sale'),'Inserting a row silently discarded last-sale');
  if(result.status==='rejected')assert.deepEqual(after,before);
} finally {runtime.dispose();}

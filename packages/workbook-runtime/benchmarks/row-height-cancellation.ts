import assert from 'node:assert/strict';
import {WorkbookRuntime} from '../src/WorkbookRuntime';
import type {WorkbookRowHeightResolver} from '../src/row-height-resolver';
const pendingHostResult = new Promise<never>(() => {});
let cancellationProbe: (() => boolean) | undefined;
const resolver: WorkbookRowHeightResolver = input => {cancellationProbe = input.isCanceled; return pendingHostResult;};
async function exercise() {
  const runtime = new WorkbookRuntime({rows: 100, cols: 5}, error => {throw error;});
  runtime.attachRowHeightResolver(resolver);
  const ref = new WeakRef(runtime);
  const ticket = runtime.submit({kind:'cells.write',sheetId:'sheet-1',writes:[{row:0,col:0,input:'long value'}]});
  while (!cancellationProbe) await new Promise(resolve => setTimeout(resolve, 0));
  assert.equal(ticket.cancel(),true); assert.equal((await ticket.result).status,'rejected');
  assert.equal(runtime.snapshot().revision,0); runtime.dispose(); return ref;
}
const ref = await exercise();
for (let index=0;index<20;index++) {await new Promise(resolve=>setTimeout(resolve,0));Bun.gc(true);}
assert.equal(cancellationProbe!(),true);
const reachable = ref.deref() !== undefined;
console.log(JSON.stringify({bun:Bun.version,hostPromiseStillPending:true,cancellationProbeRetained:true,runtimeReachableAfter20GC:reachable,method:"Retain an unresolved host promise and its cancellation probe after canceling and disposing the implementation. Request 20 full Bun collections across task boundaries; observe the implementation WeakRef. This checks this cancellation path only, not overall application leak freedom."}));
assert.equal(reachable,false);

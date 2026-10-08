import assert from 'node:assert/strict';
import {WorkbookRuntime} from '../src/WorkbookRuntime';
import type {WorkbookRowHeightResolver} from '../src/row-height-resolver';
const mode = process.argv[2] ?? 'edit';
assert.ok(mode === 'edit' || mode === 'restore');
const pendingHostResult = new Promise<never>(() => {});
let cancellationProbe: (() => boolean) | undefined;
const resolver: WorkbookRowHeightResolver = input => {cancellationProbe = input.isCanceled; return pendingHostResult;};
async function exercise() {
  const runtime = new WorkbookRuntime({rows: 100, cols: 5}, error => {throw error;});
  const change = mode === 'restore' ? await runtime.execute({kind:'cells.write',sheetId:'sheet-1',writes:[{row:0,col:0,input:'long value'}]}) : undefined;
  if (change) assert.equal(change.status,'committed');
  runtime.attachRowHeightResolver(resolver);
  const ref = new WeakRef(runtime);
  const ticket = mode === 'edit' ? runtime.submit({kind:'cells.write',sheetId:'sheet-1',writes:[{row:0,col:0,input:'long value'}]}) : undefined;
  const result = ticket ? ticket.result : runtime.restoreWithRowHeightRefresh(change!.status === 'committed' ? change!.commit.history : assert.fail('Expected history'), 'undo');
  while (!cancellationProbe) await new Promise(resolve => setTimeout(resolve, 0));
  assert.equal(ticket ? ticket.cancel() : runtime.cancelPendingCommands(),true);
  assert.equal((await result).status,'rejected');
  assert.equal(runtime.snapshot().revision,mode === 'edit' ? 0 : 1); runtime.dispose(); return ref;
}
const ref = await exercise();
for (let index=0;index<20;index++) {await new Promise(resolve=>setTimeout(resolve,0));Bun.gc(true);}
assert.equal(cancellationProbe!(),true);
const reachable = ref.deref() !== undefined;
console.log(JSON.stringify({mode,bun:Bun.version,hostPromiseStillPending:true,cancellationProbeRetained:true,runtimeReachableAfter20GC:reachable,method:"Retain an unresolved host promise and its cancellation probe after canceling and disposing the implementation. Request 20 full Bun collections across task boundaries; observe the implementation WeakRef. This checks this cancellation path only, not overall application leak freedom."}));
assert.equal(reachable,false);

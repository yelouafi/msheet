import assert from 'node:assert/strict';
import {readFileSync, writeFileSync} from 'node:fs';
import {createHash} from 'node:crypto';
import {getHeapStatistics} from 'node:v8';
import {Session} from 'node:inspector';
import {loadavg, availableParallelism} from 'node:os';
import {WorkbookRuntime} from 'msheet-source:packages/workbook-runtime/src/WorkbookRuntime';
import {readStoredCell} from 'msheet-source:packages/workbook-runtime/src/internal/cell-store';
import {RuntimeMsheetFormatAdapter} from 'msheet-source:packages/msheet-format/src/runtime-msheet-adapter';

// Run with --expose-gc and profiling/resolve-msheet.mjs. Fixture construction,
// complete-state guards and forced GC stay outside public-operation timers.
// Select a frozen source with MSHEET_SOURCE_ROOT; use identical fixture bytes.
const [mode, fixture, output, rowArgument = '100000'] = process.argv.slice(2);
const rows = Number(rowArgument), cols = 10, sheetId = 'sheet-1';
assert(Number.isInteger(rows) && rows > 0 && rows <= 100000);
assert(['fixture', 'workflow'].includes(mode));
const onError = error => {throw error;};
const adapter = new RuntimeMsheetFormatAdapter({});
const memory = () => ({...process.memoryUsage(), peakRss: process.resourceUsage().maxRSS * 1024});
const collect = async () => {assert(globalThis.gc); for (let i = 0; i < 2; i++) {await new Promise(resolve => setImmediate(resolve)); globalThis.gc();}};

if (mode === 'fixture') {
  const runtime = new WorkbookRuntime({rows, cols}, onError);
  try {
    let writes = [];
    for (let row = 0; row < rows; row++) for (let col = 0; col < cols; col++) {
      writes.push({row, col, input: col ? `=${String.fromCharCode(64 + col)}${row + 1}+1` : `=${row + 1}`});
      if (writes.length === 20000 || row === rows - 1 && col === cols - 1) {
        assert.equal((await runtime.execute({kind: 'cells.write', sheetId, writes})).status, 'committed'); writes = [];
      }
    }
    const {bytes} = await adapter.export(runtime.snapshot().document());
    writeFileSync(fixture, bytes);
    console.log(JSON.stringify({rows, cells: rows * cols, bytes: bytes.length, sha256: createHash('sha256').update(bytes).digest('hex')}));
  } finally {runtime.dispose();}
} else {
  const bytes = readFileSync(fixture), phases = [], diagnostic = [];
  const report = {source: process.env.MSHEET_SOURCE_ROOT, revision: process.env.PROBE_COMMIT ?? null,
    harnessSha256: createHash('sha256').update(readFileSync(new URL(import.meta.url))).digest('hex'),
    node: process.version, platform: process.platform, arch: process.arch, cores: availableParallelism(), loadBefore: loadavg(),
    dependencyWeakCache: process.env.PROBE_DEPENDENCY_WEAKREF ?? 'production',
    heapLimit: getHeapStatistics().heap_size_limit,
    nodeOptions: process.env.NODE_OPTIONS ?? null, rows, formulas: rows * cols,
    fixtureSha256: createHash('sha256').update(bytes).digest('hex'), phases, diagnostic};
  let operation;
  if(process.env.PROBE_NUMERIC_PHASES==='1')globalThis.__numericDependencyPhase=name=>diagnostic.push({operation,name,...memory()});
  const phase = async (name, work) => {
    await collect(); const before = memory(), cpu = process.cpuUsage(), start = performance.now();
    operation=name;
    const result = await work();
    const ms = performance.now() - start, endpoint = memory(), elapsedCpu = process.cpuUsage(cpu);
    const record={name, ms, cpu: elapsedCpu, before, endpoint};
    if(process.env.PROBE_NUMERIC_PHASES==='1' && name==='recalculate-all'){globalThis.gc();record.sameJobGc=memory();}
    phases.push(record); operation=undefined;
    return result;
  };
  const loaded = await phase('native-open', async () => {
    const preparation = await adapter.prepareImport(bytes);
    return WorkbookRuntime.fromPreparedLoad(preparation.prepared, {}, onError);
  });
  assert.equal(loaded.status, 'loaded');
  const runtime = loaded.runtime;
  assert.deepEqual(runtime.read().state.document.sheetOrder, [sheetId]);
  assert.deepEqual(Object.keys(runtime.read().state.document.sheets), [sheetId]);
  assert.equal(runtime.read().state.document.sheets[sheetId].gridRows, rows);
  assert.equal(runtime.read().state.document.sheets[sheetId].gridCols, cols);
  function guard(state, edit = false, currentStamps = false) {
    for (let row = 0; row < rows; row++) for (let col = 0; col < cols; col++) {
      const expected = edit && row === Math.floor(rows / 2) ? 900000 + col : row + col + 1;
      const result = readStoredCell(state.calculation.cells[sheetId], row, col); assert(result.present);
      assert.deepEqual({...result.value.value}, {kind: 'number', value: expected});
      const authored = readStoredCell(state.document.sheets[sheetId].cells, row, col); assert(authored.present);
      assert.equal(authored.value.content.formula, edit && row === Math.floor(rows / 2) && !col ? '=900000'
        : col ? `=${String.fromCharCode(64 + col)}${row + 1}+1` : `=${row + 1}`);
      const reads = readStoredCell(state.calculation.dependencies[sheetId], row, col); assert(reads.present);
      assert.deepEqual(reads.value.values.map(value => ({...value})), col ? [{sheet: 'SHEET1', top: row, left: col - 1, bottom: row, right: col - 1}] : []);
      for (const kind of ['inputs', 'occupancy', 'visibility', 'tables', 'functions', 'names']) assert.equal(reads.value[kind].length, 0);
      const stamp = readStoredCell(state.calculation.formulaEvaluations[sheetId], row, col); assert(stamp.present);
      if (currentStamps) assert.deepEqual(stamp.value, state.evaluation);
    }
  }
  try {
    guard(runtime.read().state);
    const retained = runtime.read().state;
    let inspector;
    if(process.env.PROBE_NUMERIC_ALLOCATION==='1'){
      inspector=new Session(); inspector.connect();
      await new Promise((resolve,reject)=>inspector.post('HeapProfiler.startSampling',{samplingInterval:65536,includeObjectsCollectedByMajorGC:true,includeObjectsCollectedByMinorGC:true},error=>error?reject(error):resolve()));
    }
    const recalc = await phase('recalculate-all', () => runtime.execute({kind: 'workbook.recalculate', mode: 'all'}));
    if(inspector){
      const allocation=await new Promise((resolve,reject)=>inspector.post('HeapProfiler.stopSampling',(error,result)=>error?reject(error):resolve(result)));
      writeFileSync(output+'.heapprofile',JSON.stringify(allocation)); inspector.disconnect();
    }
    if(process.env.PROBE_NUMERIC_PHASES==='1'){await collect();report.afterRecalcNextJobGc=memory();}
    assert.equal(recalc.status, 'committed');
    assert.equal(runtime.read().state.calculation.dependencies[sheetId], retained.calculation.dependencies[sheetId]);
    assert.equal(runtime.read().state.calculation.readIndex, retained.calculation.readIndex);
    guard(runtime.read().state, false, true);
    await collect(); report.afterRecalcValidationGc = memory();
    const previous = runtime.read().state;
    const edit = await phase('edit-ten-formulas', () => runtime.execute({kind: 'cells.write', sheetId,
      writes: [{row: Math.floor(rows / 2), col: 0, input: '=900000'}]}));
    assert.equal(edit.status, 'committed');
    guard(runtime.read().state, true);
    const state = runtime.read().state;
    for (let row = 0; row < rows; row++) for (let col = 0; col < cols; col++) {
      const stamp = readStoredCell(state.calculation.formulaEvaluations[sheetId], row, col); assert(stamp.present);
      const prior = readStoredCell(previous.calculation.formulaEvaluations[sheetId], row, col); assert(prior.present);
      assert.equal(stamp.value, row === Math.floor(rows / 2) ? state.evaluation : prior.value);
    }
    assert.equal((await runtime.restore(edit.commit.history, 'undo')).status, 'committed');
    assert.equal(runtime.read().state, previous);
    assert.equal((await runtime.restore(edit.commit.history, 'redo')).status, 'committed');
    assert.equal(runtime.read().state, state);
    guard(retained);
    await collect(); report.finalGc = memory(); report.guards = 'all values, authored formulas, seven dependency channels, exact stamps, retained state and undo/redo roots';
  } finally {runtime.dispose();}
  report.loadAfter=loadavg(); writeFileSync(output, JSON.stringify(report, null, 2));
  console.log(JSON.stringify({output, phases: phases.map(({name, ms, endpoint}) => ({name, ms, endpoint}))}));
}

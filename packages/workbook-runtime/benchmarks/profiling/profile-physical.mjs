import assert from 'node:assert/strict';
import {readFile, writeFile} from 'node:fs/promises';
import {createHash} from 'node:crypto';
import {Session} from 'node:inspector';
import {getHeapStatistics} from 'node:v8';
import {RuntimeMsheetFormatAdapter} from '@msheet/msheet-format/runtime';
import {encodeRuntimeMsheetFile} from '@msheet/msheet-format/runtime-export';
import {FORMULA_FUNCTION_PACKS} from '@msheet/formula-packs-full-preset';
import {loadPreparedWorkbookRuntime} from '@msheet/workbook-runtime';
import {cellDirectory} from '../../src/internal/cell-store-root.ts';
import {blockSize} from '../../src/internal/cell-store-block.ts';
import {censusPagedStorage} from './paged-storage-census.mjs';

const [fixture, output, mode = 'timing', workflowFlag, historyText = '0'] = process.argv.slice(2);
if (!fixture || !output || !['timing', 'cpu', 'retained', 'allocation', 'copies'].includes(mode))
  throw Error('profile-physical <native fixture> <output.json> [timing|cpu|retained|allocation|copies] [workflow [historyCount]]');
if (workflowFlag !== undefined && (workflowFlag !== 'workflow' || mode !== 'timing'))
  throw Error('workflow requires plain timing mode');
const historyCount = Number(historyText);
if (!Number.isSafeInteger(historyCount) || historyCount < 0 || historyCount > 100 || (historyCount && !workflowFlag))
  throw Error('history count requires workflow and must be an integer from 0 to 100');
if (!globalThis.gc) throw Error('Use --expose-gc');
const diagnostic = ['retained', 'allocation'].includes(mode);
const phases = {}, spans = [], stack = [], packs = [], dependencyBlocks = [], copyCounts = {};
let counting = false;
const probe = globalThis.__physical = {
  enter(name) {const frame = {name, start: performance.now(), children: 0}; stack.push(frame); return frame;},
  leave(frame) {
    assert.equal(stack.pop(), frame, 'Profiling scopes must remain nested');
    const end = performance.now(), elapsed = end - frame.start;
    phases[frame.name] = (phases[frame.name] ?? 0) + elapsed - frame.children;
    if (stack.length) stack.at(-1).children += elapsed;
    spans.push({name: frame.name, start: frame.start, end});
  },
  pack(graph) {packs.push({phase: stack.at(-1)?.name ?? 'other', ref: new WeakRef(graph)}); return graph;},
  dependencyBlock(tokens) {dependencyBlocks.push(new WeakRef(tokens));},
  count(name) {
    if (!counting) return;
    assert.equal(mode, 'copies', 'Copy counters must not contaminate timing or memory samples');
    const group = copyCounts[stack.at(-1)?.name ?? 'other'] ??= {};
    group[name] = (group[name] ?? 0) + 1;
  },
};
const inspector = new Session();
const post = (method, params = {}) => new Promise((resolve, reject) => inspector.post(method, params, (error, value) => error ? reject(error) : resolve(value)));
const tick = () => new Promise(resolve => setImmediate(resolve));
async function collect() {await tick(); globalThis.gc(); await tick(); globalThis.gc(); await tick();}
const memory = () => ({...process.memoryUsage(), peakRssBytes: process.resourceUsage().maxRSS * 1024});
const fail = error => {throw error;};
const adapter = new RuntimeMsheetFormatAdapter({formulaFunctionPacks: FORMULA_FUNCTION_PACKS, resultAgreement: 'recompute'});
await collect();
const before = memory();
if (mode !== 'timing' && mode !== 'copies') inspector.connect();
if (mode === 'cpu') {await post('Profiler.enable'); await post('Profiler.setSamplingInterval', {interval: 1000}); await post('Profiler.start');}
if (diagnostic) await post('HeapProfiler.startSampling', {samplingInterval: 32768,
  includeObjectsCollectedByMajorGC: mode === 'allocation', includeObjectsCollectedByMinorGC: mode === 'allocation'});
const start = performance.now();
counting = true;
const native = new Uint8Array(await readFile(fixture));
const prepared = await adapter.prepareImport(native);
const loaded = loadPreparedWorkbookRuntime(prepared.prepared, {}, fail);
assert.equal(loaded.status, 'loaded');
const end = performance.now(), atLoad = memory();
counting = false;
assert.equal(stack.length, 0);
if (mode === 'cpu') await writeFile(output + '.cpuprofile', JSON.stringify((await post('Profiler.stop')).profile));
let retained, census;
if (diagnostic) {
  // A new job is essential: WeakRef targets survive until the end of their job.
  await collect();
  retained = memory();
  await writeFile(output + '.heapprofile', JSON.stringify((await post('HeapProfiler.stopSampling')).profile));
  const graphs = {}, seen = new Set();
  for (const {phase, ref} of packs) {
    const graph = ref.deref(); if (!graph || seen.has(graph)) continue; seen.add(graph);
    const group = graphs[phase] ??= {graphs: 0, slots: 0, numericSlots: 0, textSlots: 0, identitySlots: 0, typedBytes: 0};
    group.graphs++; group.slots += graph.count; group.numericSlots += graph.numbers.length;
    group.textSlots += graph.texts.length; group.identitySlots += graph.identities?.length ?? 0;
    for (const buffer of [graph.numbers, graph.starts]) if (ArrayBuffer.isView(buffer)) group.typedBytes += buffer.byteLength;
  }
  function leaves(root) {
    const result = [], pending = root ? [root] : [];
    while (pending.length) {const node = pending.pop(); if (node.kind === 'leaf') result.push(node.value); else for (const child of node.children) if (child) pending.push(child);}
    return result;
  }
  function store(root) {
    let blocks = 0, cells = 0;
    for (const column of leaves(cellDirectory(root))) for (const block of leaves(column)) {blocks++; cells += blockSize(block);}
    return {blocks, cells};
  }
  const state = probe.state;
  assert(state, 'Memory mode requires the census bundle');
  const stores = {authored: Object.fromEntries(Object.entries(state.document.sheets).map(([id, sheet]) => [id, store(sheet.cells)]))};
  for (const key of ['cells', 'programs', 'dependencies', 'formulaEvaluations', 'volatileFormulas', 'spillAnchors'])
    stores[key] = Object.fromEntries(Object.entries(state.calculation[key]).map(([id, root]) => [id, store(root)]));
  const paged = censusPagedStorage(state.calculation.readIndex, dependencyBlocks, probe.traceMaps, probe.indexPages);
  let reverseNodes = 0;
  if (!paged) {
    const pending = Object.values(state.calculation.readIndex).filter(Boolean);
    while (pending.length) {
      const node = pending.pop();
      if (node.kind === 'read-index-page') throw Error('Paged index requires census instrumentation');
      reverseNodes++; if (node.left) pending.push(node.left); if (node.right) pending.push(node.right);
    }
  }
  census = {graphs, stores, reverseNodes, paged, createdPacks: packs.length};
}
if (mode !== 'timing' && mode !== 'copies') inspector.disconnect();
// Guards are outside both timers and memory attribution.
const snapshot = loaded.runtime.snapshot(), rows = snapshot.sheets[0].rows;
const allFormula = snapshot.cell('sheet-1', {row: 0, col: 0}).input === '=1';
for (const row of [0, Math.floor(rows / 2), rows - 1]) {
  assert.equal(snapshot.cell('sheet-1', {row, col: 9}).value.value, allFormula ? row + 10 : row * 60 + 15);
}
assert.equal(prepared.report.changedCells, 0);
let workflow;
if (workflowFlag === 'workflow') {
  assert.equal(spans.length, 0, 'Workflow measurements require the uninstrumented plain bundle');
  const runtime = loaded.runtime, row = Math.floor(rows / 2), beforeSnapshot = runtime.snapshot();
  const NativeDate = Date, random = Math.random, epoch = 1_710_000_000_000;
  let edit;
  const editStart = performance.now();
  try {
    globalThis.Date = class extends NativeDate {constructor(value) {super(value ?? epoch);} static now() {return epoch;}};
    Math.random = () => 0.25;
    edit = await runtime.execute({kind: 'cells.write', sheetId: 'sheet-1', writes: [{row, col: 0, input: '500'}]});
  } finally {globalThis.Date = NativeDate; Math.random = random;}
  const firstEditMs = performance.now() - editStart;
  assert.equal(edit.status, 'committed');
  const afterSnapshot = runtime.snapshot(), expected = allFormula ? 509 : 500 + row * 50 + 15;
  assert.equal(afterSnapshot.cell('sheet-1', {row, col: 9}).value.value, expected);
  assert.equal(beforeSnapshot.cell('sheet-1', {row, col: 9}).value.value, allFormula ? row + 10 : row * 60 + 15);
  assert.equal((await runtime.restore(edit.commit.history, 'undo')).status, 'committed');
  assert.equal(runtime.snapshot().cell('sheet-1', {row, col: 9}).value.value, allFormula ? row + 10 : row * 60 + 15);
  assert.equal((await runtime.restore(edit.commit.history, 'redo')).status, 'committed');
  assert.equal(runtime.snapshot().cell('sheet-1', {row, col: 9}).value.value, expected);
  const saveStart = performance.now(), saved = await encodeRuntimeMsheetFile(afterSnapshot.document());
  const editedFile = output + '.edited.msheet';
  await writeFile(editedFile, saved);
  workflow = {firstEditMs, saveSerializeWriteMs: performance.now() - saveStart,
    peakRssBytes: memory().peakRssBytes, editedFile,
    editedSha256: createHash('sha256').update(saved).digest('hex'), editedBytes: saved.byteLength,
    guards: 'middle edit, retained old snapshot, undo/redo and deterministic native save'};
  if (historyCount) {
    await collect();
    const beforeHistory = memory(), versions = [], historyStart = performance.now();
    for (let index = 0; index < historyCount; index++) {
      const target = (row + index + 1) % rows, view = runtime.snapshot();
      const previous = view.cell('sheet-1', {row: target, col: 9}).value.value;
      const input = 600 + index;
      const next = await runtime.execute({kind: 'cells.write', sheetId: 'sheet-1', writes: [{row: target, col: 0, input: String(input)}]});
      assert.equal(next.status, 'committed');
      const expected = allFormula ? input + 9 : input + target * 50 + 15;
      assert.equal(runtime.snapshot().cell('sheet-1', {row: target, col: 9}).value.value, expected);
      assert.equal(view.cell('sheet-1', {row: target, col: 9}).value.value, previous);
      versions.push({history: next.commit.history, view, target, previous, expected});
    }
    const editsMs = performance.now() - historyStart;
    await collect();
    const retainedHistory = memory();
    for (let index = versions.length - 1; index >= 0; index--) {
      const version = versions[index];
      assert.equal(version.view.cell('sheet-1', {row: version.target, col: 9}).value.value, version.previous);
      assert.equal((await runtime.restore(version.history, 'undo')).status, 'committed');
      assert.equal(runtime.snapshot().cell('sheet-1', {row: version.target, col: 9}).value.value, version.previous);
    }
    for (const version of versions) {
      assert.equal((await runtime.restore(version.history, 'redo')).status, 'committed');
      assert.equal(runtime.snapshot().cell('sheet-1', {row: version.target, col: 9}).value.value, version.expected);
    }
    for (let index = versions.length - 1; index >= 0; index--)
      assert.equal((await runtime.restore(versions[index].history, 'undo')).status, 'committed');
    versions.length = 0;
    await collect();
    workflow.history = {count: historyCount, editsMs, before: beforeHistory, retained: retainedHistory, released: memory(),
      guards: 'retained snapshots across localized edits, all undo/redo values, return to saved version, release and GC'};
    workflow.peakRssBytes = memory().peakRssBytes;
  }
}
const elapsedMs = end - start, accountedMs = Object.values(phases).reduce((a, b) => a + b, 0);
assert(accountedMs <= elapsedMs + 1, 'Exclusive phase accounting must not exceed total time');
const result = {mode, sourceCommit: process.env.PROBE_COMMIT ?? 'worktree', fixture,
  nativeSha256: createHash('sha256').update(native).digest('hex'), nativeBytes: native.byteLength,
  node: process.version, heapLimit: getHeapStatistics().heap_size_limit, rows, cells: rows * 10,
  formulas: census?.stores.programs['sheet-1']?.cells, elapsedMs, phases, unaccountedMs: elapsedMs - accountedMs,
  spans, before, atLoad, retained, census, workflow, copyCounts: mode === 'copies' ? copyCounts : undefined,
  guards: 'middle/tail numeric values and zero result disagreements'};
await writeFile(output, JSON.stringify(result, null, 2) + '\n');
console.log(JSON.stringify({...result, spans: undefined, census: census && {reverseNodes: census.reverseNodes, graphs: census.graphs}}));
loaded.runtime.dispose();

import assert from 'node:assert/strict';
import {writeFile} from 'node:fs/promises';
import {Session} from 'node:inspector';
import {getHeapStatistics} from 'node:v8';
import {prepareDocumentAuthoredCells} from '../../src/features/document-authored-cells.ts';
import {prepareDocumentCalculatedCells} from '../../src/features/document-calculated-cells.ts';
import {createUnmeteredBudget, DEFAULT_CALCULATION_LIMITS} from '../../src/model/calculation-limits.ts';
import {readStoredCell, storedCellFieldsInRange} from '../../src/internal/cell-store.ts';

// The two runtime decoding stages only: setup, guards, evaluation, native wire
// decoding and publication are outside this measurement. Use fresh processes.
const [output, countText = '1000000', shape = 'common', mode = 'timing'] = process.argv.slice(2);
const count = Number(countText), cols = 10, rows = Math.ceil(count / cols);
if (!output || !Number.isSafeInteger(count) || count < 1 || !['common', 'mixed'].includes(shape)
  || !['timing', 'allocation'].includes(mode)) throw Error('profile-document-construction <output.json> [count] [common|mixed] [timing|allocation]');
if (!globalThis.gc) throw Error('Use --expose-gc');
const authored = [], calculated = [];
for (let index = 0; index < count; index++) {
  const row = Math.floor(index / cols), col = index % cols, generic = shape === 'mixed' && index % 11 === 0;
  authored.push({row, col, data: {content: {kind: 'formula', formula: `=${index + 1}`}, ...(generic ? {format: {bold: true}} : {})}});
  calculated.push({row, col, data: {value: {kind: 'number', value: index + 1}, ...(generic ? {spill: {kind: 'anchor', height: 1, width: 1}} : {})}});
}
const tick = () => new Promise(resolve => setImmediate(resolve));
async function collect() {await tick(); globalThis.gc(); await tick(); globalThis.gc(); await tick();}
const memory = () => ({...process.memoryUsage(), peakRssBytes: process.resourceUsage().maxRSS * 1024});
const inspector = new Session();
const post = (method, params = {}) => new Promise((resolve, reject) => inspector.post(method, params,
  (error, value) => error ? reject(error) : resolve(value)));
await collect();
const before = memory();
if (mode === 'allocation') {
  inspector.connect();
  await post('HeapProfiler.startSampling', {samplingInterval: 32768,
    includeObjectsCollectedByMajorGC: true, includeObjectsCollectedByMinorGC: true});
}
const grid = {rows, cols}, budget = createUnmeteredBudget(), start = performance.now();
const authoredStore = prepareDocumentAuthoredCells(authored, grid, budget);
const authoredEnd = performance.now();
const calculatedStore = prepareDocumentCalculatedCells(calculated, grid, DEFAULT_CALCULATION_LIMITS, budget, {topology: 'claims'});
const end = performance.now(), atConstruction = memory();
if (mode === 'allocation') {
  await writeFile(output + '.heapprofile', JSON.stringify((await post('HeapProfiler.stopSampling')).profile));
  inspector.disconnect();
}
await collect();
const retained = memory();
// Source data stays alive for the same lifetime in both variants; retained
// deltas include both stores, not just scalar channel bytes.
assert.equal(authored.length, count); assert.equal(calculated.length, count);
let authoredCount = 0, calculatedCount = 0, sum = 0;
for (const [row, col, field] of storedCellFieldsInRange(authoredStore, 0, 0, rows - 1, cols - 1)) {
  const index = row * cols + col;
  assert.equal(field(['content', 'kind']), 'formula');
  assert.equal(field(['content', 'formula']), `=${index + 1}`);
  assert.equal(field(['format', 'bold']), shape === 'mixed' && index % 11 === 0 ? true : undefined);
  authoredCount++;
}
for (const [row, col, field] of storedCellFieldsInRange(calculatedStore, 0, 0, rows - 1, cols - 1)) {
  const index = row * cols + col;
  assert.equal(field(['value', 'kind']), 'number');
  const value = field(['value', 'value']); assert.equal(value, index + 1); sum += value;
  assert.equal(field(['spill', 'kind']), shape === 'mixed' && index % 11 === 0 ? 'anchor' : undefined);
  calculatedCount++;
}
assert.equal(authoredCount, count); assert.equal(calculatedCount, count);
assert.equal(sum, count * (count + 1) / 2);
for (const index of new Set([0, Math.floor(count / 2), count - 1])) {
  const row = Math.floor(index / cols), col = index % cols;
  const first = readStoredCell(authoredStore, row, col), second = readStoredCell(authoredStore, row, col);
  assert(first.present && second.present); assert.equal(first.value, second.value);
  assert.equal(first.value.content.formula, `=${index + 1}`);
  const value = readStoredCell(calculatedStore, row, col);
  assert(value.present); assert.equal(value.value.value.value, index + 1);
}
const result = {sourceCommit: process.env.PROBE_COMMIT ?? 'worktree', node: process.version,
  heapLimit: getHeapStatistics().heap_size_limit, count, rows, cols, shape, mode,
  authoredMs: authoredEnd - start, calculatedMs: end - authoredEnd, elapsedMs: end - start,
  before, atConstruction, retained, guards: 'all stored fields/counts/checksum and observed midpoint/tail identity'};
await writeFile(output, JSON.stringify(result, null, 2) + '\n');
console.log(JSON.stringify(result));

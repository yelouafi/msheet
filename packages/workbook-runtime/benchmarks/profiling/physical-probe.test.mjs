import assert from 'node:assert/strict';
import test from 'node:test';
import {instrumentPhysical} from './instrument-physical.mjs';
import {summarizeHeap, summarizeCpu, median} from './summarize-physical.mjs';
import {analyzeHeapCopies, analyzeCpuCopies, bundleLocator} from './analyze-physical-copies.mjs';
import {TraceMap} from '@jridgewell/trace-mapping';
import {readFile} from 'node:fs/promises';
import {censusPagedStorage} from './paged-storage-census.mjs';
import ts from 'typescript';

// Measurement errors can silently reverse a design decision. Pin accounting,
// attribution and fail-closed anchors; these do not test spreadsheet behavior.
test('heap attribution counts each sampled allocation once, under its nearest scope', () => {
  const node = (name, selfSize, children = []) => ({callFrame: {functionName: name}, selfSize, children});
  const summary = summarizeHeap({head: node('(root)', 5, [node('planCalculation', 10, [node('planCompiledSheet', 20, [node('capture', 30)])])])});
  assert.deepEqual(summary.groups, {other: 5, evaluation: 10, programs: 50});
  assert.equal(summary.sampledBytes, 65);
});
test('CPU sample weights use time deltas rather than hit counts', () => {
  assert.deepEqual(summarizeCpu({nodes: [{id: 1, callFrame: {functionName: 'collect'}}], samples: [1, 1], timeDeltas: [1000, 5000]}), [['collect', 6]]);
  assert.equal(median([10, 2, 4, 8]), 6);
});
test('instrumentation refuses moved source anchors and absent scope functions', () => {
  assert.throws(() => instrumentPhysical('export function renamed() {}', '/packages/workbook-runtime/src/decode-document-authored.ts'), /Missing physical scope/);
  assert.throws(() => instrumentPhysical('export class WorkbookRuntime {}', '/packages/workbook-runtime/src/WorkbookRuntime.ts', true), /anchor changed/);
  const result = instrumentPhysical('export function decodeDocumentAuthored() {return 42;}', '/packages/workbook-runtime/src/decode-document-authored.ts');
  assert.match(result, /enter\("authored"\)/);
  assert.match(result, /finally \{globalThis\.__physical\.leave/);
  assert.match(result, /return 42;/);
});
test('source mapping distinguishes reverse-index records from generic node functions', () => {
  const summary = summarizeHeap({head: {callFrame: {functionName: 'planCalculation'}, selfSize: 0, children: [
    {callFrame: {functionName: 'node', marker: 'reverse'}, selfSize: 100, children: []},
    {callFrame: {functionName: 'node', marker: 'other'}, selfSize: 7, children: []},
  ]}}, frame => ({source: frame.marker === 'reverse' ? 'packages/workbook-runtime/src/internal/read-index.ts' : 'packages/workbook-runtime/src/internal/numeric-tree.ts'}));
  assert.deepEqual(summary.groups, {evaluation: 7, reverseNodes: 100});
  assert.equal(summary.sampledBytes, 107);
});

test('copy attribution maps same-named functions by source and counts overlapping dimensions separately', () => {
  const frame = (functionName, file, line = 1) => ({functionName, file, lineNumber: line - 1, columnNumber: 0});
  const node = (callFrame, selfSize, children = []) => ({callFrame, selfSize, children});
  const profile = {head: node(frame('planFormulaOrder', '/packages/workbook-runtime/src/features/formula-order.ts'), 2, [
    node(frame('read', '/packages/workbook-runtime/src/internal/packed-graph.ts'), 3, [
      node(frame('ownData', '/packages/core/src/owned-data.ts'), 5),
    ]),
    node(frame('planCalculation', '/packages/unrelated.ts'), 7),
  ])};
  const locate = value => ({source: value.file, line: value.lineNumber + 1, column: 0});
  const result = analyzeHeapCopies(profile, locate);
  assert.equal(result.ordering.weight, 17);
  assert.deepEqual(Object.keys(result), ['ordering']);
  assert.equal(result.ordering.sites.reduce((sum, item) => sum + item.weight, 0), 17);
  assert.equal(result.ordering.consumers.reduce((sum, item) => sum + item.weight, 0), 17);
  assert.equal(result.ordering.ownership[0].weight, 5);
  assert.equal(result.ordering.packedReads[0].weight, 8);
  assert.match(result.ordering.ownership[0].site, /packed-graph\.ts:1:0 read/);
});

test('copy CPU attribution uses sample durations and leaves GC without a phase unassigned', () => {
  const frame = (functionName, file) => ({functionName, file, lineNumber: 0, columnNumber: 0});
  const result = analyzeCpuCopies({nodes: [
    {id: 1, callFrame: frame('(root)', ''), children: [2, 4]},
    {id: 2, callFrame: frame('planCalculation', '/packages/workbook-runtime/src/features/calculation.ts'), children: [3]},
    {id: 3, callFrame: frame('ownData', '/packages/core/src/owned-data.ts')},
    {id: 4, callFrame: frame('(garbage collector)', '')},
  ], samples: [3, 3, 4], timeDeltas: [1000, 5000, 2000]}, value => ({source: value.file, line: 1, column: 0}));
  assert.equal(result.evaluation.weight, 6);
  assert.equal(result.evaluation.ownership[0].weight, 6);
  assert.equal(result.other.weight, 2);
  assert.equal(result.other.ownership.length, 0);
});

test('source mapping never maps Node or empty inspector frames into the measured bundle', () => {
  const locate = bundleLocator(new TraceMap({version: 3, sources: ['owned-data.ts'], names: [], mappings: 'AAAA'}), 'phases.mjs');
  const frame = {lineNumber: 0, columnNumber: 0};
  assert.equal(locate({...frame, url: 'node:inspector'}), null);
  assert.equal(locate({...frame, url: ''}), null);
  assert.equal(locate({...frame, url: 'file:///tmp/plain.mjs'}), null);
  assert.equal(locate({...frame, url: 'file:///tmp/phases.mjs'}).source, 'owned-data.ts');
});

test('authored counters distinguish replay from field classification and reject unknown paths', () => {
  const file = '/packages/workbook-runtime/src/prepare-document-formula-calculation.ts';
  const source = body => `function* planDocumentFormulaCalculation() {${body}}`;
  const legacy = instrumentPhysical(source('const after = readUnobservedStoredCell(authored, row, col);'), file, false, true);
  assert.match(legacy, /count\("replayAuthoredReads"\)/);
  assert.doesNotMatch(legacy, /authoredFieldScans/);
  const fields = source('const kind = read(["content", "kind"]); createDocumentFormulaFeed();');
  const current = instrumentPhysical(fields, file, false, true);
  assert.match(current, /count\("authoredFieldScans"\)/);
  assert.doesNotMatch(current, /replayAuthoredReads/);
  assert.throws(() => instrumentPhysical(source('const kind = read(["content", "kind"]);'), file, false, true), /Missing authored replay/);
  assert.throws(() => instrumentPhysical(source('createDocumentFormulaFeed();'), file, false, true), /anchor changed/);
});

test('copy counters instrument actual sources only in their separate variant and preserve valid syntax', async () => {
  for (const relative of ['../../../core/src/owned-data.ts', '../../src/internal/packed-graph.ts',
    '../../src/internal/stored-program-root.ts', '../../src/internal/stored-formula-program.ts',
    '../../src/prepare-document-formula-calculation.ts', '../../src/internal/initial-calculated-projection.ts',
    '../../src/internal/packed-cell-codec.ts']) {
    const url = new URL(relative, import.meta.url), source = await readFile(url, 'utf8');
    const transformed = instrumentPhysical(source, url.pathname, false, true);
    assert.match(transformed, /__physical\?\.count\(/);
    assert.doesNotMatch(instrumentPhysical(source, url.pathname), /__physical\?\.count\(/);
    const tree = ts.createSourceFile(url.pathname, transformed, ts.ScriptTarget.Latest, true);
    assert.deepEqual(tree.parseDiagnostics, []);
  }
});

test('trace census hooks stay diagnostic and fail closed when private functions move', () => {
  const file = '/packages/workbook-runtime/src/internal/dependency-trace.ts';
  const source = 'function registerTrace() {} function sealSegment() {} function readDependencies() {}';
  assert.equal(instrumentPhysical(source, file), source);
  const census = instrumentPhysical(source, file, true);
  assert.match(census, /traceMaps \?\?= \{traces, segments\}/);
  assert.doesNotMatch(census, /count\(/);
  const copies = instrumentPhysical(source, file, false, true);
  assert.match(copies, /dependencyLogicalReads/);
  assert.match(copies, /dependencyTraceTokens/);
  assert.match(copies, /dependencySegments/);
  assert.deepEqual(ts.createSourceFile(file, copies, ts.ScriptTarget.Latest, true).parseDiagnostics, []);
  assert.throws(() => instrumentPhysical('', file, true), /function changed: registerTrace/);
  const codec = '/packages/workbook-runtime/src/internal/dependency-cell-codec.ts';
  assert.match(instrumentPhysical('function payload(tokens) {}', codec, true), /dependencyBlock\(tokens\)/);
  assert.throws(() => instrumentPhysical('', codec, true), /function changed: payload/);
  const index = '/packages/workbook-runtime/src/internal/read-index.ts';
  assert.equal(instrumentPhysical('function legacy() {}', index, true), 'function legacy() {}');
  assert.match(instrumentPhysical('function sealLeaf(entries) {}', index, true), /indexPages \?\?= pages/);
});

test('paged census deduplicates shared segments and pages without expanding logical traces', () => {
  const segment = {}, token = {}, metadata = {}, leaf = {}, root = {};
  const channels = {coordinates: new Float64Array(12), owners: new Float64Array(6),
    selectors: new Uint8Array(3), ownerSelectors: new Uint8Array(3), kinds: new Uint8Array(3), aliases: new Uint32Array(3),
    sheets: ['s1'], ownerSheets: ['s2']};
  const traceMaps = {traces: new WeakMap([[token, {metadata, spans: {segment, start: 0, length: 2}}]]),
    segments: new WeakMap([[segment, channels]])};
  const pages = new WeakMap([[root, {leaf: false, children: [leaf]}], [leaf, {leaf: true, segments: [segment],
    selectors: new Uint32Array(2), slots: new Uint32Array(2), prefixBottom: new Float64Array(2)}]]);
  const census = censusPagedStorage({s1: root, alias: root}, [{deref: () => [token, token]}, {deref: () => undefined}], traceMaps, pages);
  assert.deepEqual(census.dependencies, {blocks: 1, traceReferences: 2, descriptors: 1, spans: 1, logicalReads: 2, metadataRecords: 1});
  assert.deepEqual(census.segments, {count: 1, records: 3, unusedRecords: 1, channelBytes: 165, channelWrappers: 6,
    dictionaryEntries: 2, forwardOnly: 0, indexOnly: 0, occupancy: {min: 3, max: 3, count: 1}});
  assert.deepEqual(census.index, {pages: 2, leaves: 1, branches: 1, entries: 2, channelBytes: 32,
    segmentReferences: 1, childReferences: 1, maximumDepth: 1,
    leafOccupancy: {min: 2, max: 2, count: 1}, branchOccupancy: {min: 1, max: 1, count: 1}});
  assert.equal(censusPagedStorage({}, [], undefined, undefined), undefined);
  assert.throws(() => censusPagedStorage({s1: root}, [], traceMaps, new WeakMap()), /Missing paged-index/);
  assert.throws(() => censusPagedStorage({}, [{deref: () => [token]}], {traces: new WeakMap()}, pages), /Missing trace census/);
});

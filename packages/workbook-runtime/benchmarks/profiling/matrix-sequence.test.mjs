import {test} from 'node:test';
import assert from 'node:assert/strict';
import {summarizeMatrixSequence} from './summarize-matrix-sequence.mjs';

test('sequence summary keeps warmup spikes and distinguishes transaction GC from registration GC', () => {
  const sample = {label: 'warmup', ordinal: 2, step: 1, measuredStep: null, startMs: 10, endMs: 110, ms: 100,
    registrationBefore: 1000, registrationAfter: 1010,
    probe: {ownershipStalls: [{startMs: 50, ms: 30, registration: 1005}]}};
  const measured = {...sample, label: 'measured', ordinal: 3, step: 2, measuredStep: 1, startMs: 120, endMs: 130, ms: 10, probe: {}};
  const setup = {...measured, label: 'setup', ordinal: 1, startMs: 0, endMs: 5, ms: 5};
  const run = {sequence: {elapsedMs: 135}, traceClock: {traceUs: 1000000, beforeMs: 0, afterMs: .1, rendererThread: 1},
    results: [{shape: 'range-disjoint', setup, setupInclusiveMs: 5, elapsedMs: 135, allSamples: [sample, measured], samples: [measured]}]};
  const trace = {traceEvents: [
    {name: 'MinorGC', tid: 1, ts: 1020000, dur: 10000}, // In transaction, outside the long add.
    {name: 'MajorGC', tid: 1, ts: 1022000, dur: 5000}, // Nested/overlapping; do not double-count.
    {name: 'MinorGC', tid: 2, ts: 1050000, dur: 20000}, // Wrong renderer thread.
  ]};
  const profile = {startTime: 1000000, nodes: [{id: 1, callFrame: {functionName: 'execute', url: 'fixture.js'}}], samples: [1, 1], timeDeltas: [120000, 20000]};
  const output = summarizeMatrixSequence(run, trace, profile), range = output.results[0];
  assert.equal(range.warmups.maxMs, 100);
  assert.equal(range.measured.maxMs, 10);
  assert.equal(range.slowSpans[0].label, 'warmup');
  assert.equal(range.slowSpans[0].trace.rendererGCOverlapMs, 10);
  assert.equal(range.slowSpans[0].ownershipStalls[0].trace.rendererGCOverlapMs, 0);
  assert.equal(range.slowSpans[0].registrationCalls, 10);
  assert.equal(range.slowSpans[0].ordinal, 2);
  assert.throws(() => summarizeMatrixSequence(run, trace), /Both trace and CPU/);
});

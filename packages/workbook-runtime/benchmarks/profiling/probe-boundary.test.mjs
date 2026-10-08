import {test} from 'node:test';
import assert from 'node:assert/strict';
import {captureExecution} from './ownership-workload.mjs';
import {ownData} from '../../../core/src/owned-data.ts';

test('post-transaction guards increment lifetime activity without contaminating a captured transaction', async () => {
  const start = globalThis.__ownershipProbe.registrationCalls;
  const {result, sample} = await captureExecution(async () => ownData({phase: 'execute'}));
  assert(Object.isFrozen(result));
  assert.equal(globalThis.__calcProbe, undefined);
  assert.equal(sample.counts.ownershipAddCalls, 1);
  assert.equal(sample.registrationsBefore, start);
  assert.equal(sample.registrationsAfter, start + 1);
  const saved = JSON.stringify(sample);
  ownData({phase: 'assertion'});
  assert.equal(globalThis.__ownershipProbe.registrationCalls, start + 2);
  assert.equal(JSON.stringify(sample), saved);
});

test('failed execution clears the active transaction probe', async () => {
  await assert.rejects(captureExecution(async () => {ownData({phase: 'rejected'}); throw Error('fixture failure');}), /fixture failure/);
  assert.equal(globalThis.__calcProbe, undefined);
});

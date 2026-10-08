import {test} from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import {spawnSync} from 'node:child_process';

test('native attribution requires the private table pair and bounds GC by phase clocks', () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'msheet-native-probe-'));
  try {
    const probe = {profileOrigin: {startUs: 100000, beforeMs: 10, afterMs: 11},
      gc: [{startMs: 90, durationMs: 2}, {startMs: 120, durationMs: 1}]};
    const event = {old: '0xABD', new: '0xDEF', replaced: true, startUs: 175000, totalEndUs: 200000,
      oldCapacity: 16, newCapacity: 32, oldLive: 10, oldDeleted: 1, oldLiveAfterPut: 10,
      oldDeletedAfterPut: 1, newLive: 11, newDeleted: 0};
    for (const phase of ['put', 'allocate', 'populate', 'cleanup', 'clear', 'total']) {
      event[phase + 'StartUs'] = 175000;
      event[phase + 'EndUs'] = 200000;
      event[phase + 'Us'] = 25000;
      event[phase + 'CpuUs'] = 24000;
    }
    event.clearStartUs = 199000;
    event.clearUs = 1000;
    event.clearCpuUs = -1;
    const before = 'Ownership native table before 42 0\n - table: 0x000abd [EPHEMERON_HASH_TABLE_TYPE]\n';
    const after = 'Ownership native table after 42 26\n - table: 0xdef [EPHEMERON_HASH_TABLE_TYPE]\n';
    const unrelated = {...event, old: '0x123', new: '0x456'};
    const log = before + [unrelated, event].map(e => 'MSHEET_WEAK_TABLE ' + JSON.stringify(e) + '\n').join('') + after;
    fs.writeFileSync(path.join(dir, 'probe.json'), JSON.stringify(probe));
    function summarize(contents) {
      fs.writeFileSync(path.join(dir, 'native.log'), contents);
      const child = spawnSync(process.execPath, [new URL('./summarize-native-weak-tables.mjs', import.meta.url).pathname,
        path.join(dir, 'probe.json'), path.join(dir, 'native.log'), path.join(dir, 'summary.json')], {encoding: 'utf8'});
      assert.equal(child.status, 0, child.stderr);
      return JSON.parse(fs.readFileSync(path.join(dir, 'summary.json'), 'utf8'));
    }
    const summary = summarize(log);
    assert.equal(summary.events.length, 2);
    assert.equal(summary.associatedOwnershipCalls.length, 1);
    const call = summary.associatedOwnershipCalls[0];
    assert.equal(call.eventIndex, 1);
    assert.equal(call.replaced, true);
    assert.equal(summary.clockBoundMs, 1);
    assert.deepEqual(call.phases.allocate.possibleRecordedGC, [probe.gc[0]]);
    assert.deepEqual(call.phases.clear.possibleRecordedGC, []);
    assert.equal(call.phases.clear.threadCpuMs, null);
    assert.equal(call.phases.total.wallMinusThreadCpuMs, 1);
    assert.equal(summarize(log.replace('table: 0xdef', 'table: 0xfff')).associatedOwnershipCalls.length, 0);
    const moved = summarize(before + 'MSHEET_WEAK_TABLE ' + JSON.stringify({...event, replaced: false}) + '\n' + after);
    assert.equal(moved.associatedOwnershipCalls[0].replaced, false); // Address movement alone is not replacement.
  } finally {
    fs.rmSync(dir, {recursive: true, force: true});
  }
});

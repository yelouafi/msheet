import fs from 'node:fs';

const [probePath, logPath, outputPath] = process.argv.slice(2);
if (!probePath || !logPath) throw Error('Usage: summarize-native-weak-tables.mjs PROBE.json NATIVE.log [OUTPUT.json]');
const probe = JSON.parse(fs.readFileSync(probePath, 'utf8'));
const events = [], dumps = [];
let activeDump;
const pointer = value => value.toLowerCase().replace(/^0x/, '').replace(/^0+/, '') || '0';
for (const line of fs.readFileSync(logPath, 'utf8').split('\n')) {
  if (line.startsWith('MSHEET_WEAK_TABLE ')) {
    const event = JSON.parse(line.slice('MSHEET_WEAK_TABLE '.length));
    for (const key of ['startUs', 'totalEndUs', 'totalUs', 'oldCapacity', 'newCapacity', 'oldLive', 'oldDeleted', 'newLive', 'newDeleted'])
      if (!Number.isFinite(event[key]) || event[key] < 0) throw Error('Invalid native event field: ' + key);
    const index = events.push(event) - 1;
    activeDump?.events.push(index);
  }
  const header = /^Ownership native table (before|after) (\d+) ([\d.e+-]+)$/.exec(line);
  if (header) {
    activeDump = {phase: header[1], registration: Number(header[2]), jsCallMs: Number(header[3]), events: []};
    dumps.push(activeDump);
  }
  const address = / - table: (0x[\da-f]+).*EPHEMERON_HASH_TABLE_TYPE/i.exec(line);
  if (address && activeDump) activeDump.table = pointer(address[1]);
}
// CpuProfile::GetStartTime and these native probes both use base::TimeTicks.
// The request/ack bounds are conservative; report possible overlap, not exact GC.
const origin = probe.profileOrigin;
const offsetLow = origin && origin.startUs - origin.afterMs * 1000;
const offsetHigh = origin && origin.startUs - origin.beforeMs * 1000;
function possibleGC(startUs, endUs) {
  if (!origin || startUs < 0 || endUs < 0) return null;
  const startMs = (startUs - offsetHigh) / 1000, endMs = (endUs - offsetLow) / 1000;
  return (probe.gc ?? []).filter(gc => gc.startMs < endMs && gc.startMs + gc.durationMs > startMs);
}
const associated = [];
for (const before of dumps.filter(d => d.phase === 'before')) {
  const after = dumps.find(d => d.phase === 'after' && d.registration === before.registration);
  if (!after?.table || !before.table) continue;
  for (const index of before.events) {
    const event = events[index];
    if (pointer(event.old) !== before.table || pointer(event.new) !== after.table) continue;
    const phases = Object.fromEntries(['put', 'allocate', 'populate', 'cleanup', 'clear', 'total'].map(phase => {
      const startUs = phase === 'total' || phase === 'put' ? event.startUs : event[phase + 'StartUs'];
      const endUs = phase === 'total' ? event.totalEndUs : phase === 'put' ? event.putEndUs : event[phase + 'EndUs'];
      const cpu = event[phase + 'CpuUs'];
      return [phase, {wallMs: event[phase + 'Us'] / 1000, threadCpuMs: cpu >= 0 ? cpu / 1000 : null,
        wallMinusThreadCpuMs: cpu >= 0 ? (event[phase + 'Us'] - cpu) / 1000 : null,
        possibleRecordedGC: possibleGC(startUs, endUs)}];
    }));
    associated.push({registration: before.registration, jsCallMs: after.jsCallMs, eventIndex: index,
      oldTable: before.table, newTable: after.table, replaced: event.replaced ?? null,
      oldCapacity: event.oldCapacity, oldLive: event.oldLive, oldDeleted: event.oldDeleted,
      oldLiveAfterPut: event.oldLiveAfterPut, oldDeletedAfterPut: event.oldDeletedAfterPut,
      newCapacity: event.newCapacity, newLive: event.newLive, newDeleted: event.newDeleted, phases});
  }
}
const output = {scope: 'Native phase diagnostics from a custom source-matched engine; not production browser latency. Allocation/population/cleanup are nested inside Put. Thread CPU excludes other threads; wall minus CPU does not identify a wait cause. Address matching requires adjacent before/after dumps and can fail when GC moves a table.',
  clockBoundMs: origin ? origin.afterMs - origin.beforeMs : null,
  events, associatedOwnershipCalls: associated};
if (outputPath) fs.writeFileSync(outputPath, JSON.stringify(output, null, 2) + '\n');
console.log(JSON.stringify({nativeEvents: events.length, associatedOwnershipCalls: associated}, null, 2));

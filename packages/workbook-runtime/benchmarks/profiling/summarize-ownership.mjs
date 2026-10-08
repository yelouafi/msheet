import fs from 'node:fs';

const file = process.argv[2];
if (!file) throw Error('Pass a Chrome ownership probe JSON with traceClock metadata.');
const run = JSON.parse(fs.readFileSync(file, 'utf8'));
if (!run.traceClock) throw Error('Probe has no trace/performance clock marker.');
const prefix = file.replace(/\.json$/, '');
const {traceEvents} = JSON.parse(fs.readFileSync(prefix + '.trace.json', 'utf8'));
const profile = JSON.parse(fs.readFileSync(prefix + '.cpuprofile', 'utf8'));
const nodes = new Map(profile.nodes.map(node => [node.id, node]));
const clock = run.traceClock;
const offsetLowUs = clock.traceUs - clock.afterMs * 1000;
const offsetHighUs = clock.traceUs - clock.beforeMs * 1000;
function unionDuration(intervals) {
  intervals.sort((a, b) => a[0] - b[0]);
  let total = 0, end = -Infinity;
  for (const [start, stop] of intervals) {total += Math.max(0, stop - Math.max(start, end)); end = Math.max(end, stop);}
  return total;
}
const calls = run.ownershipTotals.stalls.filter(call => call.ms >= 20).map(call => {
  // Conservative clock bounds; no assumed profile-start midpoint.
  const lo = offsetLowUs + call.startMs * 1000;
  const hi = offsetHighUs + (call.startMs + call.ms) * 1000;
  const events = traceEvents.filter(event => event.tid === clock.rendererThread &&
    ['MinorGC', 'MajorGC'].includes(event.name) && event.dur && event.ts < hi && event.ts + event.dur > lo);
  const overlap = unionDuration(events.map(event => [Math.max(lo, event.ts), Math.min(hi, event.ts + event.dur)])) / 1000;
  const weight = new Map(); let at = profile.startTime;
  for (let i = 0; i < profile.samples.length; i++) {
    const end = at + profile.timeDeltas[i];
    if (at < hi && end > lo) {
      const frame = nodes.get(profile.samples[i]).callFrame;
      const key = JSON.stringify([frame.functionName, frame.url]);
      weight.set(key, (weight.get(key) ?? 0) + Math.max(0, Math.min(hi, end) - Math.max(lo, at)) / 1000);
    }
    at = end;
  }
  return {...call, conservativeTraceWindowUs: [lo, hi], rendererGCOverlapMs: overlap,
    rendererGCEvents: events.map(({name, ts, dur}) => ({name, ts, dur})),
    sampledFrames: [...weight].sort((a, b) => b[1] - a[1]).slice(0, 5).map(([key, sampledMs]) => {
      const [functionName, url] = JSON.parse(key); return {functionName, url, sampledMs};
    })};
});
console.log(JSON.stringify({file, clockBoundWidthMs: clock.afterMs - clock.beforeMs,
  scope: 'Direct call timers matched to conservative trace-clock bounds; renderer top-level MinorGC/MajorGC interval union, not nested/background GC sums. CPU frames use sampled wall-time weights and do not resolve native engine work or OS waits.', calls}, null, 2));

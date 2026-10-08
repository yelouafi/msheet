import fs from 'node:fs';
import {pathToFileURL} from 'node:url';

function statistics(samples) {
  if (!samples.length) return {samples: 0, medianMs: null, p95Ms: null, maxMs: null, totalMs: 0};
  const times = samples.map(s => s.ms).sort((a, b) => a - b), mid = Math.floor(times.length / 2);
  return {samples: times.length, medianMs: (times[mid] + times[Math.floor((times.length - 1) / 2)]) / 2,
    p95Ms: times[Math.ceil(times.length * .95) - 1], maxMs: times.at(-1), totalMs: times.reduce((a, b) => a + b, 0)};
}
function unionDuration(intervals) {
  intervals.sort((a, b) => a[0] - b[0]);
  let sum = 0, end = -Infinity;
  for (const [start, stop] of intervals) {sum += Math.max(0, stop - Math.max(start, end)); end = Math.max(end, stop);}
  return sum;
}
export function summarizeMatrixSequence(run, trace, profile) {
  if (!run.sequence) throw Error('Sequence timing metadata is required');
  if (run.traceClock && (!trace || !profile)) throw Error('Both trace and CPU profile are required for clock matching');
  const clock = run.traceClock, nodes = new Map(profile?.nodes.map(n => [n.id, n]) ?? []);
  function correlate(startMs, endMs) {
    if (!clock) return null;
    const lo = clock.traceUs - clock.afterMs * 1000 + startMs * 1000;
    const hi = clock.traceUs - clock.beforeMs * 1000 + endMs * 1000;
    const gc = trace.traceEvents.filter(e => e.tid === clock.rendererThread && ['MinorGC', 'MajorGC'].includes(e.name) && e.dur && e.ts < hi && e.ts + e.dur > lo);
    const weights = new Map(); let at = profile.startTime;
    for (let i = 0; i < profile.samples.length; i++) {
      const end = at + profile.timeDeltas[i];
      if (at < hi && end > lo) {
        const frame = nodes.get(profile.samples[i])?.callFrame;
        if (!frame) throw Error('Missing CPU sample node');
        const key = JSON.stringify([frame.functionName, frame.url]);
        weights.set(key, (weights.get(key) ?? 0) + Math.max(0, Math.min(hi, end) - Math.max(lo, at)) / 1000);
      }
      at = end;
    }
    return {conservativeTraceWindowUs: [lo, hi], rendererGCOverlapMs: unionDuration(gc.map(e => [Math.max(lo, e.ts), Math.min(hi, e.ts + e.dur)])) / 1000,
      rendererGCEvents: gc.map(({name, ts, dur}) => ({name, ts, dur})), sampledFrames: [...weights].sort((a, b) => b[1] - a[1]).slice(0, 5).map(([key, sampledMs]) => {
        const [functionName, url] = JSON.parse(key);return {functionName, url, sampledMs};
      })};
  }
  function span(sample) {
    return {label: sample.label, ordinal: sample.ordinal, step: sample.step ?? null, measuredStep: sample.measuredStep ?? null,
      startMs: sample.startMs, endMs: sample.endMs, ms: sample.ms,
      registrationBefore: sample.registrationBefore, registrationAfter: sample.registrationAfter,
      registrationCalls: sample.registrationBefore === null ? null : sample.registrationAfter - sample.registrationBefore,
      ownershipStalls: (sample.probe?.ownershipStalls ?? []).filter(s => s.ms >= 20).map(s => ({...s, trace: correlate(s.startMs, s.startMs + s.ms)})),
      trace: correlate(sample.startMs, sample.endMs)};
  }
  return {scope: 'Setup/warmup/measured execute timers and full sequence elapsed, with guards/disposal outside execute. Cumulative registrations are activity, not live objects. Trace correlation uses conservative marker bounds; top-level renderer MinorGC/MajorGC union. CPU weights are sampled wall time, not resolved native work. Slow-span threshold is reporting only, not an acceptance gate.',
    sequence: run.sequence, clockBoundWidthMs: clock ? clock.afterMs - clock.beforeMs : null,
    results: run.results.map(r => ({shape: r.shape, setupInclusiveMs: r.setupInclusiveMs, elapsedMs: r.elapsedMs,
      setup: span(r.setup), warmups: statistics(r.allSamples.filter(s => s.label === 'warmup')), measured: statistics(r.samples),
      topEdits: [...r.allSamples].sort((a, b) => b.ms - a.ms).slice(0, 3).map(span),
      slowSpans: [r.setup, ...r.allSamples].filter(s => s.ms >= 75).map(span)}))};
}
if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) {
  const file = process.argv[2];
  if (!file) throw Error('Usage: summarize-matrix-sequence.mjs RUN.json [OUTPUT.json]');
  const run = JSON.parse(fs.readFileSync(file, 'utf8')), prefix = file.replace(/\.json$/, '');
  const output = summarizeMatrixSequence(run, run.traceClock ? JSON.parse(fs.readFileSync(prefix + '.trace.json', 'utf8')) : null,
    run.traceClock ? JSON.parse(fs.readFileSync(prefix + '.cpuprofile', 'utf8')) : null);
  if (process.argv[3]) fs.writeFileSync(process.argv[3], JSON.stringify(output, null, 2) + '\n');
  console.log(JSON.stringify(output, null, 2));
}

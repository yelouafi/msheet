import fs from 'node:fs';
import {Session} from 'node:inspector';
import {PerformanceObserver} from 'node:perf_hooks';
import {getHeapStatistics} from 'node:v8';
import {runOwnershipWorkload} from 'msheet-source:packages/workbook-runtime/benchmarks/profiling/ownership-workload.mjs';

const session = new Session(); session.connect();
const post = method => new Promise((resolve, reject) => session.post(method, (error, result) => error ? reject(error) : resolve(result)));
const gc = [], observer = new PerformanceObserver(list => {
  for (const entry of list.getEntries()) gc.push({startMs: entry.startTime, durationMs: entry.duration, kind: entry.detail.kind});
});
observer.observe({entryTypes: ['gc']});
// --prof and the inspector sampler interfere; use one sampler per diagnostic run.
const captureCPU = process.env.PROBE_NATIVE_ONLY !== '1';
const beforeMs = performance.now();
if (captureCPU) {await post('Profiler.enable'); await post('Profiler.start');}
const afterMs = performance.now();
const workload = await runOwnershipWorkload({count: Number(process.env.FORMULA_COUNT ?? 10_000),
  steps: Number(process.env.PROBE_STEPS ?? 60), cycles: Number(process.env.PROBE_CYCLES ?? 1),
  historyLimit: process.env.PROBE_HISTORY === 'all' ? 'all' : Number(process.env.PROBE_HISTORY ?? 0),
  heap: async stage => {
    if (process.env.PROBE_COLLECT_ENDPOINTS === '1' && ['history-retained', 'history-released', 'disposed'].includes(stage)) {
      if (!globalThis.gc) throw Error('Endpoint collection requires --expose-gc');
      for (let job = 0; job < 4; job++) {await new Promise(resolve => setTimeout(resolve, 0)); globalThis.gc();}
    }
    return {...process.memoryUsage(), v8: getHeapStatistics()};
  }});
const profile = captureCPU ? (await post('Profiler.stop')).profile : null; session.disconnect();
await new Promise(resolve => setTimeout(resolve, 10)); observer.disconnect();
for (const sample of workload.samples) sample.gc = gc.filter(e => e.startMs >= sample.startMs && e.startMs < sample.endMs);
const output = {measuredCommit: process.env.PROBE_COMMIT ?? 'worktree', registry: process.env.PROBE_REGISTRY ?? 'original', runtime: process.version,
  sourceRoot: process.env.MSHEET_SOURCE_ROOT, v8: process.versions.v8,
  callerAttribution: process.env.PROBE_OWNERSHIP_CALLERS === '1',
  endpointCollection: process.env.PROBE_COLLECT_ENDPOINTS === '1',
  engine: 'Node/V8', profileOrigin: profile && {beforeMs, afterMs, startUs: profile.startTime}, gc, ...workload};
if (profile && process.env.PROBE_PROFILE) fs.writeFileSync(process.env.PROBE_PROFILE, JSON.stringify(profile));
if (process.env.PROBE_OUTPUT) fs.writeFileSync(process.env.PROBE_OUTPUT, JSON.stringify(output, null, 2) + '\n');
console.log(JSON.stringify({engine: output.engine, count: output.count, steps: output.steps, cycles: output.cycles,
  historyLimit: output.historyLimit, summary: output.summary, registrations: output.ownershipTotals?.registrationCalls}));

import {resolve} from 'node:path';
import {instrumentCalculationSource, instrumentReadIndexSource} from './instrument-calculation.mjs';
import {instrumentOwnershipSource} from './instrument-ownership.mjs';

const root = resolve(import.meta.dir, '../../../..');
const sourceRoot = resolve(process.env.MSHEET_SOURCE_ROOT ?? root);
const instrument = process.env.PROBE_INSTRUMENT !== '0';
const options = {count: Number(process.env.FORMULA_COUNT ?? 10_000), steps: Number(process.env.PROBE_STEPS ?? 60),
  cycles: Number(process.env.PROBE_CYCLES ?? 1), historyLimit: process.env.PROBE_HISTORY === 'all' ? 'all' : Number(process.env.PROBE_HISTORY ?? 0)};
const entry = resolve(root, '.tmp/ownership-browser-entry.mjs');
await Bun.write(entry, `import {runOwnershipWorkload} from ${JSON.stringify(resolve(sourceRoot, 'packages/workbook-runtime/benchmarks/profiling/ownership-workload.mjs'))};
globalThis.startOwnership = options => {
  globalThis.__ownershipResult = null; globalThis.__ownershipError = null;
  runOwnershipWorkload({...options, heap: stage => new Promise(resolve => {
    globalThis.__ownershipNeedsHeap = stage; globalThis.__ownershipDeliverHeap = resolve;
  })}).then(result => globalThis.__ownershipResult = result, error => globalThis.__ownershipError = String(error.stack ?? error));
};`);
const build = await Bun.build({entrypoints: [entry], target: 'browser', format: 'esm', minify: false,
  plugins: [{name: 'ownership-diagnostics', setup(builder) {
    builder.onResolve({filter: /^@msheet\//}, ({path}) => {
      const [, pkg, ...rest] = path.split('/');
      return {path: resolve(sourceRoot, 'packages', pkg, 'src', rest.length ? rest.join('/') + '.ts' : 'index.ts')};
    });
    builder.onLoad({filter: /\/(?:owned-data|calculation|read-index)\.ts$/}, async ({path}) => {
      let contents = await Bun.file(path).text();
      if (instrument && path.endsWith('/core/src/owned-data.ts')) contents = instrumentOwnershipSource(contents, process.env.PROBE_REGISTRY === 'partitioned');
      if (instrument && path.endsWith('/workbook-runtime/src/features/calculation.ts')) contents = instrumentCalculationSource(contents);
      if (instrument && path.endsWith('/workbook-runtime/src/internal/read-index.ts')) contents = instrumentReadIndexSource(contents);
      return {contents, loader: 'ts'};
    });
  }}]});
if (!build.success) throw Error(build.logs.join('\n'));
const bundle = await build.outputs[0].text();
const server = Bun.serve({hostname: '127.0.0.1', port: 0, fetch(request) {
  if (new URL(request.url).pathname === '/fixture.js') return new Response(bundle, {headers: {'content-type': 'text/javascript'}});
  return new Response('<!doctype html><title>Ownership diagnostics</title><script type="module" src="/fixture.js"></script>', {headers: {'content-type': 'text/html'}});
}});
const backend = process.env.PROBE_BROWSER ?? 'webkit';
const traceEvents: unknown[] = [];
try {
  await using view = new Bun.WebView({backend: backend as 'webkit' | 'chrome', dataStore: 'ephemeral', console: (type, ...args) => {if (type === 'error') console.error(...args);}});
  await view.navigate(`http://127.0.0.1:${server.port}`);
  const deadline = Date.now() + 240_000;
  while (!await view.evaluate('typeof startOwnership === "function"')) {
    if (Date.now() > deadline) throw Error('Fixture import timed out');
    await Bun.sleep(20);
  }
  let version: unknown = null;
  if (backend === 'chrome') {
    version = await view.cdp('Browser.getVersion');
  }
  if (backend === 'chrome' && instrument) {
    view.addEventListener('Tracing.dataCollected', (event: any) => {traceEvents.push(...event.data.value);});
    await view.cdp('Profiler.enable'); await view.cdp('Profiler.start');
    await view.cdp('Tracing.start', {categories: 'devtools.timeline,v8,blink.user_timing,disabled-by-default-v8.gc', transferMode: 'ReportEvents'});
  }
  const browser = await view.evaluate('JSON.stringify({userAgent:navigator.userAgent,timeOrigin:performance.timeOrigin})');
  const traceClock = backend === 'chrome' && instrument ? JSON.parse(String(await view.evaluate(`(() => {
    const beforeMs=performance.now();performance.mark('ownership-probe-origin');
    return JSON.stringify({beforeMs,afterMs:performance.now(),marker:'ownership-probe-origin'});
  })()`))) : null;
  await view.evaluate(`startOwnership(${JSON.stringify(options)})`);
  let workload: any;
  while (!workload) {
    const status = JSON.parse(String(await view.evaluate('JSON.stringify({needsHeap:globalThis.__ownershipNeedsHeap,error:globalThis.__ownershipError,result:globalThis.__ownershipResult})')));
    if (status.error) throw Error(status.error);
    if (status.result) {workload = status.result; break;}
    if (status.needsHeap) {
      if (backend === 'chrome' && process.env.PROBE_COLLECT_ENDPOINTS === '1' && ['history-retained', 'history-released', 'disposed'].includes(status.needsHeap)) {
        await view.cdp('HeapProfiler.collectGarbage');
      }
      const heap = backend === 'chrome' ? await view.cdp('Runtime.getHeapUsage') : null;
      await view.evaluate(`(() => {globalThis.__ownershipNeedsHeap=false;globalThis.__ownershipDeliverHeap(${JSON.stringify(heap)});})()`);
    }
    if (Date.now() > deadline) throw Error('Ownership workload timed out');
    await Bun.sleep(20);
  }
  if (backend === 'chrome' && instrument) {
    const {profile} = await view.cdp('Profiler.stop') as any;
    if (process.env.PROBE_PROFILE) await Bun.write(process.env.PROBE_PROFILE, JSON.stringify(profile));
    const ended = new Promise<void>(resolve => view.addEventListener('Tracing.tracingComplete', () => resolve(), {once: true}));
    await view.cdp('Tracing.end');
    let flushTimeout: ReturnType<typeof setTimeout>;
    try {await Promise.race([ended, new Promise((_, reject) => {flushTimeout = setTimeout(() => reject(Error('Trace flush timed out')), 10_000);})]);}
    finally {clearTimeout(flushTimeout!);}
    if (process.env.PROBE_TRACE) await Bun.write(process.env.PROBE_TRACE, JSON.stringify({traceEvents}));
    const marker = (traceEvents as any[]).find(event => event.name === traceClock.marker && event.cat?.includes('blink.user_timing'));
    if (!marker) throw Error('Missing ownership trace clock marker');
    traceClock.traceUs = marker.ts; traceClock.rendererThread = marker.tid;
  }
  const output = {measuredCommit: process.env.PROBE_COMMIT ?? 'worktree', registry: process.env.PROBE_REGISTRY ?? 'original', engine: backend === 'chrome' ? 'Chrome/V8 browser' : 'WKWebView/JavaScriptCore browser',
    sourceRoot, instrumented: instrument, endpointCollection: process.env.PROBE_COLLECT_ENDPOINTS === '1',
    browser: JSON.parse(String(browser)), version, traceClock, heapAndTraceAvailability: backend === 'chrome'
      ? instrument ? 'CDP heap stages, CPU profile and trace' : 'CDP heap stages; profiling and source hooks disabled'
      : instrument ? 'Direct call/transaction/phase timers only; no WebKit inspector bridge or JS heap/GC capture' : 'Transaction timers only; profiling and source hooks disabled', ...workload};
  if (process.env.PROBE_OUTPUT) await Bun.write(process.env.PROBE_OUTPUT, JSON.stringify(output, null, 2) + '\n');
  console.log(JSON.stringify({engine: output.engine, ...options, summary: output.summary, registrations: output.ownershipTotals?.registrationCalls}));
} finally {server.stop(true);}

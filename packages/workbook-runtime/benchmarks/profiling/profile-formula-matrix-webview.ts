import {resolve} from 'node:path';
import {instrumentOwnershipSource} from './instrument-ownership.mjs';
import {instrumentMatrixSequence} from './instrument-matrix.mjs';

// Run the existing matrix and every value/stamp/trace guard in the browser.
// By default no source timing hooks, CPU sampler or forced collection are installed.
const root = resolve(import.meta.dir, '../../../..');
const sourceRoot = resolve(process.env.MSHEET_SOURCE_ROOT ?? root);
const instrumentOwnership = process.env.PROBE_OWNERSHIP === '1';
const sequence = process.env.PROBE_SEQUENCE === '1';
const captureTrace = !!process.env.PROBE_TRACE;
if (captureTrace && process.env.PROBE_BROWSER !== 'chrome') throw Error('Trace capture requires Chrome');
const matrixPath = resolve(sourceRoot, 'packages/workbook-runtime/benchmarks/formula-recalc-matrix.ts');
const shapes = (process.env.PROBE_SHAPES ?? 'chain-equivalent,branch-switch,range-disjoint').split(',');
const allowed = ['fanout', 'chain-equivalent', 'chain-source', 'chain-changing', 'branch-same', 'branch-switch', 'range-disjoint'];
if (!shapes.length || shapes.some(shape => !allowed.includes(shape))) throw Error('Unknown matrix shape');
const options = {count: Number(process.env.FORMULA_COUNT ?? 10_000), warmups: Number(process.env.FORMULA_WARMUPS ?? 5), iterations: Number(process.env.FORMULA_ITERATIONS ?? 20), branchSteps: process.env.PROBE_BRANCH_STEPS === undefined ? null : Number(process.env.PROBE_BRANCH_STEPS)};
if (options.branchSteps !== null && (!sequence || !Number.isSafeInteger(options.branchSteps) || options.branchSteps < 0)) throw Error('PROBE_BRANCH_STEPS requires sequence mode and a nonnegative integer');
const entry = resolve(root, '.tmp/formula-matrix-browser-entry.mjs');
await Bun.write(entry, `globalThis.__matrixOptions=${JSON.stringify(options)};
globalThis.startMatrix=()=>{globalThis.__matrixPromise=import(${JSON.stringify(matrixPath)}).catch(error => globalThis.__matrixError=String(error.stack));};`);
const build = await Bun.build({entrypoints: [entry], target: 'browser', format: 'esm', minify: false,
  plugins: [{name: 'browser-matrix', setup(builder) {
    builder.onResolve({filter: /^@msheet\//}, ({path}) => {
      const [, pkg, ...rest] = path.split('/');
      return {path: resolve(sourceRoot, 'packages', pkg, 'src', rest.length ? rest.join('/') + '.ts' : 'index.ts')};
    });
    builder.onResolve({filter: /^node:assert\/strict$/}, () => ({path: 'matrix-assert', namespace: 'matrix'}));
    // The matrix uses these three assertion forms, over numbers and plain trace
    // arrays with fixed field order. Do not use this shim as a general Node assert.
    builder.onLoad({filter: /.*/, namespace: 'matrix'}, () => ({loader: 'js', contents: `
      function check(condition) {if (!condition) throw Error('Browser matrix assertion failed');}
      check.equal=(actual, expected)=>check(Object.is(actual, expected));
      check.deepEqual=(actual, expected)=>check(JSON.stringify(actual)===JSON.stringify(expected));
      export default check;`}));
    if (instrumentOwnership) builder.onLoad({filter: /\/core\/src\/owned-data\.ts$/}, async ({path}) => ({
      loader: 'ts', contents: instrumentOwnershipSource(await Bun.file(path).text()),
    }));
    builder.onLoad({filter: /\/formula-recalc-matrix\.ts$/}, async ({path}) => {
      let contents = await Bun.file(path).text();
      for (const anchor of ['const shapes = ', 'console.log(JSON.stringify(', '}, null, 2));'])
        if (!contents.includes(anchor)) throw Error('Missing matrix source anchor: ' + anchor);
      if (sequence) contents = instrumentMatrixSequence(contents, {ownership: instrumentOwnership});
      contents = contents.replace(/const shapes = .* as const;/, 'const shapes = ' + JSON.stringify(shapes) + ' as const;')
        .replace("process.env.FORMULA_COUNT", 'globalThis.__matrixOptions.count')
        .replace("process.env.FORMULA_WARMUPS", 'globalThis.__matrixOptions.warmups')
        .replace("process.env.FORMULA_ITERATIONS", 'globalThis.__matrixOptions.iterations')
        .replace('process.version', 'navigator.userAgent').replace('process.platform', 'navigator.platform').replace('process.arch', '"browser"')
        .replace('console.log(JSON.stringify(', 'globalThis.__matrixResult = ').replace('}, null, 2));', '};');
      if (instrumentOwnership && !sequence) {
        const execute = 'const result = await runtime.execute({kind: "cells.write", sheetId, writes: [{row: editRow, col: 0, input}]});';
        if (!contents.includes(execute) || !contents.includes('const start = performance.now();')) throw Error('Missing matrix probe boundary');
        contents = contents.replace('const start = performance.now();', 'const probe = {counts: {}}; globalThis.__calcProbe=probe; const start = performance.now();')
          .replace(execute, 'let result; try {' + execute.replace('const result =', 'result =') + '} finally {globalThis.__calcProbe=undefined;}')
          .replace('samples.push({ms,', 'samples.push({...probe, ms,');
      }
      return {contents, loader: 'ts'};
    });
  }}]});
if (!build.success) throw Error(build.logs.join('\n'));
const bundle = await build.outputs[0].text();
const server = Bun.serve({hostname: '127.0.0.1', port: 0, fetch(request) {
  return new URL(request.url).pathname === '/fixture.js' ? new Response(bundle, {headers: {'content-type': 'text/javascript'}})
    : new Response('<!doctype html><title>Formula matrix</title><script type="module" src="/fixture.js"></script>', {headers: {'content-type': 'text/html'}});
}});
const backend = process.env.PROBE_BROWSER ?? 'webkit';
const traceEvents: any[] = [];
let traceClock: any = null;
try {
  await using view = new Bun.WebView({backend: backend as 'webkit' | 'chrome', dataStore: 'ephemeral'});
  await view.navigate(`http://127.0.0.1:${server.port}`);
  const deadline = Date.now() + 240_000;
  while (!await view.evaluate('typeof startMatrix === "function"')) {
    if (Date.now() > deadline) throw Error('Browser matrix entry timed out');
    await Bun.sleep(20);
  }
  if (captureTrace) {
    view.addEventListener('Tracing.dataCollected', (event: any) => {traceEvents.push(...event.data.value);});
    await view.cdp('Profiler.enable'); await view.cdp('Profiler.start');
    await view.cdp('Tracing.start', {categories: 'devtools.timeline,v8,blink.user_timing,disabled-by-default-v8.gc', transferMode: 'ReportEvents'});
    traceClock = JSON.parse(String(await view.evaluate(`(() => {
      const beforeMs=performance.now();performance.mark('matrix-probe-origin');
      return JSON.stringify({beforeMs,afterMs:performance.now(),marker:'matrix-probe-origin'});
    })()`)));
  }
  await view.evaluate('startMatrix()');
  let result: any;
  while (!result) {
    const state = JSON.parse(String(await view.evaluate('JSON.stringify({result:globalThis.__matrixResult,error:globalThis.__matrixError})')));
    if (state.error) throw Error(state.error);
    result = state.result;
    if (!result && Date.now() > deadline) throw Error('Browser matrix timed out');
    if (!result) await Bun.sleep(25);
  }
  if (captureTrace) {
    const {profile} = await view.cdp('Profiler.stop') as any;
    if (process.env.PROBE_PROFILE) await Bun.write(process.env.PROBE_PROFILE, JSON.stringify(profile));
    const ended = new Promise<void>(resolve => view.addEventListener('Tracing.tracingComplete', () => resolve(), {once: true}));
    await view.cdp('Tracing.end');
    let flushTimeout: ReturnType<typeof setTimeout>;
    try {await Promise.race([ended, new Promise((_, reject) => {flushTimeout = setTimeout(() => reject(Error('Trace flush timed out')), 10_000);})]);}
    finally {clearTimeout(flushTimeout!);}
    await Bun.write(process.env.PROBE_TRACE!, JSON.stringify({traceEvents}));
    const marker = traceEvents.find(event => event.name === traceClock.marker && event.cat?.includes('blink.user_timing'));
    if (!marker) throw Error('Missing matrix trace clock marker');
    traceClock.traceUs = marker.ts; traceClock.rendererThread = marker.tid;
  }
  const output = {sourceRoot, sequenceOptions: sequence ? options : null, traceClock, measuredCommit: process.env.PROBE_COMMIT ?? 'worktree', backend,
    version: backend === 'chrome' ? await view.cdp('Browser.getVersion') : null, instrumented: instrumentOwnership,
    ownershipTotals: instrumentOwnership ? JSON.parse(String(await view.evaluate('JSON.stringify(globalThis.__ownershipProbe)'))) : undefined, ...result};
  if (process.env.PROBE_OUTPUT) await Bun.write(process.env.PROBE_OUTPUT, JSON.stringify(output, null, 2) + '\n');
  console.log(JSON.stringify({backend, shapes: result.results.map((r: any) => ({shape: r.shape, medianMs: r.medianMs, maxMs: r.maxMs}))}));
} finally {server.stop(true);}

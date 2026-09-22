import {afterAll, beforeAll, expect, test} from "bun:test";
import {resolve} from "node:path";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";

const VLRP_ROW_COUNT = 9_989;
const VLRP_FIELD_COUNT = 13;
const AUTOSAVE_BUDGET_MS = 1_500;
const MAIN_THREAD_GAP_BUDGET_MS = 75;
const dist = resolve(import.meta.dir, "../../dist");
let server: ReturnType<typeof Bun.serve>, origin: string;
beforeAll(async () => {
  if (!await Bun.file(resolve(dist, "index.html")).exists()) throw Error("Build @msheet/app before this benchmark.");
  const instrumentation = `<script>
    window.__persistenceBench = {};
    const NativeWorker = window.Worker;
    window.Worker = class extends NativeWorker {
      constructor(...args) {super(...args); this.nativeSave = args[1]?.name === 'msheet-native-export';
        if (this.nativeSave) this.addEventListener('message', () => {window.__persistenceBench.workerFinished = performance.now();});}
      postMessage(...args) {
        if (!this.nativeSave) return super.postMessage(...args);
        const started = performance.now(), metrics = window.__persistenceBench;
        if (metrics.requestId !== args[0].id) {
          metrics.requestId = args[0].id; metrics.workerStarted = started;
          metrics.postMessageMs = 0; metrics.maxPostMessageMs = 0; metrics.messages = 0;
        }
        super.postMessage(...args);
        const duration = performance.now() - started;
        metrics.postMessageMs += duration; metrics.maxPostMessageMs = Math.max(metrics.maxPostMessageMs, duration); metrics.messages++;
        if (args[0].kind === "finish" || args[0].kind === undefined) metrics.transferFinished = performance.now();
      }
    };
    const put = IDBObjectStore.prototype.put;
    IDBObjectStore.prototype.put = function(...args) {
      const started = performance.now(); window.__persistenceBench.storageStarted = started;
      try {return put.apply(this, args);}
      finally {window.__persistenceBench.indexedDbPutMs = performance.now() - started;}
    };
  </script>`;
  const html = (await Bun.file(resolve(dist, "index.html")).text()).replace('<head>', '<head>' + instrumentation);
  server = Bun.serve({hostname: "127.0.0.1", port: 0, async fetch(request) {
    const path = new URL(request.url).pathname;
    if (path !== "/" && !/^\/assets\/[^/]+$/.test(path)) return new Response("Not found", {status: 404});
    if (path === "/") return new Response(html, {headers: {"content-type": "text/html"}});
    return new Response(Bun.file(resolve(dist, path === "/" ? "index.html" : path.slice(1))));
  }});
  origin = `http://127.0.0.1:${server.port}`;
});
afterAll(() => server?.stop(true));

async function wait(view: Bun.WebView, expression: string) {
  const deadline = Date.now() + 20_000;
  while (Date.now() < deadline) {
    if (await view.evaluate(expression)) return;
    await Bun.sleep(25);
  }
  throw Error(`Timed out: ${expression}; page: ${await view.evaluate("JSON.stringify({body: document.body.innerText, inputs: Array.from(document.querySelectorAll('input, textarea')).map(input => [input.getAttribute('aria-label'), input.value, input.getAttribute('aria-invalid')])})")}`);
}
const saved = `document.querySelector('[role="status"]')?.textContent === 'Saved locally'`;

test("keeps VLRP-scale autosave responsive and restores it from IndexedDB", async () => {
  await using view = new Bun.WebView({width: 1_000, height: 700, dataStore: "ephemeral"});
  try {
    await view.navigate(origin);
    await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
    // Overlap one row so each anchor exists before paste extends the sheet.
    for (let firstRow = 0; firstRow < VLRP_ROW_COUNT; firstRow += 999) {
      await view.evaluate(`(() => {
        const input = document.querySelector('[data-testid="active-cell-label"]'); input.focus();
        Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, 'A${firstRow + 1}');
        input.dispatchEvent(new Event('input', {bubbles: true}));
      })()`);
      await view.evaluate(`document.querySelector('[data-testid="active-cell-label"]').dispatchEvent(new KeyboardEvent('keydown', {key: 'Enter', bubbles: true, cancelable: true}))`);
      await wait(view, `document.querySelector('[data-testid="active-cell-label"]')?.value === 'A${firstRow + 1}' && document.activeElement !== document.querySelector('[data-testid="active-cell-label"]')`);
      await view.evaluate(`(() => {
        const rows = Array.from({length: ${Math.min(1000, VLRP_ROW_COUNT - firstRow)}}, (_, offset) => {const row = offset + ${firstRow}; return Array.from({length: ${VLRP_FIELD_COUNT}}, (_, col) => {
          if (row === 0) return 'Field ' + col;
          if (col === 0) return 'Act-' + row;
          if (col === 1) return ['MA', 'FR', 'EU'][row % 3];
          if (col === 2) return ['Order', 'Decree', 'Law', 'Circular'][row % 4];
          if (col === 12) return 'Legal act description ' + (row % 2500) + ' '
            + 'regulatory provision and publication metadata '.repeat(18);
          return (row + col) % 4 === 0 ? '' : 'Category-' + col + '-' + (row % 20);
        });});
        const clipboardData = new DataTransfer();
        clipboardData.setData('text/plain', rows.map(row => row.map(value => '"' + value.replaceAll('"', '""') + '"').join('\\t')).join('\\n'));
        const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
        grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData}));
      })()`);
      await wait(view, `${saved} && document.querySelector('textarea[aria-label="Formula bar"]')?.value === '${firstRow === 0 ? "Field 0" : `Act-${firstRow}`}'`);
    }
    await view.evaluate(`(() => {
      const input = document.querySelector('[data-testid="active-cell-label"]'); input.focus();
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, 'A1');
      input.dispatchEvent(new Event('input', {bubbles: true}));
    })()`);
    await view.evaluate(`document.querySelector('[data-testid="active-cell-label"]').dispatchEvent(new KeyboardEvent('keydown', {key: 'Enter', bubbles: true, cancelable: true}))`);
    await wait(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === 'Field 0'`);
    // Measure a real edit through the completed IndexedDB transaction. The full
    // populated document must be prepared, serialized and saved, not just a delta.
    const result = JSON.parse(String(await view.evaluate(`new Promise((resolve, reject) => {
      let last = performance.now(), maximum = 0, samples = 0, gapFromMs = 0, gapToMs = 0, inputPublishedMs = null;
      const started = last;
      const sample = () => {
        const now = performance.now();
        if (now - last > maximum) {maximum = now - last; gapFromMs = last - started; gapToMs = now - started;}
        last = now; samples++;
      };
      const sampler = setInterval(sample, 8);
      const cleanup = () => {clearInterval(sampler); clearTimeout(timeout); observer.disconnect();};
      const observer = new MutationObserver(() => {
        if (inputPublishedMs === null && document.querySelector('textarea[aria-label="Formula bar"]')?.value === 'Updated field') inputPublishedMs = performance.now() - started;
        if (${saved} && document.querySelector('textarea[aria-label="Formula bar"]')?.value === 'Updated field') {
          sample(); const autosaveMs = performance.now() - started; cleanup();
          resolve(JSON.stringify({autosaveMs, autosaveResponsivenessSamples: samples, maxAutosaveMainThreadGapMs: maximum, gapFromMs, gapToMs, inputPublishedMs,
            transferFinishedMs: window.__persistenceBench.transferFinished - started,
            storageStartedMs: window.__persistenceBench.storageStarted - started,
            beforeWorkerMs: window.__persistenceBench.workerStarted - started,
            workerMs: window.__persistenceBench.workerFinished - window.__persistenceBench.workerStarted,
            postMessageMs: window.__persistenceBench.postMessageMs, maxPostMessageMs: window.__persistenceBench.maxPostMessageMs,
            transferMessages: window.__persistenceBench.messages, indexedDbPutMs: window.__persistenceBench.indexedDbPutMs}));
        }
      });
      observer.observe(document.body, {subtree: true, childList: true, characterData: true});
      const timeout = setTimeout(() => {cleanup(); reject(Error('Autosave did not finish'));}, 10000);
      const clipboardData = new DataTransfer(); clipboardData.setData('text/plain', 'Updated field');
      const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
      grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData}));
    })`))) as {autosaveMs: number; autosaveResponsivenessSamples: number; maxAutosaveMainThreadGapMs: number};
    console.log("Compiled VLRP-scale persistence benchmark", result);
    const raw = await view.evaluate(`new Promise((resolve, reject) => {
      const open = indexedDB.open('msheet-persistence', 1); open.onerror = () => reject(open.error);
      open.onsuccess = () => {const db = open.result, transaction = db.transaction('workbooks', 'readonly');
        const request = transaction.objectStore('workbooks').get('workbook-runtime-v2-autosave');
        request.onsuccess = () => resolve(request.result); request.onerror = () => reject(request.error);
        transaction.oncomplete = () => db.close();};
    })`) as string;
    const document = (await new RuntimeMsheetFormatAdapter({}).import(new TextEncoder().encode(raw))).document;
    const cells = document.sheets[document.sheetOrder[0]!]!.cells;
    expect(cells.length).toBeGreaterThan(90_000);
    expect(cells.find(cell => cell.row === 0 && cell.col === 0)?.data.content?.input).toBe("Updated field");
    expect(cells.find(cell => cell.row === VLRP_ROW_COUNT - 1 && cell.col === 0)?.data.content?.input).toBe(`Act-${VLRP_ROW_COUNT - 1}`);
    await view.navigate(origin);
    await wait(view, `${saved} && document.querySelector('textarea[aria-label="Formula bar"]')?.value === 'Updated field'`);
    await view.evaluate(`(() => {
      const input = document.querySelector('[data-testid="active-cell-label"]'); input.focus();
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, 'A${VLRP_ROW_COUNT}');
      input.dispatchEvent(new Event('input', {bubbles: true}));
    })()`);
    await view.evaluate(`document.querySelector('[data-testid="active-cell-label"]').dispatchEvent(new KeyboardEvent('keydown', {key: 'Enter', bubbles: true, cancelable: true}))`);
    await wait(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === 'Act-${VLRP_ROW_COUNT - 1}'`);
    expect(await view.evaluate(`performance.getEntriesByType('resource').some(entry => entry.name.includes('/src/'))`)).toBe(false);
    expect(result.autosaveMs).toBeLessThan(AUTOSAVE_BUDGET_MS);
    expect(result.autosaveResponsivenessSamples).toBeGreaterThan(10);
    expect(result.maxAutosaveMainThreadGapMs).toBeLessThan(MAIN_THREAD_GAP_BUDGET_MS);
  } catch (error) {
    await Bun.write(resolve(import.meta.dir, '../../../../.tmp/persistence-performance-failure.png'), await view.screenshot({format: 'png'}));
    throw error;
  }
}, 60_000);

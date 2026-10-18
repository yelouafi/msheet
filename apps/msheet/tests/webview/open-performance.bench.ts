import {resolve} from "node:path";
import {mkdir} from "node:fs/promises";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {RuntimeWorkbookXlsxAdapter} from "@msheet/workbook-xlsx/runtime";
import {buildOpenFixture, OPEN_BENCHMARK_CASES, type OpenProfile} from "../../../../packages/workbook-runtime/benchmarks/open-fixture";
import {runOpenBenchmarkCases} from "../perf-tools/open-benchmark-runner";

// Deliberately .bench.ts: neither Vitest nor test:webview/verify:change runs it.
// The orchestrator runs on an idle host; fixture construction is never timed.
const dist = resolve(import.meta.dir, "../../../../.tmp/open-bench-dist");
const output = resolve(process.env.MSHEET_OPEN_RESULTS ?? resolve(import.meta.dir, "../../../../.tmp/open-performance.json"));
const html = await Bun.file(resolve(dist, "index.html")).text();
if (!html.includes("__msheetOpenBench")) throw Error("Run bench:open:build first (release builds have no counter).");
const results: Record<string, unknown>[] = [];
let fixtures: Record<string, Uint8Array> = {};
const server = Bun.serve({hostname: "127.0.0.1", port: 0, fetch(request) {
  const path = new URL(request.url).pathname;
  if (path === "/") return new Response(html, {headers: {"content-type": "text/html"}});
  if (path.startsWith("/fixtures/")) {
    const bytes = fixtures[path.slice("/fixtures/".length)];
    return bytes ? new Response(bytes) : new Response("Not found", {status: 404});
  }
  if (/^\/assets\/[^/]+$/.test(path)) return new Response(Bun.file(resolve(dist, path.slice(1))));
  return new Response("Not found", {status: 404});
}});
const origin = `http://127.0.0.1:${server.port}`;
async function persist() {
  await mkdir(resolve(output, ".."), {recursive: true});
  await Bun.write(output, JSON.stringify({recordedAt: new Date().toISOString(), browser: "Bun.WebView / WKWebView",
    bun: Bun.version, platform: process.platform, results}, null, 2));
}
async function wait(view: Bun.WebView, expression: string) {
  const deadline = Date.now() + 600_000;
  while (Date.now() < deadline) {
    if (await view.evaluate(expression)) return;
    await Bun.sleep(50);
  }
  throw Error(`Timed out: ${expression}; page: ${await view.evaluate("document.body.innerText")}`);
}
const ready = `!!document.querySelector('[data-testid="workbook-grid"]') && document.querySelector('[role="status"]')?.textContent === 'Saved locally'`;
async function seedReopen(view: Bun.WebView, name: string) {
  await view.evaluate(`(async () => {
    const payload = new Uint8Array(await (await fetch('/fixtures/${name}.msheet')).arrayBuffer());
    await new Promise((resolve, reject) => {
      const request = indexedDB.open('msheet-workbook-library', 1);
      request.onerror = () => reject(request.error);
      request.onsuccess = () => {
        const db = request.result, tx = db.transaction(['metadata', 'documents', 'preferences'], 'readwrite');
        tx.objectStore('metadata').clear(); tx.objectStore('documents').clear(); tx.objectStore('preferences').clear();
        const id = 'open-benchmark', now = Date.now();
        tx.objectStore('metadata').put({id, name: '${name}', fileName: '${name}.msheet', createdAt: now, updatedAt: now, version: 1}, id);
        tx.objectStore('documents').put(payload, id); tx.objectStore('preferences').put(id, 'activeId');
        tx.oncomplete = () => {db.close(); resolve(true);};
        tx.onabort = tx.onerror = () => {db.close(); reject(tx.error);};
      };
    });
  })()`);
}
async function measure(name: string, cells: number, profile: OpenProfile, path: "native" | "xlsx" | "reopen") {
  await using view = new Bun.WebView({width: 1_000, height: 700, dataStore: "ephemeral"});
  await view.navigate(origin);
  await wait(view, ready);
  if (process.env.MSHEET_EXPECT_CALCULATED_REPRESENTATION &&
      await view.evaluate("window.__calculatedRepresentationBuild") !== process.env.MSHEET_EXPECT_CALCULATED_REPRESENTATION)
    throw Error("Open benchmark did not load the requested calculated representation build.");
  if (path === "reopen") {
    await seedReopen(view, name);
    // New document installs the probe before any module; total starts at the
    // navigation's performance time origin, including module load and rendering.
    await view.navigate(origin);
  } else {
    await view.evaluate(`(async () => {
      const bytes = await (await fetch('/fixtures/${name}.${path === "native" ? "msheet" : "xlsx"}')).arrayBuffer();
      const file = new File([bytes], '${name}.${path === "native" ? "msheet" : "xlsx"}');
      const transfer = new DataTransfer(); transfer.items.add(file);
      const input = document.querySelector('[data-testid="workbook-open-file"]'); input.files = transfer.files;
      window.__openPreviousId = document.querySelector('[data-testid="workbook-workspace"]').dataset.workbookId;
      window.__msheetOpenBench.start();
      // The change event is the native chooser's handoff to WorkbookOpenButton.
      // No runtime/session shortcut and no native chooser in the timed interval.
      input.dispatchEvent(new Event('change', {bubbles: true}));
    })()`);
    await wait(view, `document.querySelector('[data-testid="workbook-workspace"]')?.dataset.workbookId !== window.__openPreviousId && ${ready}`);
  }
  await wait(view, `${ready} && document.querySelector('textarea[aria-label="Formula bar"]')?.value === '${profile === "typical" ? "0" : "=1"}'`);
  const metrics = JSON.parse(String(await view.evaluate(`new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(JSON.stringify(window.__msheetOpenBench.finish())))))`)));
  if (metrics.documentPreparations < 1 || metrics.phases.length < 1) throw Error("Instrumentation did not observe the open.");
  if (await view.evaluate(`performance.getEntriesByType('resource').some(entry => entry.name.includes('/src/'))`)) throw Error("Expected compiled app.");
  // Verify computed values and usable navigation through the production UI
  // after timing. A formula-text check alone would miss a stale result cache.
  const rows = cells / 10;
  for (const row of [Math.floor(rows / 2) + 1, rows]) {
    const range = profile === "typical" ? `I${row}:J${row}` : `F${row}:J${row}`;
    const expected = profile === "typical" ? (row - 1) * 80 + 16 : row * 5 + 35;
    const expectedText = new Intl.NumberFormat("en-US", {maximumFractionDigits: 10}).format(expected);
    await view.evaluate(`(() => {const input = document.querySelector('[data-testid="active-cell-label"]'); input.focus();
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, '${range}');
      input.dispatchEvent(new Event('input', {bubbles: true}));
      input.dispatchEvent(new KeyboardEvent('keydown', {key: 'Enter', bubbles: true, cancelable: true}));})()`);
    await wait(view, `document.querySelector('[data-testid="active-cell-label"]')?.value === '${range}' &&
      document.querySelector('[data-testid="status-primary-summary"]')?.textContent.trim() === 'Sum: ${expectedText}'`);
  }
  await mkdir(resolve(output, ".."), {recursive: true});
  await Bun.write(resolve(output, "..", `${name}-${path}.png`), await view.screenshot({format: "png"}));
  return {name, cells, profile, path, status: "ok", calculatedValuesVerified: true, ...metrics};
}
try {
  await runOpenBenchmarkCases(OPEN_BENCHMARK_CASES, {
    async construct({name, rows, profile}) {
      fixtures = {};
      console.log(`Constructing ${name} outside browser timing`);
      const runtime = await buildOpenFixture(rows, profile);
      try {
        const document = runtime.snapshot().document();
        if (document.sheets["sheet-1"]!.cells.length !== rows * 10) throw Error("Wrong fixture population");
        return document;
      } finally {runtime.dispose();}
    },
    async exportFixture(document, path, {name}) {
      const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
      const adapter = path === "native" ? new RuntimeMsheetFormatAdapter(options) : new RuntimeWorkbookXlsxAdapter(options);
      const exported = await adapter.export(document);
      fixtures[`${name}.${path === "native" ? "msheet" : "xlsx"}`] = exported.bytes;
    },
    beforeMeasurements() {Bun.gc(true);},
    async measure({name, rows, profile}, path) {
      console.log(`Measuring ${name} ${path}`);
      return measure(name, rows * 10, profile, path);
    },
    async record(result) {
      results.push(result);
      if (result.status === "error") process.exitCode = 1;
      await persist();
      console.table(results.map(({name, path, status, totalMs, documentPreparations, importPreparations, longestMainThreadMs, sampledPeakJsHeapBytes, error}) =>
        ({name, path, status, totalMs, documentPreparations, importPreparations, longestMainThreadMs, sampledPeakJsHeapBytes, error})));
    },
  });
} finally {server.stop(true); await persist(); console.log(`JSON: ${output}`);}

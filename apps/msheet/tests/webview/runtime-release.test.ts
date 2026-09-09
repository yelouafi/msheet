import {afterAll, beforeAll, expect, test} from "bun:test";
import {resolve} from "node:path";
import {readdir} from "node:fs/promises";
import {createWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter, type RuntimeWorkbookDocument} from "@msheet/msheet-format/runtime";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {RuntimeWorkbookXlsxAdapter} from "@msheet/workbook-xlsx/runtime";

const dist = resolve(import.meta.dir, "../../../../.tmp/workbook-runtime-dist");
let server: ReturnType<typeof Bun.serve>, origin: string;
const requests: string[] = [];
// Independent non-native imports capture fresh clock/random inputs. Fixtures
// here have deterministic formulas; all authored data and values still compare.
const withoutEvaluationInputs = (document: RuntimeWorkbookDocument) => ({...document,
  results: {...document.results, evaluation: undefined, formulaEvaluations: undefined}});
beforeAll(async () => {
  const file = Bun.file(resolve(dist, "index.html"));
  if (!await file.exists()) throw Error("Run npm --workspace @msheet/app run build:runtime first.");
  const instrumentation = `<script>
    window.__releaseWorkers = {created: 0, terminated: 0, saves: 0, pivots: 0};
    const NativeWorker = window.Worker;
    window.Worker = class extends NativeWorker {
      constructor(...args) {super(...args); window.__releaseWorkers.created++;
        this.addEventListener('message', event => {
          if (event.data.status === 'exported') window.__releaseWorkers.saves++;
          if (event.data.response?.ok) window.__releaseWorkers.pivots++;
        });}
      terminate() {window.__releaseWorkers.terminated++; super.terminate();}
    };
  </script>`;
  const html = (await file.text()).replace("<head>", "<head>" + instrumentation);
  server = Bun.serve({hostname: "127.0.0.1", port: 0, async fetch(request) {
    const path = new URL(request.url).pathname;
    requests.push(path);
    if (path === "/") return new Response(html, {headers: {"content-type": "text/html"}});
    if (!/^\/assets\/[^/]+$/.test(path)) return new Response("Not found", {status: 404});
    const asset = Bun.file(resolve(dist, path.slice(1)));
    return await asset.exists() ? new Response(asset) : new Response("Not found", {status: 404});
  }});
  origin = `http://127.0.0.1:${server.port}`;
});
afterAll(() => server?.stop(true));

test("compiled replacement shows proposed range-list choices for warned and rejected pastes", async () => {
  for (const behavior of ["warn", "reject"] as const) {
    const runtime = createWorkbookRuntime({rows: 6, cols: 6}, () => {}), sheetId = "sheet-1";
    await runtime.execute({kind: "dataValidation.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: behavior === "warn" ? 1 : 0, col: 0}}], allowBlank: true, invalidBehavior: behavior,
      condition: {kind: "list", source: {kind: "range", sheetId, range: {start: {row: 0, col: 1}, end: {row: 1, col: 1}}}},
    }});
    const bytes = (await new RuntimeMsheetFormatAdapter({}).export(runtime.snapshot().document())).bytes;
    runtime.dispose();
    await using view = new Bun.WebView({width: 1000, height: 700, dataStore: "ephemeral"});
    await view.navigate(origin);
    await wait(view, `!!document.querySelector('[data-testid="workbook-workspace"]')`);
    const saved = new TextDecoder().decode(bytes);
    await writeRecord(view, "workbook-runtime-v2-autosave", saved);
    await view.navigate(origin);
    await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
    const text = behavior === "warn" ? "Allowed\tAllowed\nInvalid\tOther" : "Invalid\tAllowed\n\tOther";
    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
      const data = new DataTransfer(); data.setData('text/plain', ${JSON.stringify(text)});
      grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData: data}));
    })()`);
    const message = behavior === "warn" ? "This value is not in the allowed list: Allowed, Other" : "Choose one of: Allowed, Other";
    await wait(view, `document.querySelector('[data-testid="workbook-validation-feedback"]')?.textContent.includes(${JSON.stringify(message)})`);
    expect(await view.evaluate(`document.querySelector('[data-testid="workbook-validation-feedback"]').getAttribute('role')`))
      .toBe(behavior === "warn" ? "status" : "alert");
    await Bun.write(resolve(dist, `../workbook-validation-${behavior}-browser.png`), await view.screenshot({format: "png"}));
    if (behavior === "reject") expect(await readRecord(view, "workbook-runtime-v2-autosave")).toBe(saved);
  }
}, 60_000);

test("replacement app and worker chunks exclude the legacy workbook and app entry", async () => {
  const workers = await readdir(resolve(dist, "runtime-worker-inventories"));
  expect(workers.some(name => name.startsWith("native-export.worker-"))).toBe(true);
  expect(workers.some(name => name.startsWith("pivot-computation.worker-"))).toBe(true);
  for (const path of ["runtime-module-inventory.json", ...workers.map(name => `runtime-worker-inventories/${name}`)]) {
    const inventory = await Bun.file(resolve(dist, path)).json();
    const rendered = inventory.chunks.flatMap((chunk: {modules: {id: string; renderedLength: number}[]}) => chunk.modules)
      .filter((module: {renderedLength: number}) => module.renderedLength > 0);
    expect(rendered.length).toBeGreaterThan(0);
    expect(rendered.filter((module: {id: string}) => /\/packages\/workbook\//.test(module.id))).toEqual([]);
    expect(rendered.filter((module: {id: string}) => /\/apps\/msheet\/src\/(App\.tsx|store\/spreadsheet-(store|runtime)\.ts)$/.test(module.id))).toEqual([]);
  }
});

async function wait(view: Bun.WebView, expression: string) {
  const end = Date.now() + 15_000;
  while (Date.now() < end) {
    if (await view.evaluate(expression)) return;
    await Bun.sleep(50);
  }
  throw Error(`Timed out: ${expression}; page: ${await view.evaluate("document.body.innerText")}`);
}
async function seedBytes() {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  for (const command of [
    {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 10, col: 0, input: "Amount"}, {row: 11, col: 0, input: "3"}, {row: 12, col: 0, input: "7"}]},
    {kind: "pivot.create", name: "Report", sheetId: "sheet-1", anchor: {row: 0, col: 0},
      source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 10, col: 0}, end: {row: 12, col: 0}}, fieldIds: ["amount"]},
      definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}},
  ] as const) expect((await runtime.execute(command)).status).toBe("committed");
  const {bytes} = await new RuntimeMsheetFormatAdapter({}).export(runtime.snapshot().document());
  runtime.dispose(); return [...bytes];
}

async function readRecord(view: Bun.WebView, key: string): Promise<string | null> {
  return await view.evaluate(`new Promise((resolve, reject) => {
    const open = indexedDB.open('msheet-persistence', 1);
    open.onerror = () => reject(open.error);
    open.onsuccess = () => {const db = open.result, transaction = db.transaction('workbooks', 'readonly');
      const request = transaction.objectStore('workbooks').get(${JSON.stringify(key)});
      request.onsuccess = () => resolve(request.result ?? null); request.onerror = () => reject(request.error);
      transaction.oncomplete = () => db.close();};
  })`) as string | null;
}

async function writeRecord(view: Bun.WebView, key: string, raw: string) {
  await view.evaluate(`new Promise((resolve, reject) => {
    const open = indexedDB.open('msheet-persistence', 1);
    open.onerror = () => reject(open.error);
    open.onsuccess = () => {const db = open.result, transaction = db.transaction('workbooks', 'readwrite');
      transaction.objectStore('workbooks').put(${JSON.stringify(raw)}, ${JSON.stringify(key)});
      transaction.oncomplete = () => {db.close(); resolve(true);}; transaction.onabort = () => reject(transaction.error);};
  })`);
}

test("compiled replacement starts without a development query, imports, calculates, saves and reloads", async () => {
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-workspace"]')`);
  await view.evaluate(`(() => {
    const files = new DataTransfer(); files.items.add(new File([new Uint8Array(${JSON.stringify(await seedBytes())})], 'Release.msheet'));
    const input = document.querySelector('[data-testid="workbook-open-file"]');
    input.files = files.files; input.dispatchEvent(new Event('change', {bubbles: true}));
  })()`);
  const select = `[data-testid="workbook-pivot-measure-sum"] select`;
  await wait(view, `!!document.querySelector('${select}')`);
  await view.evaluate(`(() => {const select = document.querySelector('${select}'); select.value = 'average'; select.dispatchEvent(new Event('change', {bubbles: true}));})()`);
  await wait(view, `document.querySelector('${select}')?.value === 'average' && document.querySelector('[role="status"]')?.textContent === 'Saved locally'`);
  expect(await view.evaluate(`window.__releaseWorkers.pivots`)).toBeGreaterThan(0);
  expect(await view.evaluate(`window.__releaseWorkers.saves`)).toBeGreaterThan(0);
  expect(await view.evaluate(`window.__releaseWorkers.terminated`)).toBeGreaterThan(0);
  await view.navigate(origin);
  await wait(view, `document.querySelector('${select}')?.value === 'average'`);
  expect(await view.evaluate(`document.querySelector('[role="status"]')?.textContent`)).toBe("Saved locally");
  const savedBeforeFailure = await readRecord(view, "workbook-runtime-v2-autosave");
  await view.evaluate(`(() => {
    const put = IDBObjectStore.prototype.put; window.__failSave = true;
    IDBObjectStore.prototype.put = function(...args) {if (window.__failSave) throw new DOMException('Test quota failure', 'QuotaExceededError'); return put.apply(this, args);};
    const select = document.querySelector('${select}'); select.value = 'sum'; select.dispatchEvent(new Event('change', {bubbles: true}));
  })()`);
  await wait(view, `!!document.querySelector('[role="alert"]') && Array.from(document.querySelectorAll('button')).some(button => button.textContent === 'Retry save')`);
  expect(await readRecord(view, "workbook-runtime-v2-autosave")).toBe(savedBeforeFailure);
  await view.evaluate(`(() => {window.__failSave = false; Array.from(document.querySelectorAll('button')).find(button => button.textContent === 'Retry save').click();})()`);
  await wait(view, `document.querySelector('[role="status"]')?.textContent === 'Saved locally' && !document.querySelector('[role="alert"]')`);
  const savedAfterRetry = await readRecord(view, "workbook-runtime-v2-autosave");
  expect(JSON.parse(savedAfterRetry!).document.pivotTables["pivot-1"].definition.measures[0].summarizeBy).toBe("sum");
  await view.evaluate(`(() => {
    const blobs = new Map(), create = URL.createObjectURL, click = HTMLAnchorElement.prototype.click;
    URL.createObjectURL = blob => {const url = create(blob); blobs.set(url, blob); return url;};
    HTMLAnchorElement.prototype.click = function() {
      if (this.download && blobs.has(this.href)) {blobs.get(this.href).arrayBuffer().then(buffer => {window.__downloadBytes = Array.from(new Uint8Array(buffer));}); return;}
      return click.call(this);
    };
    Array.from(document.querySelectorAll('button')).find(button => button.textContent === 'Save a Copy').click();
  })()`);
  await wait(view, `!!window.__downloadBytes`);
  const downloaded = new Uint8Array(JSON.parse(String(await view.evaluate(`JSON.stringify(window.__downloadBytes)`))));
  const adapter = new RuntimeMsheetFormatAdapter({formulaFunctionPacks: FORMULA_FUNCTION_PACKS});
  expect((await adapter.import(downloaded)).document).toEqual((await adapter.import(new TextEncoder().encode(savedAfterRetry!))).document);
  await view.evaluate(`(() => {window.__downloadBytes = null; Array.from(document.querySelectorAll('button')).find(button => button.textContent === 'Download as XLSX').click();})()`);
  await wait(view, `!!window.__downloadBytes`);
  const xlsx = new Uint8Array(JSON.parse(String(await view.evaluate(`JSON.stringify(window.__downloadBytes)`))));
  const importedXlsx = await new RuntimeWorkbookXlsxAdapter({formulaFunctionPacks: FORMULA_FUNCTION_PACKS}).import(xlsx);
  const xlsxSheet = importedXlsx.document.sheetOrder[0];
  expect(importedXlsx.document.results.cells[xlsxSheet].some(cell => cell.row === 11 && cell.col === 0 && cell.data.value?.kind === "number" && cell.data.value.value === 3)).toBe(true);
  await view.navigate(origin);
  await wait(view, `document.querySelector('${select}')?.value === 'sum'`);
  await view.evaluate(`(() => {
    const files = new DataTransfer(); files.items.add(new File([new Uint8Array(${JSON.stringify([...xlsx])})], 'Release.xlsx'));
    const input = document.querySelector('[data-testid="workbook-open-file"]'); input.files = files.files;
    input.dispatchEvent(new Event('change', {bubbles: true}));
  })()`);
  await wait(view, `document.querySelector('[role="status"]')?.textContent === 'Saved locally' && !document.querySelector('[role="alert"]')`);
  // Wait for the replacement save, not the previous workbook's already-saved label.
  const deadline = Date.now() + 15_000;
  let xlsxSave: string | null = null;
  do {xlsxSave = await readRecord(view, "workbook-runtime-v2-autosave"); if (xlsxSave !== savedAfterRetry) break; await Bun.sleep(50);} while (Date.now() < deadline);
  expect(xlsxSave).not.toBe(savedAfterRetry);
  expect(withoutEvaluationInputs((await adapter.import(new TextEncoder().encode(xlsxSave!))).document)).toEqual(withoutEvaluationInputs(importedXlsx.document));
  expect(requests.some(path => /native-export\.worker-[^/]+\.js$/.test(path))).toBe(true);
  expect(requests.some(path => /pivot-computation\.worker-[^/]+\.js$/.test(path))).toBe(true);
  expect(requests.some(path => path.startsWith("/src/") || path.startsWith("/@"))).toBe(false);
}, 60_000);

test("compiled replacement migrates a real legacy browser save and retains the recovery record", async () => {
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-workspace"]')`);
  const fixture = await Bun.file(resolve(import.meta.dir, "../../../../packages/msheet-format/test-data/golden/everyday-workbook.msheet")).json();
  const raw = JSON.stringify({...fixture.document, activeSheetId: fixture.document.sheetOrder[0]});
  await writeRecord(view, "autosave", raw);
  await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-workspace"]') && document.querySelector('[role="status"]')?.textContent === 'Saved locally'`);
  expect(await readRecord(view, "autosave")).toBe(raw);
  const migrated = await readRecord(view, "workbook-runtime-v2-autosave");
  expect(JSON.parse(migrated!).version).toBe(2);
  const adapter = new RuntimeMsheetFormatAdapter({formulaFunctionPacks: FORMULA_FUNCTION_PACKS});
  const expected = await adapter.import(new TextEncoder().encode(JSON.stringify(fixture)));
  const actual = (await adapter.import(new TextEncoder().encode(migrated!))).document;
  expect(withoutEvaluationInputs(actual)).toEqual(withoutEvaluationInputs(expected.document));
  expect(await view.evaluate(`window.__releaseWorkers.saves`)).toBeGreaterThan(0);
  await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-workspace"]')`);
  expect(await readRecord(view, "workbook-runtime-v2-autosave")).toBe(migrated);
  expect(await readRecord(view, "autosave")).toBe(raw);
}, 60_000);

test("compiled replacement preserves an unreadable save instead of autosaving a blank workbook", async () => {
  await using view = new Bun.WebView({width: 800, height: 600, dataStore: "ephemeral"});
  await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-workspace"]')`);
  await writeRecord(view, "workbook-runtime-v2-autosave", "broken save");
  await view.navigate(origin);
  await wait(view, `document.querySelector('[role="alert"]')?.textContent.includes('Unable to load spreadsheet')`);
  expect(await readRecord(view, "workbook-runtime-v2-autosave")).toBe("broken save");
  expect(await view.evaluate(`!!document.querySelector('[data-testid="workbook-workspace"]')`)).toBe(false);
  expect(await view.evaluate(`window.__releaseWorkers.created`)).toBe(0);
}, 30_000);

test("compiled replacement duplicates a selected chart through the workspace control", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 12}, () => {}), sheetId = "sheet-1";
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Month"}, {row: 0, col: 1, input: "Sales"},
    {row: 1, col: 0, input: "Jan"}, {row: 1, col: 1, input: "10"}]});
  await runtime.execute({kind: "chart.create", definition: {sheetId, name: "Sales chart", zIndex: 1,
    anchor: {cell: {row: 3, col: 2}, offsetX: 0, offsetY: 0, width: 320, height: 180},
    chart: {type: "column", source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, orientation: "columns"}}}});
  const bytes = (await new RuntimeMsheetFormatAdapter({}).export(runtime.snapshot().document())).bytes;
  runtime.dispose();
  await using view = new Bun.WebView({width: 1200, height: 800, dataStore: "ephemeral"});
  await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-workspace"]')`);
  await writeRecord(view, "workbook-runtime-v2-autosave", new TextDecoder().decode(bytes));
  await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-chart-object-1"]')`);
  await view.evaluate(`document.querySelector('[data-testid="workbook-chart-object-1"]').focus()`);
  await wait(view, `document.querySelector('[data-testid="workbook-duplicate-object"]')?.disabled === false`);
  await view.evaluate(`document.querySelector('[data-testid="workbook-duplicate-object"]').click()`);
  await wait(view, `!!document.querySelector('[data-testid="workbook-chart-object-2"]')`);
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-chart-object-2"]').getAttribute('aria-label')`)).toBe("Sales chart Copy");
  await wait(view, `document.querySelector('[data-testid="workbook-chart-object-2"]')?.getAttribute('data-selected') === 'true'`);
  await Bun.write(resolve(dist, "../workbook-object-duplication-browser.png"), await view.screenshot({format: "png"}));
}, 30_000);

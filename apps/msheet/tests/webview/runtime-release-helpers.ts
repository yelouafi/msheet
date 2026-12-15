import {expect} from "bun:test";
import {resolve} from "node:path";
import {createWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter, type RuntimeWorkbookDocument} from "@msheet/msheet-format/runtime";
import {readActiveLibraryBytes, readActiveLibraryDocument, writeActiveLibraryDocument} from "./workbook-library-storage";
import {LIBRARY_DATABASE_VERSION} from "../../src/browser-persistence/workbook-library";

export const dist = resolve(import.meta.dir, "../../dist");
export const artifacts = resolve(import.meta.dir, "../../../../.tmp");
// Independent non-native imports capture fresh clock/random inputs. Fixtures
// here have deterministic formulas; all authored data and values still compare.
export const withoutEvaluationInputs = (document: RuntimeWorkbookDocument) => ({...document,
  results: {...document.results, evaluation: undefined, formulaEvaluations: undefined}});

/** Serves the compiled app with release instrumentation; each test file owns one server. */
export async function startReleaseServer() {
  const requests: string[] = [];
  let xlsxAssets: string[] = [];
  const file = Bun.file(resolve(dist, "index.html"));
  const inventory: {chunks: {fileName: string; modules: {id: string; renderedLength: number}[]}[]} = await Bun.file(resolve(dist, "runtime-module-inventory.json")).json();
  xlsxAssets = inventory.chunks.filter(chunk => chunk.modules.some(module => module.renderedLength > 0 && !module.id.endsWith("/packages/xlsx/src/xlsx-workbook.ts")
    && ["/packages/xlsx/", "/packages/workbook-xlsx/", "/node_modules/jszip/"].some(part => module.id.includes(part))))
    .map(chunk => `/${chunk.fileName}`);
  if (!await file.exists()) throw Error("Run npm --workspace @msheet/app run build first.");
  const instrumentation = `<script>
    window.__releaseWorkers = {created: 0, terminated: 0, saves: 0, pivots: 0, savers: 0, saveTerminations: 0};
    const NativeWorker = window.Worker;
    window.Worker = class extends NativeWorker {
      constructor(...args) {super(...args); window.__releaseWorkers.created++;
        this.nativeSave = args[1]?.name === 'msheet-native-export';
        if (this.nativeSave) window.__releaseWorkers.savers++;
        this.addEventListener('message', event => {
          if (event.data.status === 'exported') window.__releaseWorkers.saves++;
          if (event.data.response?.ok) window.__releaseWorkers.pivots++;
        });}
      terminate() {window.__releaseWorkers.terminated++; if (this.nativeSave) window.__releaseWorkers.saveTerminations++; super.terminate();}
    };
  </script>`;
  const html = (await file.text()).replace("<head>", "<head>" + instrumentation);
  const server = Bun.serve({hostname: "127.0.0.1", port: 0, async fetch(request) {
    const path = new URL(request.url).pathname;
    requests.push(path);
    if (path === "/") {
      const temporalProbe = `<script>window.__temporalText = []; const temporalFillText = CanvasRenderingContext2D.prototype.fillText;
        CanvasRenderingContext2D.prototype.fillText = function(...args) {window.__temporalText.push(String(args[0])); return temporalFillText.apply(this, args);};</script>`;
      return new Response(new URL(request.url).searchParams.has("temporalTextProbe") ? html.replace("<head>", "<head>" + temporalProbe) : html,
        {headers: {"content-type": "text/html"}});
    }
    if (path === "/fixtures/row-reflow.woff") {
      await Bun.sleep(75); // Exercise a real asynchronous FontFaceSet completion.
      return new Response(Bun.file(resolve(import.meta.dir, "fixtures/row-reflow.woff")), {headers: {"content-type": "font/woff"}});
    }
    if (!/^\/assets\/[^/]+$/.test(path)) return new Response("Not found", {status: 404});
    const asset = Bun.file(resolve(dist, path.slice(1)));
    return await asset.exists() ? new Response(asset) : new Response("Not found", {status: 404});
  }});
  const origin = `http://127.0.0.1:${server.port}`;
  return {server, origin, requests, xlsxAssets};
}

export async function revealToolbarControl(view: Bun.WebView, selector: string) {
  const toolbarId = await view.evaluate(`(() => {const control = document.querySelector(${JSON.stringify(selector)});
    return control?.closest('[hidden]')?.closest('[role="toolbar"]')?.getAttribute('data-testid') ?? null;})()`);
  if (typeof toolbarId === "string") await view.click(`[data-testid="${toolbarId}"] button[aria-label="More tools"]`);
}

export async function clickToolbarControl(view: Bun.WebView, selector: string) {
  await revealToolbarControl(view, selector);
  await view.click(selector);
}

export async function wait(view: Bun.WebView, expression: string) {
  const end = Date.now() + 15_000;
  while (Date.now() < end) {
    if (await view.evaluate(expression)) return;
    await Bun.sleep(50);
  }
  throw Error(`Timed out: ${expression}; active: ${await view.evaluate("document.activeElement?.outerHTML")}; page: ${await view.evaluate("document.body.innerText")}`);
}
export async function seedBytes() {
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

export async function readSavedBytes(view: Bun.WebView, workbookId?: string): Promise<Uint8Array | null> {
  const expression = workbookId === undefined ? readActiveLibraryBytes : `new Promise((resolve, reject) => {
    const open = indexedDB.open('msheet-workbook-library', ${LIBRARY_DATABASE_VERSION});
    open.onerror = () => reject(open.error);
    open.onsuccess = () => {
      const db = open.result, tx = db.transaction('documents', 'readonly');
      let bytes = null;
      const request = tx.objectStore('documents').get(${JSON.stringify(workbookId)});
      request.onsuccess = () => {if (request.result instanceof Uint8Array) bytes = Array.from(request.result);};
      tx.oncomplete = () => {db.close(); resolve(bytes);};
      tx.onabort = tx.onerror = () => {db.close(); reject(tx.error);};
    };
  })`;
  const bytes = await view.evaluate(expression) as number[] | null;
  return bytes === null ? null : new Uint8Array(bytes);
}

export async function readRecord(view: Bun.WebView, key: string): Promise<string | null> {
  if (key === "workbook-runtime-v2-autosave") return await view.evaluate(readActiveLibraryDocument) as string | null;
  return await view.evaluate(`new Promise((resolve, reject) => {
    const open = indexedDB.open('msheet-persistence', 1);
    open.onerror = () => reject(open.error);
    open.onsuccess = () => {const db = open.result, transaction = db.transaction('workbooks', 'readonly');
      const request = transaction.objectStore('workbooks').get(${JSON.stringify(key)});
      request.onsuccess = () => resolve(request.result ?? null); request.onerror = () => reject(request.error);
      transaction.oncomplete = () => db.close();};
  })`) as string | null;
}

export async function writeRecord(view: Bun.WebView, key: string, raw: string) {
  if (key === "workbook-runtime-v2-autosave") {await view.evaluate(writeActiveLibraryDocument(raw)); return;}
  await view.evaluate(`new Promise((resolve, reject) => {
    const open = indexedDB.open('msheet-persistence', 1);
    open.onupgradeneeded = () => open.result.createObjectStore('workbooks');
    open.onerror = () => reject(open.error);
    open.onsuccess = () => {const db = open.result, transaction = db.transaction('workbooks', 'readwrite');
      transaction.objectStore('workbooks').put(${JSON.stringify(raw)}, ${JSON.stringify(key)});
      transaction.oncomplete = () => {db.close(); resolve(true);}; transaction.onabort = () => reject(transaction.error);};
  })`);
}

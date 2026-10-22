import {readNativeTestFile} from "../../../../packages/msheet-format/src/__tests__/helpers/native-test-file";
import {readActiveLibraryBytes, readActiveLibraryDocument, readActiveLibraryRecord, readActiveSplitPreferences, writeActiveLibraryDocument} from "./workbook-library-storage";
import {afterAll, beforeAll, expect, test} from "bun:test";
import {resolve} from "node:path";
import {readdir} from "node:fs/promises";
import {createWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter, type RuntimeWorkbookDocument} from "@msheet/msheet-format/runtime";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {RuntimeWorkbookXlsxAdapter} from "@msheet/workbook-xlsx/runtime";
import {parseXlsxWorkbook, serializeXlsxWorkbook} from "@msheet/workbook-xlsx";
import {readXlsx} from "@msheet/xlsx";
import {exerciseWorkbookFileLifecycle} from "./workbook-file-lifecycle";

import {exerciseShowFormulas, exerciseWorksheetHeadings, exerciseFormulaBarVisibility} from "./workbook-view-behavior";

import {localizationScenarios} from "./workbook-localization-behavior";

import {formulaEditingScenarios} from "./workbook-formula-editing-behavior";

import {cleanupScenarios} from "./workbook-cleanup-behavior";

import {tableScenarios} from "./workbook-table-behavior";

import {filterNavigationScenarios, filterApplyScenarios} from "./workbook-filter-behavior";

const dist = resolve(import.meta.dir, "../../dist");
const artifacts = resolve(import.meta.dir, "../../../../.tmp");
let server: ReturnType<typeof Bun.serve>, origin: string;
const requests: string[] = [];
let xlsxAssets: string[] = [];
// Independent non-native imports capture fresh clock/random inputs. Fixtures
// here have deterministic formulas; all authored data and values still compare.
const withoutEvaluationInputs = (document: RuntimeWorkbookDocument) => ({...document,
  results: {...document.results, evaluation: undefined, formulaEvaluations: undefined}});
beforeAll(async () => {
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
  server = Bun.serve({hostname: "127.0.0.1", port: 0, async fetch(request) {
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
  origin = `http://127.0.0.1:${server.port}`;
});
afterAll(() => server?.stop(true));

test("compiled default app completes the everyday file lifecycle", async () => {
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await exerciseWorkbookFileLifecycle(view, origin);
}, 35_000);

test("compiled app pastes external quoted text with formulas and exact saved history", async () => {
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  const text = 'Label\tAmount\tResult\r\n"Tea\tgreen"\t5\t=B2*2\r\n"Line one\nLine two"\t7\t=B3+1';
  await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
    const data = new DataTransfer(); data.setData('text/plain', ${JSON.stringify(text)});
    grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData: data}));})()`);
  const settled = async (input: string) => wait(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === ${JSON.stringify(input)}
    && document.querySelector('[role="status"]')?.textContent === 'Saved locally'`);
  const savedDocument = async () => {
    const bytes = await readSavedBytes(view);
    expect(bytes).not.toBeNull();
    return (await new RuntimeMsheetFormatAdapter({}).import(bytes!)).document;
  };
  await settled("Label");
  const after = await savedDocument();
  const loaded = loadWorkbookRuntime(after, {}, error => {throw error;});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    const snapshot = loaded.runtime.snapshot();
    expect(snapshot.cell("sheet-1", {row: 1, col: 0})?.input).toBe("Tea\tgreen");
    expect(snapshot.cell("sheet-1", {row: 2, col: 0})?.input).toBe("Line one\nLine two");
    expect(snapshot.cell("sheet-1", {row: 1, col: 2})?.value).toEqual({kind: "number", value: 10});
    expect(snapshot.cell("sheet-1", {row: 2, col: 2})?.value).toEqual({kind: "number", value: 8});
  } finally {loaded.runtime.dispose();}
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').click()`);
  await settled("");
  const undone = await savedDocument();
  expect(undone.sheets["sheet-1"].cells).toEqual([]);
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Redo').click()`);
  await settled("Label");
  expect(await savedDocument()).toEqual(after);
  await view.navigate(origin);
  await settled("Label");
  expect(await savedDocument()).toEqual(after);
}, 35_000);

test("compiled XLSX import preserves calculated-column overrides and totals through native save and reload", async () => {
  const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
  const runtime = createWorkbookRuntime({...options, rows: 20, cols: 5}, () => {});
  let bytes: Uint8Array;
  try {
    await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [["Product", "Qty", "Amount"], ["Tea", "2", "6"], ["Coffee", "3", "12"]]
      .flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
    await runtime.execute({kind: "table.create", sheetId: "sheet-1", name: "Sales", start: {row: 0, col: 0}, end: {row: 2, col: 2}});
    await runtime.execute({kind: "table.setTotalsVisible", tableId: "table-1", visible: true});
    const columnId = runtime.snapshot().document().tables["table-1"].columns[2].id;
    await runtime.execute({kind: "table.setColumnTotal", tableId: "table-1", columnId, total: {kind: "aggregate", function: "sum"}});
    const exported = await new RuntimeWorkbookXlsxAdapter(options).export(runtime.snapshot().document());
    const mapped = (await parseXlsxWorkbook(exported.bytes)).document;
    Object.values(mapped.tables!)[0].columns[2].calculatedFormula = "=[@Qty]*2";
    mapped.sheets["sheet-1"].cells["3,2"].input = "=SUBTOTAL(109,[Amount])";
    bytes = (await serializeXlsxWorkbook(mapped)).bytes;
  } finally {runtime.dispose();}
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  await view.evaluate(`(() => {const files = new DataTransfer(); files.items.add(new File([new Uint8Array(${JSON.stringify([...bytes])})], 'Table.xlsx'));
    const input = document.querySelector('[data-testid="workbook-open-file"]'); input.files = files.files;
    input.dispatchEvent(new Event('change', {bubbles: true}));})()`);
  const settled = () => wait(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === 'Product'
    && document.querySelector('[role="status"]')?.textContent === 'Saved locally'`);
  await settled();
  const raw = await readRecord(view, "workbook-runtime-v2-autosave"); expect(raw).not.toBeNull();
  const saved = (await new RuntimeMsheetFormatAdapter(options).import((await readSavedBytes(view))!)).document;
  expect(Object.values(saved.tables)[0].columns[2]).toMatchObject({calculatedFormulaOverrides: {1: true, 2: true}, totalOverride: {kind: "formula", formula: "=SUBTOTAL(109,[Amount])"}});
  const loaded = loadWorkbookRuntime(saved, options, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  try {for (const [row, value] of [[1, 6], [2, 12], [3, 18]]) expect(loaded.runtime.snapshot().cell("sheet-1", {row, col: 2})?.value).toEqual({kind: "number", value});}
  finally {loaded.runtime.dispose();}
  await view.navigate(origin); await settled();
  expect(await readRecord(view, "workbook-runtime-v2-autosave")).toBe(raw);
}, 35_000);

test("compiled XLSX download shares matching retained Pivot caches without refreshing worksheet edits", async () => {
  const adapter = new RuntimeMsheetFormatAdapter({});
  const loaded = loadWorkbookRuntime((await adapter.import(new Uint8Array(await seedBytes()))).document, {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  let bytes: Uint8Array;
  try {
    const first = Object.values(loaded.runtime.snapshot().document().pivotTables)[0];
    expect((await loaded.runtime.execute({kind: "pivot.create", name: "Copy", sheetId: "sheet-1", anchor: {row: 0, col: 4}, source: {kind: "existing", sourceId: first.sourceId}, definition: first.definition})).status).toBe("committed");
    expect((await loaded.runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 11, col: 0, input: "99"}]})).status).toBe("committed");
    bytes = (await adapter.export(loaded.runtime.snapshot().document())).bytes;
  } finally {loaded.runtime.dispose();}
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  await view.evaluate(`(() => {const files = new DataTransfer(); files.items.add(new File([new Uint8Array(${JSON.stringify([...bytes])})], 'Pivots.msheet'));
    const input = document.querySelector('[data-testid="workbook-open-file"]'); input.files = files.files;
    input.dispatchEvent(new Event('change', {bubbles: true}));})()`);
  await wait(view, `!!document.querySelector('[data-testid="workbook-pivot-measure-sum"]') && document.querySelector('[role="status"]')?.textContent === 'Saved locally'`);
  await view.evaluate(`(() => {
    const blobs = new Map(), create = URL.createObjectURL, click = HTMLAnchorElement.prototype.click;
    URL.createObjectURL = blob => {const url = create(blob); blobs.set(url, blob); return url;};
    HTMLAnchorElement.prototype.click = function() {
      if (this.download && blobs.has(this.href)) {blobs.get(this.href).arrayBuffer().then(buffer => {window.__downloadBytes = Array.from(new Uint8Array(buffer));}); return;}
      return click.call(this);
    };
    Array.from(document.querySelectorAll('button')).find(button => button.textContent === 'Download as XLSX').click();
  })()`);
  await wait(view, `!!window.__downloadBytes`);
  const output = new Uint8Array(JSON.parse(String(await view.evaluate(`JSON.stringify(window.__downloadBytes)`))));
  const exported = (await readXlsx(output)).workbook;
  expect(exported.pivotCaches).toHaveLength(1);
  expect(exported.pivotCaches![0].refreshOnLoad).toBe(false);
  const cells = exported.sheets[0].cells;
  expect(cells.find(cell => cell.row === 11 && cell.col === 0)?.value).toEqual({kind: "number", value: 99});
  for (const col of [1, 5]) expect(cells.find(cell => cell.row === 1 && cell.col === col)?.value).toEqual({kind: "number", value: 10});
  const mapped = (await parseXlsxWorkbook(output)).document;
  expect(new Set(Object.values(mapped.pivotTables!).map(pivot => pivot.sourceId)).size).toBe(1);
}, 35_000);

test("compiled command finder dispatches session edits, split controls and host dialogs", async () => {
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  expect(xlsxAssets.length).toBeGreaterThan(0);
  expect(await view.evaluate(`performance.getEntriesByType('resource').some(entry => ${JSON.stringify(xlsxAssets)}.includes(new URL(entry.name).pathname))`)).toBe(false);
  await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
    grid.dispatchEvent(new KeyboardEvent('keydown', {key: '/', altKey: true, bubbles: true, cancelable: true}));})()`);
  await wait(view, `document.activeElement?.getAttribute('data-testid') === 'command-finder-input'`);
  const search = async (query: string) => {
    await view.evaluate(`(() => {const input = document.querySelector('[data-testid="command-finder-input"]');
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, ${JSON.stringify(query)});
      input.dispatchEvent(new Event('input', {bubbles: true}));})()`);
    await wait(view, `document.querySelectorAll('[data-testid="command-finder-layer"] [role=option]').length === 1`);
  };
  const execute = async () => {
    await view.evaluate(`document.querySelector('[data-testid="command-finder-input"]').dispatchEvent(new KeyboardEvent('keydown', {key: 'Enter', bubbles: true, cancelable: true}))`);
    await wait(view, `!document.querySelector('[data-testid="command-finder-layer"]')`);
  };
  await search("fill down");
  expect(await view.evaluate(`document.querySelector('[data-testid="command-finder-layer"] [role=option]')?.textContent`)).toContain("Ctrl+D");
  await search("fill right");
  expect(await view.evaluate(`document.querySelector('[data-testid="command-finder-layer"] [role=option]')?.textContent`)).toContain("Ctrl+R");
  await search("command finder");
  expect(await view.evaluate(`document.querySelector('[data-testid="command-finder-layer"] [role=option]')?.textContent`)).toContain("Alt+/");
  await view.evaluate(`document.querySelector('[data-testid="command-finder-input"]').dispatchEvent(new KeyboardEvent('keydown', {key: 'Enter', bubbles: true, cancelable: true}))`);
  await wait(view, `document.activeElement?.getAttribute('data-testid') === 'command-finder-input' && document.activeElement.value === ''`);
  await search("format bold"); await execute();
  await wait(view, `document.querySelector('[aria-label^="Bold"]')?.getAttribute('aria-pressed') === 'true'`);
  expect(await view.evaluate(`document.activeElement?.getAttribute('data-testid')`)).toBe("workbook-grid");
  await view.click('[data-testid="workbook-command-finder-open"]');
  await search("split vertically");
  await Bun.write(resolve(artifacts, "workbook-command-finder-browser.png"), await view.screenshot({format: "png"}));
  await execute();
  await wait(view, `!!document.querySelector('[data-testid="grid-vertical-split-bar"]')`);
  await view.click('[data-testid="workbook-command-finder-open"]');
  await search("cell reference name"); await execute();
  await wait(view, `!!document.querySelector('[role="dialog"][aria-label="Go To"]')`);
  await view.evaluate(`document.activeElement.dispatchEvent(new KeyboardEvent('keydown', {key: 'Escape', bubbles: true, cancelable: true}))`);
  await wait(view, `!document.querySelector('[role="dialog"]')`);
  // ModalDialog returns focus to the grid on the frame after it closes.
  await wait(view, `document.activeElement?.getAttribute('data-testid') === 'workbook-grid'`);
  await view.click('[data-testid="workbook-command-finder-open"]');
  await search("blank cells shift down right"); await execute();
  await wait(view, `document.querySelectorAll('[role="dialog"] input[type=radio]').length === 4`);
  expect(await view.evaluate(`document.querySelectorAll('[role="dialog"] input[type=radio]').length`)).toBe(4);
  await Bun.write(resolve(artifacts, "workbook-cell-shift-dialog-browser.png"), await view.screenshot({format: "png"}));
  await view.click('[role="dialog"] input[value="entireRow"]');
  await view.evaluate(`document.querySelector('form[role="dialog"]').dispatchEvent(new Event('submit', {bubbles: true, cancelable: true}))`);
  await wait(view, `!document.querySelector('[role="dialog"]') && document.querySelector('[aria-label^="Bold"]')?.getAttribute('aria-pressed') === 'false'`);
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').click()`);
  await wait(view, `document.querySelector('[aria-label^="Bold"]')?.getAttribute('aria-pressed') === 'true'`);
  await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
    grid.dispatchEvent(new KeyboardEvent('keydown', {key: '=', code: 'Equal', altKey: true, bubbles: true, cancelable: true}));})()`);
  await wait(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === '=SUM()'`);
  expect(await view.evaluate(`document.activeElement?.tagName`)).toBe("TEXTAREA");
  await view.evaluate(`document.activeElement.dispatchEvent(new KeyboardEvent('keydown', {key: 'Escape', bubbles: true, cancelable: true}))`);
  await view.click('[data-testid="workbook-command-finder-open"]');
  await search("formula function average"); await execute();
  await wait(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === '=AVERAGE()'`);
  await Bun.write(resolve(artifacts, "workbook-formula-suggestion-browser.png"), await view.screenshot({format: "png"}));
  await view.evaluate(`document.activeElement.dispatchEvent(new KeyboardEvent('keydown', {key: 'Escape', bubbles: true, cancelable: true}))`);
  await view.click('[data-testid="workbook-command-finder-open"]');
  await search("copy formatting paint style"); await execute();
  await wait(view, `document.querySelector('[data-testid="workbook-format-painter"]')?.getAttribute('aria-pressed') === 'true'`);
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-grid"]').style.cursor`)).toBe("crosshair");
  await Bun.write(resolve(artifacts, "workbook-format-painter-browser.png"), await view.screenshot({format: "png"}));
  await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'), rect = grid.getBoundingClientRect();
    for (const [type,x,y] of [['pointerdown',200,60],['pointermove',300,84],['pointerup',300,84]]) grid.dispatchEvent(new PointerEvent(type,
      {bubbles:true,cancelable:true,pointerId:9,pointerType:"mouse",isPrimary:true,button:0,buttons:type === "pointerup" ? 0 : 1,clientX:rect.left+x,clientY:rect.top+y}));})()`);
  await wait(view, `document.querySelector('[data-testid="workbook-format-painter"]')?.getAttribute('aria-pressed') === 'false'`);
  await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'), rect = grid.getBoundingClientRect();
    for (const type of ['pointerdown','pointerup']) grid.dispatchEvent(new PointerEvent(type,
      {bubbles:true,cancelable:true,pointerId:10,pointerType:"mouse",isPrimary:true,button:0,buttons:type === "pointerup" ? 0 : 1,clientX:rect.left+300,clientY:rect.top+84}));})()`);
  await wait(view, `document.querySelector('[data-testid="active-cell-label"]')?.value === 'C3'`);
  expect(await view.evaluate(`document.querySelector('[aria-label^="Bold"]')?.getAttribute('aria-pressed')`)).toBe("true");
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').click()`);
  await wait(view, `document.querySelector('[aria-label^="Bold"]')?.getAttribute('aria-pressed') === 'false'`);
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-format-painter"]')?.getAttribute('aria-pressed')`)).toBe("false");
}, 35_000);

test("compiled view controls scale hit testing and restore display preferences", async () => {
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  await view.evaluate(`(() => {
    window.__viewText = []; const fillText = CanvasRenderingContext2D.prototype.fillText;
    CanvasRenderingContext2D.prototype.fillText = function(...args) {window.__viewText.push(String(args[0])); return fillText.apply(this, args);};
    const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
    const data = new DataTransfer(); data.setData('text/plain', '=1+2');
    grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData: data}));
  })()`);
  await wait(view, `window.__viewText.includes('3')`);
  await clickToolbarControl(view, '[data-testid="workbook-view-controls-trigger"]');
  await view.evaluate(`(() => {const slider = document.querySelector('[data-testid="workbook-view-controls"] input[type=range]');
    Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(slider, '200');
    slider.dispatchEvent(new Event('input', {bubbles: true})); slider.dispatchEvent(new Event('change', {bubbles: true}));})()`);
  await wait(view, `document.querySelector('[aria-label="Zoom in"]')?.disabled === true`);
  const point = async (x: number, y: number) => view.evaluate(`(() => {
    const grid = document.querySelector('[data-testid="workbook-grid"]'), rect = grid.getBoundingClientRect();
    for (const type of ['pointerdown', 'pointerup']) grid.dispatchEvent(new PointerEvent(type,
      {bubbles: true, cancelable: true, pointerId: 1, pointerType: "mouse", isPrimary: true, button: 0, buttons: type === "pointerup" ? 0 : 1, clientX: rect.left + ${x}, clientY: rect.top + ${y}}));
  })()`);
  // 200%: headers are 100×48, cells are 200×48. B2's center is (400,120).
  await point(400, 120);
  await wait(view, `document.querySelector('[data-testid="active-cell-label"]')?.value === 'B2'`);
  const toggle = async (index: number) => view.evaluate(`Array.from(document.querySelectorAll('[data-testid="workbook-view-controls"] label')).find(label => label.textContent === ${JSON.stringify(['Formula bar', 'Show formulas', 'Headings'][index])}).querySelector('input').click()`);
  await toggle(1);
  await wait(view, `window.__viewText.includes('=1+2')`);
  await toggle(2);
  await point(10, 10);
  await wait(view, `document.querySelector('[data-testid="active-cell-label"]')?.value === 'A1'`);
  await toggle(0);
  await wait(view, `!document.querySelector('textarea[aria-label="Formula bar"]')`);
  const saved = JSON.parse(String(await view.evaluate(`localStorage.getItem('msheet-ui-settings')`)));
  expect(saved).toMatchObject({showFormulaBar: false, showFormulas: true, showHeadings: false});
  expect(saved.zoomPercent).toBeUndefined();
  await Bun.write(resolve(artifacts, "workbook-view-controls-browser.png"), await view.screenshot({format: "png"}));
  await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  expect(await view.evaluate(`!!document.querySelector('textarea[aria-label="Formula bar"]')`)).toBe(false);
  expect(await view.evaluate(`JSON.stringify(Array.from(document.querySelectorAll('[data-testid="workbook-view-controls"] label')).filter(label => ['Formula bar', 'Show formulas', 'Headings'].includes(label.textContent)).map(label => label.querySelector('input').checked))`)).toBe('[false,true,false]');
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-view-controls"] input[type=range]').value`)).toBe('100');
}, 30_000);

test("compiled split controls scroll independently, drag dividers and restore preferences", async () => {
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  await clickToolbarControl(view, '[data-testid="workbook-view-controls-trigger"]');
  const toggle = async (label: string) => view.evaluate(`Array.from(document.querySelectorAll('[data-testid="workbook-view-controls"] label')).find(label => label.textContent === ${JSON.stringify(label)}).querySelector('input').click()`);
  await toggle("Split vertically");
  await wait(view, `!!document.querySelector('[data-testid="grid-vertical-split-bar"]')`);
  await clickToolbarControl(view, '[data-testid="workbook-view-controls-trigger"]');
  const point = async (right: boolean, wheel = false) => view.evaluate(`(() => {
    const grid = document.querySelector('[data-testid="workbook-grid"]'), rect = grid.getBoundingClientRect();
    const bar = document.querySelector('[data-testid="grid-vertical-split-bar"]').getBoundingClientRect();
    const clientX = ${right} ? bar.right + 10 : rect.left + 70, clientY = rect.top + 32;
    if (${wheel}) grid.dispatchEvent(new WheelEvent('wheel', {bubbles: true, cancelable: true, clientX, clientY, deltaX: 200, deltaY: 0}));
    else for (const type of ['pointerdown', 'pointerup']) grid.dispatchEvent(new PointerEvent(type, {bubbles: true, cancelable: true, pointerId: 1, pointerType: "mouse", isPrimary: true, button: 0, buttons: type === "pointerup" ? 0 : 1, clientX, clientY}));
  })()`);
  await point(true);
  const label = async () => String(await view.evaluate(`document.querySelector('[data-testid="active-cell-label"]').value`));
  await wait(view, `document.querySelector('[data-testid="active-cell-label"]')?.value !== 'A1'`);
  const before = await label();
  await point(true, true); await point(true);
  const column = (address: string) => [...address.replace(/[0-9]/g, '')].reduce((value, letter) => value * 26 + letter.charCodeAt(0) - 64, 0);
  await wait(view, `document.querySelector('[data-testid="active-cell-label"]')?.value !== ${JSON.stringify(before)}`);
  const moved = await label(); expect(column(moved) - column(before)).toBe(2);
  await point(false); await wait(view, `document.querySelector('[data-testid="active-cell-label"]')?.value === 'A1'`);
  await point(true); await wait(view, `document.querySelector('[data-testid="active-cell-label"]')?.value === ${JSON.stringify(moved)}`);
  await clickToolbarControl(view, '[data-testid="workbook-view-controls-trigger"]'); await toggle("Split horizontally");
  await clickToolbarControl(view, '[data-testid="workbook-view-controls-trigger"]');
  await wait(view, `!!document.querySelector('[data-testid="grid-horizontal-split-bar"]')`);
  const selected = await label();
  await view.evaluate(`(() => {
    const grid = document.querySelector('[data-testid="workbook-grid"]'), rect = grid.getBoundingClientRect();
    const bar = document.querySelector('[data-testid="grid-vertical-split-bar"]'), bounds = bar.getBoundingClientRect();
    bar.dispatchEvent(new PointerEvent('pointerdown', {bubbles: true, cancelable: true, pointerId: 2, pointerType: "mouse", isPrimary: true, button: 0, buttons: 1, clientX: bounds.left + 3, clientY: rect.top + 100}));
    for (const type of ['pointermove', 'pointerup']) grid.dispatchEvent(new PointerEvent(type, {bubbles: true, cancelable: true, pointerId: 2, pointerType: "mouse", isPrimary: true, button: 0, buttons: type === "pointerup" ? 0 : 1, clientX: rect.left + 50 + (rect.width - 50) * 0.65, clientY: rect.top + 100}));
  })()`);
  await wait(view, `Number(document.querySelector('[data-testid="grid-vertical-split-bar"]')?.getAttribute('aria-valuenow')) === 65`);
  expect(await label()).toBe(selected);
  await Bun.write(resolve(artifacts, "workbook-split-panes-browser.png"), await view.screenshot({format: "png"}));
  await view.navigate(origin);
  await wait(view, `Number(document.querySelector('[data-testid="grid-vertical-split-bar"]')?.getAttribute('aria-valuenow')) === 65 && !!document.querySelector('[data-testid="grid-horizontal-split-bar"]')`);
  await view.evaluate(`(() => {const select = document.querySelector('select[aria-label="Freeze panes"]'); select.value = 'freeze-top-row'; select.dispatchEvent(new Event('change', {bubbles: true}));})()`);
  await wait(view, `!document.querySelector('[data-testid="grid-vertical-split-bar"]') && !document.querySelector('[data-testid="grid-horizontal-split-bar"]')`);
  expect(JSON.parse(String(await view.evaluate(readActiveSplitPreferences)))).toEqual({});
}, 30_000);

test("compiled split commands preserve the active editor and its draft", async () => {
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
    grid.dispatchEvent(new KeyboardEvent('keydown', {key: '=', bubbles: true, cancelable: true}));})()`);
  await wait(view, `document.activeElement?.getAttribute('aria-label') === 'Cell editor'`);
  await view.click('[aria-controls="app-menu-view"]');
  await view.click('[data-testid="app-menu-submenu-view-split"]');
  await view.click('[data-command-id="split-horizontally"]');
  await wait(view, `!!document.querySelector('[data-testid="grid-horizontal-split-bar"]') && document.activeElement?.getAttribute('aria-label') === 'Cell editor'`);
  expect(await view.evaluate(`document.activeElement.value`)).toBe("=");
  await view.click('[data-testid="workbook-command-finder-open"]');
  await wait(view, `document.activeElement?.getAttribute('data-testid') === 'command-finder-input'`);
  await view.evaluate(`(() => {const input = document.activeElement;
    Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, 'split vertically');
    input.dispatchEvent(new Event('input', {bubbles: true}));})()`);
  await wait(view, `document.querySelectorAll('[data-testid="command-finder-layer"] [role=option]').length === 1`);
  await view.evaluate(`document.activeElement.dispatchEvent(new KeyboardEvent('keydown', {key: 'Enter', bubbles: true, cancelable: true}))`);
  await wait(view, `!!document.querySelector('[data-testid="grid-vertical-split-bar"]') && document.activeElement?.getAttribute('aria-label') === 'Cell editor'`);
  expect(await view.evaluate(`document.activeElement.value`)).toBe("=");
  expect(await view.evaluate(`document.querySelector('[data-testid="active-cell-label"]').value`)).toBe("A1");
}, 30_000);

test("compiled page views paint pagination and restore the selected view", async () => {
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  const text = Array.from({length: 60}, () => Array.from({length: 12}, () => '1').join('\t')).join('\n');
  await view.evaluate(`(() => {
    window.__pageLabels = []; window.__pageStrokes = [];
    const fillText = CanvasRenderingContext2D.prototype.fillText, stroke = CanvasRenderingContext2D.prototype.stroke;
    CanvasRenderingContext2D.prototype.fillText = function(...args) {if (String(args[0]).startsWith('Page ')) window.__pageLabels.push(String(args[0])); return fillText.apply(this, args);};
    CanvasRenderingContext2D.prototype.stroke = function(...args) {window.__pageStrokes.push(this.strokeStyle); return stroke.apply(this, args);};
    const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
    const data = new DataTransfer(); data.setData('text/plain', ${JSON.stringify(text)});
    grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData: data}));
  })()`);
  await wait(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === '1'`);
  await clickToolbarControl(view, '[data-testid="workbook-view-controls-trigger"]');
  const mode = async (label: string) => view.evaluate(`Array.from(document.querySelectorAll('[data-testid="workbook-view-controls"] label')).find(label => label.textContent === ${JSON.stringify(label)}).querySelector('input').click()`);
  await mode('Page Break Preview');
  await wait(view, `window.__pageLabels.includes('Page 1')`);
  expect(await view.evaluate(`JSON.parse(localStorage.getItem('msheet-ui-settings')).worksheetViewMode`)).toBe('page-break-preview');
  await clickToolbarControl(view, '[data-testid="workbook-view-controls-trigger"]');
  await Bun.write(resolve(artifacts, "workbook-page-break-preview-browser.png"), await view.screenshot({format: "png"}));
  await clickToolbarControl(view, '[data-testid="workbook-view-controls-trigger"]');
  await view.evaluate(`window.__pageStrokes = []`); await mode('Page Layout');
  await wait(view, `window.__pageStrokes.includes('#64748b') && window.__pageStrokes.includes('#94a3b8')`);
  await view.navigate(origin);
  await wait(view, `Array.from(document.querySelectorAll('[data-testid="workbook-view-controls"] label')).find(label => label.textContent === 'Page Layout')?.querySelector('input').checked === true`);
  await clickToolbarControl(view, '[data-testid="workbook-view-controls-trigger"]'); await mode('Normal');
  expect(await view.evaluate(`JSON.parse(localStorage.getItem('msheet-ui-settings')).worksheetViewMode`)).toBe('normal');
}, 30_000);

test("compiled default app previews Text to Columns and preserves overwrite undo/redo", async () => {
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  await view.evaluate(`(() => {
    const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
    const data = new DataTransfer(); data.setData('text/plain', ${JSON.stringify('"Tea,12"\tkeep')});
    grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData: data}));
  })()`);
  await wait(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === 'Tea,12'`);
  // Paste selects its whole rectangle. Select the single source column.
  await view.evaluate(`(() => {const input = document.querySelector('[data-testid="active-cell-label"]'); input.focus();
    Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, 'A1');
    input.dispatchEvent(new Event('input', {bubbles: true})); input.dispatchEvent(new KeyboardEvent('keydown', {key: 'Enter', bubbles: true, cancelable: true}));})()`);
  await wait(view, `document.querySelector('[data-testid="workbook-text-to-columns"]')?.disabled === false`);
  await clickToolbarControl(view, '[data-testid="workbook-text-to-columns"]');
  await wait(view, `!!document.querySelector('[data-testid="text-to-columns-dialog"]')`);
  expect(await view.evaluate(`document.querySelector('[data-testid="text-to-columns-preview"]').textContent`)).toContain("Tea12");
  expect(await view.evaluate(`document.querySelector('[data-testid="text-to-columns-output-range"]').textContent`)).toBe("Sheet1!A1:B1");
  expect(await view.evaluate(`document.querySelector('[data-testid="text-to-columns-apply"]').disabled`)).toBe(true);
  await Bun.write(resolve(artifacts, "workbook-text-to-columns-browser.png"), await view.screenshot({format: "png"}));
  await view.click('[data-testid="text-to-columns-allow-overwrite"]');
  await view.click('[data-testid="text-to-columns-apply"]');
  await wait(view, `!document.querySelector('[data-testid="text-to-columns-dialog"]') && document.querySelector('textarea[aria-label="Formula bar"]')?.value === 'Tea'`);
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').click()`);
  await wait(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === 'Tea,12'`);
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Redo').click()`);
  await wait(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === 'Tea'`);
  await view.evaluate(`(() => {const input = document.querySelector('[data-testid="active-cell-label"]'); input.focus();
    Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, 'B1');
    input.dispatchEvent(new Event('input', {bubbles: true})); input.dispatchEvent(new KeyboardEvent('keydown', {key: 'Enter', bubbles: true, cancelable: true}));})()`);
  await wait(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === '12'`);
}, 30_000);

test("compiled default app imports and exports CSV/TSV and cancels a file read on New", async () => {
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="delimited-text-file-input"]')`);
  await view.evaluate(`(() => {
    window.__textDownloads = []; const urls = new Map(), create = URL.createObjectURL;
    URL.createObjectURL = blob => {const url = create(blob); urls.set(url, blob); return url;};
    HTMLAnchorElement.prototype.click = function() {if (this.download && urls.has(this.href))
      window.__textDownloads.push({blob: urls.get(this.href), name: this.download});};
  })()`);
  const importText = async (name: string, text: string) => view.evaluate(`(() => {
    const input = document.querySelector('[data-testid="delimited-text-file-input"]'), data = new DataTransfer();
    data.items.add(new File([${JSON.stringify(text)}], ${JSON.stringify(name)}));
    input.files = data.files; input.dispatchEvent(new Event('change', {bubbles: true}));
  })()`);
  const exportText = async (kind: "csv" | "tsv", count: number) => {
    await wait(view, `document.querySelector('[data-testid="delimited-text-menu-button"]')?.disabled === false`);
    await clickToolbarControl(view, '[data-testid="delimited-text-menu-button"]');
    await view.evaluate(`document.querySelector('[data-testid="delimited-text-export-${kind}"]').scrollIntoView({block: 'nearest'})`);
    await view.click(`[data-testid="delimited-text-export-${kind}"]`);
    await wait(view, `window.__textDownloads.length === ${count}`);
  };
  await importText("Sales.csv", '10,=A1*2\n"hello, ""world""","line 1\nline 2"');
  await wait(view, `!!document.querySelector('[data-testid="delimited-import-dialog"]')`);
  await view.click('[data-testid="delimited-import-formulas"]');
  await view.click('[data-testid="delimited-import-apply"]');
  await wait(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === '10'`);
  await exportText("csv", 1); await exportText("tsv", 2);
  expect(await view.evaluate(`Promise.all(window.__textDownloads.map(async entry => ({name: entry.name, text: await entry.blob.text()})))`)).toEqual([
    {name: "Sales.csv", text: '10,20\n"hello, ""world""","line 1\nline 2"'},
    {name: "Sales.tsv", text: '10\t20\n"hello, ""world"""\t"line 1\nline 2"'},
  ]);
  await importText("broken.csv", '"unterminated');
  await wait(view, `document.querySelector('[data-testid="delimited-text-import-error"]')?.textContent === 'Invalid delimited text.'`);
  await exportText("csv", 3);
  expect(await view.evaluate(`window.__textDownloads[2].blob.text()`)).toBe('10,20\n"hello, ""world""","line 1\nline 2"');
  await view.evaluate(`(() => {const original = File.prototype.text; File.prototype.text = function() {
    if (this.name === 'late.tsv') return new Promise(resolve => {window.__finishTextRead = () => resolve('obsolete');});
    return original.call(this);
  };})()`);
  await importText("late.tsv", "obsolete");
  await wait(view, `typeof window.__finishTextRead === 'function'`);
  await clickToolbarControl(view, '[data-testid="workbook-new"]');
  await wait(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === '' && document.querySelector('[data-testid="delimited-text-menu-button"]')?.disabled === false`);
  await view.evaluate(`window.__finishTextRead()`);
  await importText("Fresh.tsv", "Name\tValue\nNew\t7");
  await wait(view, `document.querySelector('[data-testid="delimited-import-dialog"]')?.textContent.includes('New')`);
  await view.click('[data-testid="delimited-import-apply"]');
  await wait(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === 'Name'`);
  await exportText("tsv", 4);
  expect(await view.evaluate(`window.__textDownloads[3].name`)).toBe("Fresh.tsv");
  expect(await view.evaluate(`window.__textDownloads[3].blob.text()`)).toBe("Name\tValue\nNew\t7");
  await wait(view, `document.querySelector('[role="status"]')?.textContent === 'Saved locally'`);
  await view.navigate(origin);
  await wait(view, `Array.from(document.querySelectorAll('[role="tab"]')).some(tab => tab.textContent === 'Fresh')`);
  expect(await view.evaluate(`Array.from(document.querySelectorAll('[role="tab"]')).map(tab => tab.textContent)`)).toEqual(["Sheet1", "Fresh"]);
  await view.evaluate(`Array.from(document.querySelectorAll('[role="tab"]')).find(tab => tab.textContent === 'Fresh').click()`);
  await wait(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === 'Name'`);
  await Bun.write(resolve(artifacts, "workbook-delimited-text-browser.png"), await view.screenshot({format: "png"}));
}, 30_000);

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
    const saved = await readNativeTestFile(bytes);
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
    await Bun.write(resolve(artifacts, `workbook-validation-${behavior}-browser.png`), await view.screenshot({format: "png"}));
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
    if (path.includes("native-export.worker-")) {
      expect(rendered.filter((module: {id: string}) => /\/packages\/workbook-runtime\/src\/(WorkbookRuntime\.ts|prepare-command\.ts|internal\/command-coordinator\.ts)$/.test(module.id))).toEqual([]);
    }
  }
});

async function revealToolbarControl(view: Bun.WebView, selector: string) {
  const toolbarId = await view.evaluate(`(() => {const control = document.querySelector(${JSON.stringify(selector)});
    return control?.closest('[hidden]')?.closest('[role="toolbar"]')?.getAttribute('data-testid') ?? null;})()`);
  if (typeof toolbarId === "string") await view.click(`[data-testid="${toolbarId}"] button[aria-label="More tools"]`);
}

async function clickToolbarControl(view: Bun.WebView, selector: string) {
  await revealToolbarControl(view, selector);
  await view.click(selector);
}

async function wait(view: Bun.WebView, expression: string) {
  const end = Date.now() + 15_000;
  while (Date.now() < end) {
    if (await view.evaluate(expression)) return;
    await Bun.sleep(50);
  }
  throw Error(`Timed out: ${expression}; active: ${await view.evaluate("document.activeElement?.outerHTML")}; page: ${await view.evaluate("document.body.innerText")}`);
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

async function readSavedBytes(view: Bun.WebView, workbookId?: string): Promise<Uint8Array | null> {
  const expression = workbookId === undefined ? readActiveLibraryBytes : `new Promise((resolve, reject) => {
    const open = indexedDB.open('msheet-workbook-library', 1);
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

async function readRecord(view: Bun.WebView, key: string): Promise<string | null> {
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

async function writeRecord(view: Bun.WebView, key: string, raw: string) {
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
  expect(await view.evaluate(`window.__releaseWorkers`)).toMatchObject({savers: 1, saveTerminations: 0});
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
  expect(JSON.parse(savedAfterRetry!).document.workbook.pivotTables["pivot-1"].definition.measures[0].summarizeBy).toBe("sum");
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
  expect((await adapter.import(downloaded)).document).toEqual((await adapter.import((await readSavedBytes(view))!)).document);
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
  expect(withoutEvaluationInputs((await adapter.import((await readSavedBytes(view))!)).document)).toEqual(withoutEvaluationInputs(importedXlsx.document));
  expect(requests.some(path => /native-export\.worker-[^/]+\.js$/.test(path))).toBe(true);
  expect(requests.some(path => /pivot-computation\.worker-[^/]+\.js$/.test(path))).toBe(true);
  expect(requests.some(path => path.startsWith("/src/") || path.startsWith("/@"))).toBe(false);
}, 60_000);

test("compiled print preview restores grid focus without a focused opener", async () => {
  await using view = new Bun.WebView({width: 1000, height: 700, dataStore: "ephemeral"});
  await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  expect(await view.evaluate(`(() => {
    document.activeElement?.blur?.();
    const noOpener = document.activeElement === document.body;
    document.dispatchEvent(new KeyboardEvent('keydown', {key: 'p', ctrlKey: true, bubbles: true, cancelable: true}));
    return noOpener;
  })()`)).toBe(true);
  await wait(view, `document.activeElement?.getAttribute('aria-label') === 'Close print preview'`);
  await view.evaluate(`document.activeElement.dispatchEvent(new KeyboardEvent('keydown', {key: 'Escape', bubbles: true, cancelable: true}))`);
  await wait(view, `!document.querySelector('[data-testid="print-preview"]') && document.activeElement?.getAttribute('data-testid') === 'workbook-grid'`);
  expect(await view.evaluate(`!!document.querySelector('[role="alert"]')`)).toBe(false);
}, 30_000);

// Deliberately seed obsolete storage to prove compiled startup ignores it and preserves its records.
test("compiled startup ignores obsolete autosaves and reopens current native saves", async () => {
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-workspace"]')`);
  const obsolete = "{obsolete-invalid-save";
  await writeRecord(view, "autosave", obsolete);
  await view.evaluate(`(() => {localStorage.setItem('msheet-data', '{broken'); localStorage.setItem('msheet-data-recovery-authoritative', '1');})()`);
  await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-workspace"]')`);
  expect(await view.evaluate(`!!document.querySelector('[role="alert"]')`)).toBe(false);
  expect((await new RuntimeMsheetFormatAdapter({}).import((await readSavedBytes(view))!)).document.sheets["sheet-1"].cells).toHaveLength(0);
  expect(await readRecord(view, "autosave")).toBe(obsolete);
  const current = await readNativeTestFile(new Uint8Array(await seedBytes()));
  await writeRecord(view, "workbook-runtime-v2-autosave", current);
  await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-pivot-measure-sum"] select')`);
  expect(await view.evaluate(`document.querySelector('[role="status"]')?.textContent`)).toBe("Saved locally");
  expect(await readRecord(view, "workbook-runtime-v2-autosave")).toBe(current);
  expect(await readRecord(view, "autosave")).toBe(obsolete);
}, 60_000);

test("compiled startup preserves an unreadable save while a new blank workbook autosaves edits", async () => {
  await using view = new Bun.WebView({width: 800, height: 600, dataStore: "ephemeral"});
  await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-workspace"]')`);
  await writeRecord(view, "workbook-runtime-v2-autosave", "broken save");
  const brokenId = await view.evaluate(`(${readActiveLibraryRecord}).then(record => record.entry.id)`) as string;
  const brokenBytes = await readSavedBytes(view, brokenId);
  expect(brokenBytes).not.toBeNull();
  expect(brokenBytes!.byteLength).toBeGreaterThan(0);
  await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-workspace"]')
    && !!document.querySelector('[data-testid="workbook-grid"]')
    && document.querySelector('[data-testid="unopenable-workbook-notice"]')?.textContent.includes('could not be opened')`);
  expect(await readSavedBytes(view, brokenId)).toEqual(brokenBytes);
  const adapter = new RuntimeMsheetFormatAdapter({});
  expect((await adapter.import((await readSavedBytes(view))!)).document.sheets["sheet-1"].cells).toEqual([]);
  const newId = await view.evaluate(`document.querySelector('[data-testid="workbook-workspace"]').dataset.workbookId`) as string;
  expect(newId).not.toBe(brokenId);
  await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
    const data = new DataTransfer(); data.setData('text/plain', '7');
    grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData: data}));})()`);
  await wait(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === '7'
    && document.querySelector('[role="status"]')?.textContent === 'Saved locally'`);
  const saved = (await adapter.import((await readSavedBytes(view))!)).document;
  expect(saved.sheets["sheet-1"].cells).toHaveLength(1);
  expect(saved.sheets["sheet-1"].cells[0]).toMatchObject({row: 0, col: 0, data: {content: {input: "7"}}});
  expect(await view.evaluate(`(${readActiveLibraryRecord}).then(record => record.entry.id)`)).toBe(newId);
  expect(await readSavedBytes(view, brokenId)).toEqual(brokenBytes);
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
  await writeRecord(view, "workbook-runtime-v2-autosave", await readNativeTestFile(bytes));
  await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-chart-object-1"]')`);
  await view.evaluate(`document.querySelector('[data-testid="workbook-chart-object-1"]').focus()`);
  await wait(view, `document.querySelector('[data-testid="workbook-duplicate-object"]')?.disabled === false`);
  await view.evaluate(`document.querySelector('[data-testid="workbook-duplicate-object"]').click()`);
  await wait(view, `!!document.querySelector('[data-testid="workbook-chart-object-2"]')`);
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-chart-object-2"]').getAttribute('aria-label')`)).toBe("Sales chart Copy");
  await wait(view, `document.querySelector('[data-testid="workbook-chart-object-2"]')?.getAttribute('data-selected') === 'true'`);
  await Bun.write(resolve(artifacts, "workbook-object-duplication-browser.png"), await view.screenshot({format: "png"}));
}, 30_000);

test("compiled workspace shows selection summaries and saves status preferences", async () => {
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
    const data = new DataTransfer(); data.setData('text/plain', '10\\n20\\nNorth');
    grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData: data}));})()`);
  await wait(view, `document.querySelector('[data-testid="status-primary-summary"]')?.textContent === 'Sum: 30'`);
  expect(await view.evaluate(`document.querySelector('[data-testid="status-bar"]').textContent.includes('Count Nonblank: 3')`)).toBe(true);
  await view.evaluate(`document.querySelector('[data-testid="status-primary-summary"]').click()`);
  await wait(view, `!!document.querySelector('[data-testid="status-calculation-picker"]')`);
  expect(await view.evaluate(`document.querySelectorAll('[data-testid="status-bar"] [role="menuitemradio"]').length`)).toBe(6);
  await Bun.write(resolve(artifacts, "workbook-status-bar-browser.png"), await view.screenshot({format: "png"}));
  await view.evaluate(`document.querySelector('[data-testid="status-bar"] [role="menuitemradio"][aria-label="Maximum: 20"]').click()`);
  await wait(view, `document.querySelector('[data-testid="status-primary-summary"]')?.textContent === 'Maximum: 20'`);
  expect(await view.evaluate(`JSON.parse(localStorage.getItem('msheet-status-bar-preferences')).primarySummary`)).toBe("maximum");
  await view.evaluate(`document.querySelector('[data-testid="status-bar"] button[aria-label="Zoom in"]').click()`);
  expect(await view.evaluate(`document.querySelector('[data-testid="status-bar"] button[aria-label="Reset zoom to 100%"]').textContent`)).toBe("110%");
}, 35_000);

test("compiled application menus navigate by keyboard and insert rows with undo", async () => {
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
    const data = new DataTransfer(); data.setData('text/plain', '10');
    grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData: data}));})()`);
  await wait(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === '10'`);
  await view.evaluate(`(() => {const trigger = document.querySelector('[role="menubar"] button'); trigger.focus();
    trigger.dispatchEvent(new KeyboardEvent('keydown', {key:'ArrowRight', bubbles:true}));})()`);
  expect(await view.evaluate(`document.activeElement.textContent`)).toBe("Edit");
  await view.evaluate(`document.activeElement.dispatchEvent(new KeyboardEvent('keydown', {key:'ArrowDown', bubbles:true}))`);
  await wait(view, `document.activeElement?.getAttribute('data-command-id') === 'undo'`);
  await view.evaluate(`document.activeElement.dispatchEvent(new KeyboardEvent('keydown', {key:'Escape', bubbles:true}))`);
  await wait(view, `document.activeElement?.textContent === 'Edit' && !document.querySelector('[role="menu"]:not([hidden])')`);
  await view.evaluate(`Array.from(document.querySelectorAll('[role="menubar"] > div > button')).find(button => button.textContent === 'Insert').click()`);
  await wait(view, `!!document.querySelector('[data-testid="app-menu-submenu-insert-rows"]')`);
  await view.evaluate(`document.querySelector('[data-testid="app-menu-submenu-insert-rows"]').dispatchEvent(new KeyboardEvent('keydown', {key:'ArrowRight', bubbles:true}))`);
  await wait(view, `document.activeElement?.getAttribute('data-command-id') === 'insert-rows-above'`);
  await Bun.write(resolve(artifacts, "workbook-app-menu-browser.png"), await view.screenshot({format: "png"}));
  await view.evaluate(`document.activeElement.click()`);
  await wait(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === '' && !document.querySelector('[role="menu"]:not([hidden])')`);
  await view.evaluate(`Array.from(document.querySelectorAll('[role="menubar"] > div > button')).find(button => button.textContent === 'Edit').click()`);
  await wait(view, `!!document.querySelector('[data-command-id="undo"]')`);
  await view.evaluate(`document.querySelector('[data-command-id="undo"]').click()`);
  await wait(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === '10'`);
  expect(await view.evaluate(`document.activeElement?.getAttribute('data-testid')`)).toBe("workbook-grid");
}, 35_000);

test("compiled toolbars traverse visible controls without taking input navigation keys", async () => {
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  await view.evaluate(`(() => {const first = document.querySelector('[data-testid="workbook-command-finder-open"]'); first.focus();
    first.dispatchEvent(new KeyboardEvent('keydown', {key:'ArrowRight', bubbles:true}));})()`);
  expect(await view.evaluate(`document.activeElement.getAttribute('aria-label')`)).toBe("Copy");
  await view.evaluate(`document.activeElement.dispatchEvent(new KeyboardEvent('keydown', {key:'Home', bubbles:true}))`);
  expect(await view.evaluate(`document.activeElement.getAttribute('aria-label')`)).toBe("Copy");
  await view.evaluate(`(() => {const bold = document.querySelector('[data-testid="workbook-formatting-toolbar"] button[aria-label="Bold (Ctrl+B)"]'); bold.focus();
    bold.dispatchEvent(new KeyboardEvent('keydown', {key:'ArrowRight', bubbles:true}));})()`);
  expect(await view.evaluate(`document.activeElement.getAttribute('aria-label')`)).toBe("Italic (Ctrl+I)");
  await revealToolbarControl(view, 'select[aria-label="Font family"]');
  expect(await view.evaluate(`(() => {const select = document.querySelector('select[aria-label="Font family"]'); select.focus();
    const allowed = select.dispatchEvent(new KeyboardEvent('keydown', {key:'Home', bubbles:true, cancelable:true}));
    return allowed && document.activeElement === select;})()`)).toBe(true);
}, 35_000);

for (const width of [360, 640]) test(`compiled ${width}px toolbars expose overflow controls and keep hidden-owner file failures visible`, async () => {
  await using view = new Bun.WebView({width, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  await wait(view, `Array.from(document.querySelectorAll('[role="toolbar"]')).every(toolbar => toolbar.dataset.layoutMode !== 'full')`);
  expect(await view.evaluate(`Array.from(document.querySelectorAll('[role="toolbar"]')).every(toolbar => toolbar.getBoundingClientRect().height < 65)`)).toBe(true);
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-text-to-columns"]').getClientRects().length`)).toBe(0);
  await Bun.write(resolve(artifacts, `workbook-compact-toolbars-${width}-browser.png`), await view.screenshot({format: "png"}));
  await view.evaluate(`document.querySelector('[data-testid="workbook-command-toolbar"] button[aria-label="More tools"]').click()`);
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-text-to-columns"]').getClientRects().length > 0`)).toBe(true);
  await view.evaluate(`document.querySelector('[data-testid="workbook-command-toolbar"] button[aria-label="More tools"]').click()`);
  await view.evaluate(`(() => {const input = document.querySelector('[data-testid="workbook-open-file"]');
    const data = new DataTransfer(); data.items.add(new File(['invalid-json'], 'broken.msheet', {type:'application/json'}));
    input.files = data.files; input.dispatchEvent(new Event('change', {bubbles:true}));})()`);
  await wait(view, `!!document.querySelector('[role="alert"]')`);
  expect(await view.evaluate(`Array.from(document.querySelectorAll('[role="alert"]')).some(alert => alert.getClientRects().length > 0 && !alert.closest('[hidden]'))`)).toBe(true);
}, 35_000);

test("compiled workbook header persists renames, follows undo and names downloaded copies", async () => {
  await using view = new Bun.WebView({width: 360, height: 760, dataStore: "ephemeral"});
  await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-name"]')`);
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-name"]').textContent`)).toBe("Untitled spreadsheet");
  const rename = async (name: string) => {
    await view.click('[data-testid="workbook-name"]');
    await view.evaluate(`(() => {const input = document.querySelector('[data-testid="workbook-name-input"]');
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, ${JSON.stringify(name)});
      input.dispatchEvent(new Event('input', {bubbles:true}));})()`);
    await view.evaluate(`document.querySelector('[data-testid="workbook-name-input"]').dispatchEvent(new KeyboardEvent('keydown', {key:'Enter', bubbles:true, cancelable:true}))`);
    await wait(view, `document.querySelector('[data-testid="workbook-name"]')?.textContent === ${JSON.stringify(name)}`);
  };
  await rename("Q3 Planning");
  expect(await view.evaluate(`(${readActiveLibraryRecord}).then(record => record.entry.name)`)).toBe("Q3 Planning");
  await clickToolbarControl(view, '[data-testid="workbook-command-toolbar"] button[aria-label="Undo"]');
  await wait(view, `document.querySelector('[data-testid="workbook-name"]')?.textContent === 'Untitled spreadsheet'`);
  expect(await view.evaluate(`(${readActiveLibraryRecord}).then(record => record.entry.name)`)).toBeNull();
  await rename("Annual Budget");
  await wait(view, `document.querySelector('[role="status"]')?.textContent === 'Saved locally'`);
  const saved = await readSavedBytes(view); expect(saved).not.toBeNull();
  const adapter = new RuntimeMsheetFormatAdapter({formulaFunctionPacks: FORMULA_FUNCTION_PACKS});
  expect((await adapter.import(saved!)).document.settings.workbookName).toBe("Annual Budget");
  await view.navigate(origin);
  await wait(view, `document.querySelector('[data-testid="workbook-name"]')?.textContent === 'Annual Budget'`);
  await view.evaluate(`HTMLAnchorElement.prototype.click = function() {if (this.download) window.__identityDownload = this.download;}`);
  await view.evaluate(`Array.from(document.querySelectorAll('[role="menubar"] > div > button')).find(button => button.textContent === 'File').click()`);
  await view.click('[data-command-id="file-save-copy"]');
  await wait(view, `!!window.__identityDownload`);
  expect(await view.evaluate(`window.__identityDownload`)).toBe("Annual Budget.msheet");
  expect(await view.evaluate(`document.documentElement.scrollWidth <= innerWidth`)).toBe(true);
  await Bun.write(resolve(artifacts, "workbook-identity-360-browser.png"), await view.screenshot({format: "png"}));
}, 30_000);

test("compiled sheet tabs use native pointer capture to reorder without activation and cancel safely", async () => {
  await using view = new Bun.WebView({width: 900, height: 700, backend: {type: "chrome", url: false}, dataStore: "ephemeral"});
  // Bun can reuse Chrome's test-origin storage between views. Clear only this
  // isolated test server's origin before loading the application.
  await view.navigate("about:blank");
  await view.cdp("Storage.clearDataForOrigin", {origin, storageTypes: "all"});
  await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-sheet-tabs"]')`);
  for (const count of [2, 3]) {
    await view.click('[aria-label="Add sheet"]');
    await wait(view, `document.querySelectorAll('[role="tab"]').length === ${count}`);
  }
  const rect = async (index: number) => await view.evaluate(`(() => {const rect = document.querySelectorAll('[role="tab"]')[${index}].getBoundingClientRect();
    return {x: rect.left + rect.width / 2, y: rect.top + rect.height / 2};})()`) as {x: number; y: number};
  const start = await rect(0), end = await rect(2);
  await view.evaluate(`(() => {
    document.addEventListener('gotpointercapture', event => {if (event.target.matches('[role="tab"]')) window.__capturedTab = event.target.dataset.sheetId;});
    document.addEventListener('lostpointercapture', event => {if (event.target.matches('[role="tab"]')) window.__releasedTab = event.target.dataset.sheetId;});
  })()`);
  const mouse = async (type: string, point: {x: number; y: number}) => {
    await view.cdp("Input.dispatchMouseEvent", {type, x: point.x, y: point.y, button: "left", buttons: type === "mouseReleased" ? 0 : 1, clickCount: type === "mouseMoved" ? 0 : 1});
  };
  await mouse("mousePressed", start); await mouse("mouseMoved", {...end, x: end.x + 8});
  await wait(view, `!!document.querySelector('[data-testid="sheet-tab-drop-indicator"]')`);
  expect(await view.evaluate(`document.querySelector('[role="tab"]').getAttribute('data-dragging')`)).toBe("true");
  expect(await view.evaluate(`window.__capturedTab`)).toBe("sheet-1");
  await Bun.write(resolve(artifacts, "workbook-sheet-tab-drag-browser.png"), await view.screenshot({format: "png"}));
  await mouse("mouseReleased", {...end, x: end.x + 8});
  await wait(view, `Array.from(document.querySelectorAll('[role="tab"]'), tab => tab.textContent).join(',') === 'Sheet2,Sheet3,Sheet1'`);
  expect(await view.evaluate(`document.querySelector('[role="tab"][aria-selected="true"]').textContent`)).toBe("Sheet3");
  expect(await view.evaluate(`window.__releasedTab`)).toBe("sheet-1");
  await clickToolbarControl(view, '[data-testid="workbook-command-toolbar"] button[aria-label="Undo"]');
  await wait(view, `document.querySelector('[role="tab"]').textContent === 'Sheet1'`);
  await mouse("mousePressed", start); await mouse("mouseMoved", {...end, x: end.x + 8});
  await wait(view, `!!document.querySelector('[data-testid="sheet-tab-drop-indicator"]')`);
  await view.press("Escape");
  await mouse("mouseReleased", {...end, x: end.x + 8});
  expect(await view.evaluate(`Array.from(document.querySelectorAll('[role="tab"]'), tab => tab.textContent).join(',')`)).toBe("Sheet1,Sheet2,Sheet3");
  expect(await view.evaluate(`!!document.querySelector('[data-testid="sheet-tab-drop-indicator"]')`)).toBe(false);
}, 30_000);

test("compiled sheet context commands target inactive tabs and show accessible mobile dialogs", async () => {
  await using view = new Bun.WebView({width: 900, height: 700, backend: {type: "chrome", url: false}, dataStore: "ephemeral"});
  // Bun can reuse Chrome's test-origin storage between views. Clear only this
  // isolated test server's origin before loading the application.
  await view.navigate("about:blank");
  await view.cdp("Storage.clearDataForOrigin", {origin, storageTypes: "all"});
  await view.navigate(origin); await wait(view, `!!document.querySelector('[role="tab"]')`);
  await view.click('[aria-label="Add sheet"]'); await wait(view, `document.querySelectorAll('[role="tab"]').length === 2`);
  const source = '[role="tab"][data-sheet-id="sheet-1"]';
  const menuItem = async (label: string) => {
    await view.evaluate(`Array.from(document.querySelectorAll('[role="menuitem"]')).find(item => item.textContent.trim() === ${JSON.stringify(label)}).click()`);
  };
  await view.click(source, {button: "right"});
  await wait(view, `!!document.querySelector('[role="menu"]:not([hidden])')`);
  expect(await view.evaluate(`document.querySelector('[role="tab"][aria-selected="true"]').textContent`)).toBe("Sheet2");
  await view.evaluate(`Array.from(document.querySelectorAll('[role="menuitem"]')).find(item => item.textContent.includes('Rename sheet')).click()`);
  await wait(view, `document.activeElement?.getAttribute('aria-label') === 'Rename sheet'`);
  await view.type("Data"); await view.press("Enter");
  await wait(view, `document.querySelector('${source}')?.textContent === 'Data'`);
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-sheet-feedback"]').textContent.includes('Renamed worksheet to Data')`)).toBe(true);
  expect(await view.evaluate(`document.querySelector('[role="tab"][aria-selected="true"]').textContent`)).toBe("Sheet2");
  await view.resize(360, 760);
  await view.click(source, {button: "right"});
  await wait(view, `!!document.querySelector('[role="menu"]:not([hidden])')`);
  await Bun.write(resolve(artifacts, "workbook-sheet-menu-mobile-browser.png"), await view.screenshot({format: "png"}));
  await menuItem("Tab color…");
  await wait(view, `document.activeElement?.getAttribute('aria-label') === 'No tab color'`);
  await view.press("ArrowRight");
  expect(await view.evaluate(`document.activeElement.getAttribute('data-color')`)).toBe("#ffffff");
  expect(await view.evaluate(`document.documentElement.scrollWidth <= innerWidth && document.querySelector('[role="dialog"]').getBoundingClientRect().right <= innerWidth`)).toBe(true);
  await Bun.write(resolve(artifacts, "workbook-sheet-color-mobile-browser.png"), await view.screenshot({format: "png"}));
  await view.click('[data-testid="sheet-tab-color-submit"]');
  await wait(view, `!!document.querySelector('[data-testid="sheet-tab-color-indicator"]') && !document.querySelector('[role="dialog"]')`);
  await view.click(source, {button: "right"}); await menuItem("Hide sheet");
  await wait(view, `document.querySelectorAll('[role="tab"]').length === 1`);
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-sheet-feedback"]').textContent.includes('Hidden Data')`)).toBe(true);
  expect(await view.evaluate(`document.querySelector('[role="tab"]').textContent`)).toBe("Sheet2");
  await view.click('[role="tab"]', {button: "right"}); await menuItem("Unhide sheet…");
  await wait(view, `document.activeElement?.getAttribute('data-testid') === 'unhide-sheet-select'`);
  await view.click('[data-testid="unhide-sheet-submit"]');
  await wait(view, `document.querySelectorAll('[role="tab"]').length === 2 && !document.querySelector('[role="dialog"]')`);
  await view.click(source, {button: "right"}); await menuItem("Delete sheet");
  await wait(view, `!!document.querySelector('[role="dialog"]')`);
  await view.press("Escape");
  await wait(view, `document.activeElement?.getAttribute('data-sheet-id') === 'sheet-1' && !document.querySelector('[role="dialog"]')`);
  expect(await view.evaluate(`document.querySelectorAll('[role="tab"]').length`)).toBe(2);
  await wait(view, `document.querySelector('[role="status"]')?.textContent === 'Saved locally'`);
  const bytes = await readSavedBytes(view); expect(bytes).not.toBeNull();
  const adapter = new RuntimeMsheetFormatAdapter({formulaFunctionPacks: FORMULA_FUNCTION_PACKS});
  const restored = loadWorkbookRuntime((await adapter.import(bytes!)).document, {}, () => {});
  expect(restored.status).toBe("loaded");
  if (restored.status !== "loaded") throw Error(restored.message);
  try {
    expect(restored.runtime.snapshot().sheets.map(sheet => sheet.name)).toEqual(["Data", "Sheet2"]);
    expect(restored.runtime.snapshot().sheet("sheet-1").tabColor).toBe("#ffffff");
  } finally {restored.runtime.dispose();}
}, 35_000);

test("compiled all-sheets navigation reveals overflowed tabs and announces creation", async () => {
  await using view = new Bun.WebView({width: 360, height: 760, backend: {type: "chrome", url: false}, dataStore: "ephemeral"});
  await view.navigate("about:blank"); await view.cdp("Storage.clearDataForOrigin", {origin, storageTypes: "all"});
  await view.navigate(origin); await view.resize(360, 760);
  expect(await view.evaluate(`innerWidth`)).toBe(360);
  await wait(view, `!!document.querySelector('[role="tab"]')`);
  for (const count of [2, 3, 4, 5, 6]) {
    await view.click('[aria-label="Add sheet"]');
    await wait(view, `document.querySelectorAll('[role="tab"]').length === ${count}`);
  }
  await wait(view, `document.querySelector('[role="tablist"]').scrollLeft > 0`);
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-sheet-feedback"]').textContent.includes('Worksheet added')`)).toBe(true);
  const before = await view.evaluate(`document.querySelector('[role="tablist"]').scrollLeft`);
  await view.click('[aria-label="Scroll sheet tabs left"]');
  await wait(view, `document.querySelector('[role="tablist"]').scrollLeft < ${before}`);
  expect(await view.evaluate(`document.querySelector('[role="tab"][aria-selected="true"]').textContent`)).toBe("Sheet6");
  await view.click('[data-testid="workbook-all-sheets"]');
  await wait(view, `document.activeElement?.getAttribute('role') === 'menuitemradio'`);
  expect(await view.evaluate(`document.activeElement.textContent.trim().endsWith('Sheet6')`)).toBe(true);
  await Bun.write(resolve(artifacts, "workbook-all-sheets-mobile-browser.png"), await view.screenshot({format: "png"}));
  await view.press("Home"); await view.press("Enter");
  await wait(view, `document.querySelector('[role="tab"][aria-selected="true"]')?.textContent === 'Sheet1' && !document.querySelector('[role="menu"]:not([hidden])')`);
  await wait(view, `document.querySelector('[role="tablist"]').scrollLeft < 1`);
  await wait(view, `document.activeElement?.getAttribute('data-sheet-id') === 'sheet-1'`);
  expect(await view.evaluate(`document.activeElement?.getAttribute('data-sheet-id')`)).toBe("sheet-1");
  expect(await view.evaluate(`document.documentElement.scrollWidth <= innerWidth`)).toBe(true);
}, 30_000);

for (const [name, exercise] of [
  ["formula display", exerciseShowFormulas],
  ["worksheet headings", exerciseWorksheetHeadings],
  ["formula bar visibility", exerciseFormulaBarVisibility],
] as const) test(`compiled View menu preserves data, focus, and layout: ${name}`, async () => {
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await exercise(view, origin);
}, 20_000);

for (const [name, exercise] of localizationScenarios) test(`compiled localization: ${name}`, async () => {
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await exercise(view, origin);
}, 25_000);

for (const [name, exercise] of formulaEditingScenarios) test(`compiled formula editing: ${name}`, async () => {
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await exercise(view, origin);
}, 25_000);

for (const [name, width, exercise] of cleanupScenarios) test(`compiled data cleanup: ${name}`, async () => {
  await using view = new Bun.WebView({width, height: 900, dataStore: "ephemeral"});
  await exercise(view, origin);
}, 25_000);

for (const [name, exercise] of tableScenarios) test(`compiled tables: ${name}`, async () => {
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await exercise(view, origin);
}, 25_000);

for (const [name, exercise] of [...filterNavigationScenarios, ...filterApplyScenarios]) test(`compiled filter navigation: ${name}`, async () => {
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await exercise(view, origin);
}, 25_000);

test("compiled wrapping expands the row in one save and restores exact dimensions through history", async () => {
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  const text = "one two three four five six seven eight nine ten";
  await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
    const data = new DataTransfer(); data.setData('text/plain', ${JSON.stringify(text)});
    grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData: data}));})()`);
  await wait(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === ${JSON.stringify(text)} && document.querySelector('[role="status"]')?.textContent === 'Saved locally'`);
  const saved = async () => {
    const bytes = await readSavedBytes(view); expect(bytes).not.toBeNull();
    return (await new RuntimeMsheetFormatAdapter({}).import(bytes!)).document;
  };
  const before = await saved(), saves = await view.evaluate(`window.__releaseWorkers.saves`);
  expect(before.sheets["sheet-1"].rowHeights[0]).toBeUndefined();
  await clickToolbarControl(view, 'button[aria-label="Text wrapping"][aria-haspopup="menu"]');
  await view.evaluate(`Array.from(document.querySelector('[role="menu"][aria-label="Text wrapping"]').querySelectorAll('button')).find(button => button.textContent.trim() === 'Wrap').click()`);
  await wait(view, `document.querySelector('[role="menu"][aria-label="Text wrapping"] button[aria-checked="true"]')?.textContent.trim() === 'Wrap' && document.querySelector('[role="status"]')?.textContent === 'Saved locally' && window.__releaseWorkers.saves > ${saves}`);
  const wrapped = await saved();
  await Bun.write(resolve(artifacts, "workbook-automatic-row-height-browser.png"), await view.screenshot({format: "png"}));
  expect(wrapped.sheets["sheet-1"].rowHeights[0]).toBeGreaterThan(24);
  expect(await view.evaluate(`window.__releaseWorkers.saves`)).toBe(Number(saves) + 1);
  // A real editor uses the same measured geometry as the committed canvas row.
  await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus(); grid.dispatchEvent(new KeyboardEvent('keydown', {key: 'F2', bubbles: true}));})()`);
  await wait(view, `!!document.querySelector('textarea[aria-label="Cell editor"]')`);
  expect(await view.evaluate(`Number.parseFloat(document.querySelector('textarea[aria-label="Cell editor"]').style.height)`)).toBe(wrapped.sheets["sheet-1"].rowHeights[0]);
  await view.evaluate(`document.querySelector('textarea[aria-label="Cell editor"]').dispatchEvent(new KeyboardEvent('keydown', {key: 'Escape', bubbles: true}))`);
  await wait(view, `!document.querySelector('textarea[aria-label="Cell editor"]')`);
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').click()`);
  await wait(view, `document.querySelector('[role="menu"][aria-label="Text wrapping"] button[aria-checked="true"]')?.textContent.trim() === 'Overflow' && document.querySelector('[role="status"]')?.textContent === 'Saved locally'`);
  expect(await saved()).toEqual(before);
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Redo').click()`);
  await wait(view, `document.querySelector('[role="menu"][aria-label="Text wrapping"] button[aria-checked="true"]')?.textContent.trim() === 'Wrap' && document.querySelector('[role="status"]')?.textContent === 'Saved locally'`);
  expect(await saved()).toEqual(wrapped);
  await view.navigate(origin);
  await wait(view, `document.querySelector('[role="menu"][aria-label="Text wrapping"] button[aria-checked="true"]')?.textContent.trim() === 'Wrap'`);
  expect(await saved()).toEqual(wrapped);
  expect(await view.evaluate(`!!document.querySelector('[role="alert"]')`)).toBe(false);
}, 30_000);

test("compiled initial and font-loaded row reflow saves geometry without adding undo steps", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {}), adapter = new RuntimeMsheetFormatAdapter({});
  const text = "i".repeat(80);
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: text}]});
  await runtime.execute({kind: "cells.formatRanges", sheetId: "sheet-1", ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}],
    format: {wrapStyle: "wrap", fontFamily: "ReflowBrowserFixture"}});
  expect(runtime.snapshot().sheet("sheet-1").rowHeights[0]).toBeUndefined();
  const seed = await adapter.export(runtime.snapshot().document()); runtime.dispose();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin); await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  await writeRecord(view, "workbook-runtime-v2-autosave", await readNativeTestFile(seed.bytes));
  await view.navigate(origin);
  await wait(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === ${JSON.stringify(text)} && document.querySelector('[role="status"]')?.textContent === 'Saved locally' && window.__releaseWorkers.saves > 0`);
  const saved = async () => (await adapter.import((await readSavedBytes(view))!)).document;
  const initial = await saved(), height = initial.sheets["sheet-1"].rowHeights[0];
  expect(height).toBeGreaterThan(24);
  expect(await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').disabled`)).toBe(true);
  const saves = await view.evaluate(`window.__releaseWorkers.saves`);
  await view.evaluate(`(async () => {
    const style = document.createElement('style'); style.textContent = '@font-face {font-family: ReflowBrowserFixture; src: url(/fixtures/row-reflow.woff)}';
    document.head.appendChild(style);
    const probe = document.createElement('span'); probe.style.fontFamily = 'ReflowBrowserFixture';
    probe.style.position = 'fixed'; probe.style.visibility = 'hidden'; probe.textContent = 'iiii';
    document.body.appendChild(probe); probe.getBoundingClientRect();
    await document.fonts.ready; probe.remove();
    if (!document.fonts.check('13px ReflowBrowserFixture')) throw new Error('Fixture font did not load');
  })()`);
  await wait(view, `window.__releaseWorkers.saves > ${saves} && document.querySelector('[role="status"]')?.textContent === 'Saved locally'`);
  const reflowed = await saved();
  expect(reflowed.sheets["sheet-1"].rowHeights[0]).toBeGreaterThan(height!);
  expect(await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').disabled`)).toBe(true);
  expect(await view.evaluate(`window.__releaseWorkers.saves`)).toBe(Number(saves) + 1);
  await Bun.write(resolve(artifacts, "workbook-font-reflow-browser.png"), await view.screenshot({format: "png"}));
  // One actual edit is still one undo step after both lifecycle refreshes.
  await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
    const data = new DataTransfer(); data.setData('text/plain', 'short');
    grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData: data}));})()`);
  await wait(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === 'short' && document.querySelector('[role="status"]')?.textContent === 'Saved locally'`);
  const edited = await saved();
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').click()`);
  await wait(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === ${JSON.stringify(text)} && document.querySelector('[role="status"]')?.textContent === 'Saved locally'`);
  expect(await saved()).toEqual(reflowed);
  expect(await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').disabled`)).toBe(true);
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Redo').click()`);
  await wait(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === 'short' && document.querySelector('[role="status"]')?.textContent === 'Saved locally'`);
  expect(await saved()).toEqual(edited);
  expect(await view.evaluate(`!!document.querySelector('[role="alert"]')`)).toBe(false);
}, 30_000);

test("compiled undo remeasures older font geometry in one save and preserves redo", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {}), adapter = new RuntimeMsheetFormatAdapter({});
  const original = "i".repeat(80), shorter = "i".repeat(20);
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: original}]});
  await runtime.execute({kind: "cells.formatRanges", sheetId: "sheet-1", ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}],
    format: {wrapStyle: "wrap", fontFamily: "ReflowBrowserFixture"}});
  const seed = await adapter.export(runtime.snapshot().document()); runtime.dispose();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin); await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  await writeRecord(view, "workbook-runtime-v2-autosave", await readNativeTestFile(seed.bytes));
  await view.navigate(origin);
  const settled = (text: string) => wait(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === ${JSON.stringify(text)} && document.querySelector('[role="status"]')?.textContent === 'Saved locally'`);
  await settled(original); await wait(view, `window.__releaseWorkers.saves > 0`);
  const saved = async () => (await adapter.import((await readSavedBytes(view))!)).document;
  const initial = await saved();
  await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
    const data = new DataTransfer(); data.setData('text/plain', ${JSON.stringify(shorter)});
    grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData: data}));})()`);
  await settled(shorter);
  const beforeFontSaves = await view.evaluate(`window.__releaseWorkers.saves`);
  await view.evaluate(`(async () => {
    const style = document.createElement('style'); style.textContent = '@font-face {font-family: ReflowBrowserFixture; src: url(/fixtures/row-reflow.woff)}';
    document.head.appendChild(style);
    const probe = document.createElement('span'); probe.style.fontFamily = 'ReflowBrowserFixture';
    probe.style.position = 'fixed'; probe.style.visibility = 'hidden'; probe.textContent = 'iiii';
    document.body.appendChild(probe); probe.getBoundingClientRect(); await document.fonts.ready; probe.remove();
  })()`);
  await wait(view, `window.__releaseWorkers.saves > ${beforeFontSaves}`); await settled(shorter);
  const edited = await saved(), beforeUndoSaves = await view.evaluate(`window.__releaseWorkers.saves`);
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').click()`);
  await settled(original);
  const undone = await saved(), newHeight = undone.sheets["sheet-1"].rowHeights[0];
  expect(newHeight).toBeGreaterThan(initial.sheets["sheet-1"].rowHeights[0]!);
  expect(undone).toEqual({...initial, results: {...initial.results, automaticRows: [{sheetId: "sheet-1", row: 0, baseSize: null, size: newHeight}]}, sheets: {...initial.sheets, "sheet-1": {...initial.sheets["sheet-1"], rowHeights: {0: newHeight}}}});
  expect(await view.evaluate(`window.__releaseWorkers.saves`)).toBe(Number(beforeUndoSaves) + 1);
  expect(await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').disabled`)).toBe(true);
  await Bun.write(resolve(artifacts, "workbook-undo-font-reflow-browser.png"), await view.screenshot({format: "png"}));
  const beforeRedoSaves = await view.evaluate(`window.__releaseWorkers.saves`);
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Redo').click()`);
  await settled(shorter); expect(await saved()).toEqual(edited);
  expect(await view.evaluate(`window.__releaseWorkers.saves`)).toBe(Number(beforeRedoSaves) + 1);
  expect(await view.evaluate(`!!document.querySelector('[role="alert"]')`)).toBe(false);
}, 30_000);

test("compiled native reload retains automatic row minimum through shrink undo and redo", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {}), adapter = new RuntimeMsheetFormatAdapter({});
  const original = "wrapped text ".repeat(16), shorter = "short";
  await runtime.execute({kind: "sheet.setDimensions", sheetId: "sheet-1", axis: "row", writes: [{index: 0, size: 40}]});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: original}]});
  await runtime.execute({kind: "cells.formatRanges", sheetId: "sheet-1", ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], format: {wrapStyle: "wrap"}});
  const seed = await adapter.export(runtime.snapshot().document()); runtime.dispose();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin); await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  await writeRecord(view, "workbook-runtime-v2-autosave", await readNativeTestFile(seed.bytes));
  await view.navigate(origin);
  const settled = (text: string) => wait(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === ${JSON.stringify(text)} && document.querySelector('[role="status"]')?.textContent === 'Saved locally'`);
  const saved = async () => (await adapter.import((await readSavedBytes(view))!)).document;
  await settled(original); await wait(view, `window.__releaseWorkers.saves > 0`);
  const expanded = await saved();
  expect(expanded.sheets["sheet-1"].rowHeights[0]).toBeGreaterThan(40);
  expect(expanded.results.automaticRows).toEqual([{sheetId: "sheet-1", row: 0, baseSize: 40, size: expanded.sheets["sheet-1"].rowHeights[0]}]);
  await view.navigate(origin); await settled(original);
  expect(await saved()).toEqual(expanded);
  const beforeEdit = Number(await view.evaluate(`window.__releaseWorkers.saves`));
  await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
    const data = new DataTransfer(); data.setData('text/plain', ${JSON.stringify(shorter)});
    grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData: data}));})()`);
  await settled(shorter);
  const shrunk = await saved(); expect(shrunk.sheets["sheet-1"].rowHeights[0]).toBe(40);
  expect(shrunk.results.automaticRows).toBeUndefined();
  expect(Number(await view.evaluate(`window.__releaseWorkers.saves`))).toBe(beforeEdit + 1);
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').click()`);
  await settled(original); expect(await saved()).toEqual(expanded);
  expect(Number(await view.evaluate(`window.__releaseWorkers.saves`))).toBe(beforeEdit + 2);
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Redo').click()`);
  await settled(shorter); expect(await saved()).toEqual(shrunk);
  expect(Number(await view.evaluate(`window.__releaseWorkers.saves`))).toBe(beforeEdit + 3);
}, 30_000);

test("compiled color pickers apply presets remember custom colors and reset", async () => {
  const adapter = new RuntimeMsheetFormatAdapter({});
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin); await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  const saved = async () => (await adapter.import((await readSavedBytes(view))!)).document;
  await clickToolbarControl(view, 'button[aria-label="Text color"]');
  await wait(view, `!!document.querySelector('[aria-label="Use text color #34a853"]')`);
  await view.evaluate(`document.querySelector('[aria-label="Use text color #34a853"]').click()`);
  await wait(view, `document.querySelector('[role="status"]')?.textContent === 'Saved locally'`);
  expect((await saved()).sheets["sheet-1"].cells[0].data.format?.textColor).toBe("#34a853");
  await clickToolbarControl(view, 'button[aria-label="Text color"]');
  await wait(view, `!!document.querySelector('[data-testid="text-color-more-input"]')`);
  await view.evaluate(`(() => {const input = document.querySelector('[data-testid="text-color-more-input"]'); Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, '#123456'); input.dispatchEvent(new Event('input', {bubbles: true})); input.dispatchEvent(new Event('change', {bubbles: true}));})()`);
  await wait(view, `document.querySelector('[role="status"]')?.textContent === 'Saved locally' && !document.querySelector('[data-testid="text-color-more-input"]')`);
  expect((await saved()).customColors).toContain("#123456");
  await clickToolbarControl(view, 'button[aria-label="Background color"]');
  await wait(view, `!!document.querySelector('[aria-label="Use background color #123456"]')`);
  expect(await view.evaluate(`document.querySelector('[aria-label="Use background color #123456"]').getBoundingClientRect().width > 0`)).toBe(true);
  await Bun.write(resolve(artifacts, "workbook-custom-color-picker.png"), await view.screenshot({format: "png"}));
  await view.evaluate(`document.querySelector('[aria-label="Use background color #123456"]').click()`);
  await wait(view, `document.querySelector('[role="status"]')?.textContent === 'Saved locally'`);
  expect((await saved()).sheets["sheet-1"].cells[0].data.format?.bgColor).toBe("#123456");
  await clickToolbarControl(view, 'button[aria-label="Background color"]');
  await wait(view, `!!document.querySelector('[role="menu"]:not([hidden])')`);
  await view.evaluate(`Array.from(document.querySelectorAll('[role="menu"] button')).find(button => button.textContent === 'Reset').click()`);
  await wait(view, `document.querySelector('[role="status"]')?.textContent === 'Saved locally'`);
  expect((await saved()).sheets["sheet-1"].cells[0].data.format?.bgColor).toBeUndefined();
}, 20_000);

test("compiled conditional formatting retains drag references and persists new-rule priority with history", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {}), adapter = new RuntimeMsheetFormatAdapter({});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "9"}]});
  await runtime.execute({kind: "conditionalFormat.create", sheetId: "sheet-1", definition: {
    ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], condition: {type: "cellValue", operator: "greaterThan", value: 5}, format: {bgColor: "#0000ff"}}});
  const initial = runtime.snapshot().document(), seed = await adapter.export(initial); runtime.dispose();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin); await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  await writeRecord(view, "workbook-runtime-v2-autosave", await readNativeTestFile(seed.bytes)); await view.navigate(origin);
  await wait(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === '9'`);
  const saved = async () => (await adapter.import((await readSavedBytes(view))!)).document;
  const panel = '[data-testid="workbook-conditional-format-panel"]';
  const clickText = async (text: string, root = panel) => {
    const lookup = `Array.from(document.querySelector(${JSON.stringify(root)})?.querySelectorAll('button') ?? []).find(button => (button.getAttribute("aria-label") ?? button.textContent.trim()) === ${JSON.stringify(text)})`;
    await wait(view, `!!(${lookup})`); await view.evaluate(`(${lookup}).click()`);
  };
  await clickToolbarControl(view, '[data-testid="workbook-conditional-format-open"]');
  await wait(view, `document.activeElement?.getAttribute("data-testid") === "workbook-grid"`);
  await clickText("New rule");
  await view.evaluate(`(() => {const input = document.querySelector(${JSON.stringify(panel + ' input[aria-label="Threshold"]')}); Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, '3'); input.dispatchEvent(new Event('input', {bubbles: true}));})()`);
  const beforeSaves = await view.evaluate(`window.__releaseWorkers.saves`);
  await clickText("Add rule");
  await wait(view, `document.querySelectorAll(${JSON.stringify(panel + ' button[aria-label^="Edit rule"]')}).length === 2 && document.querySelector('[role="status"]')?.textContent === 'Saved locally'`);
  const after = await saved();
  expect(after.sheets["sheet-1"].conditionalFormats?.map(rule => [rule.id, rule.priority])).toEqual([["rule-2", 0], ["rule-1", 1]]);
  expect(await view.evaluate(`window.__releaseWorkers.saves`)).toBe(Number(beforeSaves) + 1);
  await clickText("Undo", "body"); await wait(view, `document.querySelectorAll(${JSON.stringify(panel + ' button[aria-label^="Edit rule"]')}).length === 1 && document.querySelector('[role="status"]')?.textContent === 'Saved locally'`);
  expect(await saved()).toEqual(initial);
  await clickText("Redo", "body"); await wait(view, `document.querySelectorAll(${JSON.stringify(panel + ' button[aria-label^="Edit rule"]')}).length === 2 && document.querySelector('[role="status"]')?.textContent === 'Saved locally'`);
  expect(await saved()).toEqual(after);
  await view.navigate(origin); await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  await clickToolbarControl(view, '[data-testid="workbook-conditional-format-open"]');
  await wait(view, `document.querySelectorAll(${JSON.stringify(panel + ' button[aria-label^="Edit rule"]')}).length === 2`);
  await clickText("New rule"); await view.click('[data-testid="conditional-format-rule-family-select"]');
  await clickText("Formula", '[data-testid="conditional-format-rule-family-menu"]');
  await view.click('[data-testid="conditional-format-rule-option-select"]');
  await clickText("Custom formula is", '[data-testid="conditional-format-rule-option-menu"]');
  await view.click(panel + ' input[aria-label="Formula"]');
  const drag = async (start: [number, number], end: [number, number]) => {
    for (const [type, point] of [["pointerdown", start], ["pointermove", end], ["pointerup", end]] as const) {
      await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'), rect = grid.getBoundingClientRect(); grid.dispatchEvent(new PointerEvent(${JSON.stringify(type)}, {bubbles: true, cancelable: true, pointerId: 7, pointerType: 'mouse', isPrimary: true, button: 0, buttons: ${type === "pointerup" ? 0 : 1}, clientX: rect.left + ${60 + point[1] * 100}, clientY: rect.top + ${34 + point[0] * 24}}));})()`);
    }
  };
  await drag([0, 1], [1, 2]);
  await wait(view, `document.querySelector(${JSON.stringify(panel + ' input[aria-label="Formula"]')})?.value === '=B1:C2'`);
  expect(await view.evaluate(`document.querySelector(${JSON.stringify(panel + ' input[aria-label="Apply to range"]')}).value`)).toBe("A1");
  await drag([0, 0], [1, 0]);
  await wait(view, `document.querySelector(${JSON.stringify(panel + ' input[aria-label="Formula"]')})?.value === '=A1:A2'`);
  await Bun.write(resolve(artifacts, "workbook-conditional-format-reference.png"), await view.screenshot({format: "png"}));
}, 30_000);

test("compiled Ctrl and Command drags preserve disjoint cell and header ranges through formatting history", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {}), adapter = new RuntimeMsheetFormatAdapter({});
  const seed = await adapter.export(runtime.snapshot().document()); runtime.dispose();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin); await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  await writeRecord(view, "workbook-runtime-v2-autosave", await readNativeTestFile(seed.bytes)); await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  const gesture = async (start: [number, number], end: [number, number], modifier: "ctrlKey" | "metaKey") => {
    for (const [type, point] of [["pointerdown", start], ["pointermove", end], ["pointerup", end]] as const) {
      await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'), rect = grid.getBoundingClientRect(); grid.dispatchEvent(new PointerEvent(${JSON.stringify(type)}, {bubbles: true, cancelable: true, pointerId: 9, pointerType: 'mouse', isPrimary: true, button: 0, buttons: ${type === "pointerup" ? 0 : 1}, ${modifier}: true, clientX: rect.left + ${point[0]}, clientY: rect.top + ${point[1]}}));})()`);
    }
  };
  await gesture([260, 82], [360, 106], "ctrlKey"); // Add C3:D4 to A1.
  await gesture([460, 12], [460, 12], "metaKey"); // Add column E.
  await gesture([25, 178], [25, 178], "ctrlKey"); // Add row 7.
  await Bun.write(resolve(artifacts, "workbook-disjoint-selection.png"), await view.screenshot({format: "png"}));
  await clickToolbarControl(view, 'button[aria-label="Bold (Ctrl+B)"]');
  await wait(view, `document.querySelector('[role="status"]')?.textContent === 'Saved locally'`);
  const saved = async () => (await adapter.import((await readSavedBytes(view))!)).document;
  const after = await saved(), expected = new Set(["0,0", "2,2", "2,3", "3,2", "3,3"]);
  for (let row = 0; row < 20; row++) expected.add(`${row},4`);
  for (let col = 0; col < 10; col++) expected.add(`6,${col}`);
  const restored = loadWorkbookRuntime(after, {}, error => {throw error;}), styled: string[] = [];
  expect(restored.status).toBe("loaded"); if (restored.status !== "loaded") throw Error(restored.message);
  try {
    for (let row = 0; row < 20; row++) for (let col = 0; col < 10; col++)
      if (restored.runtime.snapshot().format("sheet-1", {row, col}).format?.bold) styled.push(`${row},${col}`);
    expect(styled.sort()).toEqual([...expected].sort());
  } finally {restored.runtime.dispose();}
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').click()`);
  await wait(view, `document.querySelector('[role="status"]')?.textContent === 'Saved locally' && Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').disabled`);
  expect((await saved()).sheets["sheet-1"].cells).toEqual([]);
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Redo').click()`);
  await wait(view, `document.querySelector('[role="status"]')?.textContent === 'Saved locally' && Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Redo').disabled`);
  expect(await saved()).toEqual(after);
}, 20_000);

test("compiled selected-column resize previews before one saved undoable commit", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {}), adapter = new RuntimeMsheetFormatAdapter({});
  const seed = await adapter.export(runtime.snapshot().document()); runtime.dispose();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin); await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  await writeRecord(view, "workbook-runtime-v2-autosave", await readNativeTestFile(seed.bytes)); await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  const pointer = async (type: string, x: number, ctrlKey = false) => {
    await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'), rect = grid.getBoundingClientRect(); grid.dispatchEvent(new PointerEvent(${JSON.stringify(type)}, {bubbles: true, cancelable: true, pointerId: 9, pointerType: 'mouse', isPrimary: true, button: 0, buttons: ${type === "pointerup" ? 0 : 1}, ctrlKey: ${ctrlKey}, clientX: rect.left + ${x}, clientY: rect.top + 12}));})()`);
  };
  for (const [x, add] of [[160, false], [360, true]] as const) {
    await pointer("pointerdown", x, add); await pointer("pointerup", x, add);
  }
  await pointer("pointerdown", 450); await pointer("pointermove", 470);
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-resize-preview"]')?.style.left`)).toBe("470px");
  expect(await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').disabled`)).toBe(true);
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-resize-size"]')?.textContent`)).toBe("120px");
  await Bun.write(resolve(artifacts, "workbook-selected-resize.png"), await view.screenshot({format: "png"}));
  await pointer("pointerup", 470);
  await wait(view, `document.querySelector('[role="status"]')?.textContent === 'Saved locally' && !Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').disabled`);
  const saved = async () => (await adapter.import((await readSavedBytes(view))!)).document;
  const after = await saved();
  expect(after.sheets["sheet-1"].columnWidths).toEqual({1: 120, 3: 120});
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').click()`);
  await wait(view, `document.querySelector('[role="status"]')?.textContent === 'Saved locally' && Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').disabled`);
  expect((await saved()).sheets["sheet-1"].columnWidths).toEqual({});
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Redo').click()`);
  await wait(view, `document.querySelector('[role="status"]')?.textContent === 'Saved locally' && Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Redo').disabled`);
  expect(await saved()).toEqual(after);
  await view.navigate(origin); await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  expect(await saved()).toEqual(after);
}, 20_000);

test("compiled header double-click auto-fits disjoint columns and multiline rows with saved history", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {}), adapter = new RuntimeMsheetFormatAdapter({});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "B"}, {row: 0, col: 2, input: "A somewhat longer value"}, {row: 2, col: 1, input: "line1\nline2"}]});
  await runtime.execute({kind: "sheet.setDimensions", sheetId: "sheet-1", axis: "column", writes: [{index: 0, size: 260}, {index: 2, size: 260}]});
  await runtime.execute({kind: "sheet.setDimensions", sheetId: "sheet-1", axis: "row", writes: [{index: 2, size: 80}]});
  const seed = await adapter.export(runtime.snapshot().document()); runtime.dispose();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin); await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  await writeRecord(view, "workbook-runtime-v2-autosave", await readNativeTestFile(seed.bytes)); await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  const event = async (type: string, x: number, y: number, ctrlKey = false) => {
    await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'), rect = grid.getBoundingClientRect(); grid.dispatchEvent(new ${type === "dblclick" ? "MouseEvent" : "PointerEvent"}(${JSON.stringify(type)}, {bubbles: true, cancelable: true, pointerId: 9, pointerType: 'mouse', isPrimary: true, button: 0, buttons: ${type === "pointerdown" ? 1 : 0}, ctrlKey: ${ctrlKey}, clientX: rect.left + ${x}, clientY: rect.top + ${y}}));})()`);
  };
  for (const [x, add] of [[60, false], [420, true]] as const) {
    await event("pointerdown", x, 12, add); await event("pointerup", x, 12, add);
  }
  await event("dblclick", 310, 12);
  await wait(view, `document.querySelector('[role="status"]')?.textContent === 'Saved locally' && !Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').disabled`);
  const saved = async () => (await adapter.import((await readSavedBytes(view))!)).document;
  const columns = await saved();
  expect(columns.sheets["sheet-1"].columnWidths[0]).toBe(30);
  expect(columns.sheets["sheet-1"].columnWidths[2]).toBeGreaterThan(100);
  expect(columns.sheets["sheet-1"].columnWidths[2]).toBeLessThan(260);
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').click()`);
  await wait(view, `document.querySelector('[role="status"]')?.textContent === 'Saved locally' && Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').disabled`);
  expect((await saved()).sheets["sheet-1"].columnWidths).toEqual({0: 260, 2: 260});
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Redo').click()`);
  await wait(view, `document.querySelector('[role="status"]')?.textContent === 'Saved locally' && Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Redo').disabled`);
  expect(await saved()).toEqual(columns);
  await event("dblclick", 25, 152);
  await wait(view, `document.querySelector('[role="status"]')?.textContent === 'Saved locally'`);
  // The save worker can finish after the event resolves; wait for the actual stored dimension.
  let after = await saved();
  for (let attempt = 0; after.sheets["sheet-1"].rowHeights[2] !== 44 && attempt < 100; attempt++) {await Bun.sleep(20); after = await saved();}
  expect(after.sheets["sheet-1"].rowHeights[2]).toBe(44);
  await Bun.write(resolve(artifacts, "workbook-header-auto-fit.png"), await view.screenshot({format: "png"}));
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').click()`);
  await wait(view, `document.querySelector('[role="status"]')?.textContent === 'Saved locally' && !Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Redo').disabled`);
  expect(await saved()).toEqual(columns);
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Redo').click()`);
  await wait(view, `document.querySelector('[role="status"]')?.textContent === 'Saved locally' && Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Redo').disabled`);
  expect(await saved()).toEqual(after);
  await view.navigate(origin); await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  expect(await saved()).toEqual(after);
}, 20_000);

test("compiled rapid off-grid selection and formula autofill preserve validation and history", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {}), adapter = new RuntimeMsheetFormatAdapter({});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=B1"}, {row: 0, col: 1, input: "7"}, {row: 1, col: 1, input: "9"}]});
  await runtime.execute({kind: "dataValidation.create", sheetId: "sheet-1", definition: {
    ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], allowBlank: false, invalidBehavior: "reject",
    condition: {kind: "customFormula", formula: "=A1=B1", formulaAnchor: {row: 0, col: 0}},
  }});
  const seed = await adapter.export(runtime.snapshot().document()); runtime.dispose();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin); await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  await writeRecord(view, "workbook-runtime-v2-autosave", await readNativeTestFile(seed.bytes)); await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  const saved = async () => (await adapter.import((await readSavedBytes(view))!)).document;
  const before = await saved();
  const drag = async (start: [number, number], end: [number, number]) => {
    await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'), rect = grid.getBoundingClientRect();
      for (const [type, point] of [['pointerdown', ${JSON.stringify(start)}], ['pointermove', ${JSON.stringify(end)}], ['pointerup', ${JSON.stringify(end)}]])
        grid.dispatchEvent(new PointerEvent(type, {bubbles: true, cancelable: true, pointerId: 8, pointerType: 'mouse', isPrimary: true, button: 0, buttons: type === 'pointerup' ? 0 : 1, clientX: rect.left + point[0], clientY: rect.top + point[1]}));})()`);
  };
  await drag([60, 30], [1600, 1000]); // All events precede the next animation frame.
  await clickToolbarControl(view, 'button[aria-label="Bold (Ctrl+B)"]');
  await wait(view, `document.querySelector('[role="status"]')?.textContent === 'Saved locally' && !Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').disabled`);
  const selected = loadWorkbookRuntime(await saved(), {}, () => {});
  expect(selected.status).toBe("loaded"); if (selected.status !== "loaded") throw Error(selected.message);
  try {
    let count = 0;
    for (let row = 0; row < 20; row++) for (let col = 0; col < 10; col++) if (selected.runtime.snapshot().format("sheet-1", {row, col}).format?.bold) count++;
    expect(count).toBe(200);
  } finally {selected.runtime.dispose();}
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').click()`);
  await wait(view, `document.querySelector('[role="status"]')?.textContent === 'Saved locally' && Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').disabled`);
  expect(await saved()).toEqual(before);
  await drag([60, 30], [60, 30]);
  await drag([149, 47], [149, 54]);
  await wait(view, `document.querySelector('[role="status"]')?.textContent === 'Saved locally' && !Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').disabled`);
  const after = await saved(), loaded = loadWorkbookRuntime(after, {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    expect(loaded.runtime.snapshot().cell("sheet-1", {row: 1, col: 0})?.input).toBe("=B2");
    expect(loaded.runtime.snapshot().cell("sheet-1", {row: 1, col: 0})?.value).toEqual({kind: "number", value: 9});
    expect(loaded.runtime.snapshot().dataValidation("sheet-1", {row: 1, col: 0})?.rule.condition).toEqual({kind: "customFormula", formula: "=A2=B2", formulaAnchor: {row: 1, col: 0}});
  } finally {loaded.runtime.dispose();}
  await Bun.write(resolve(artifacts, "workbook-formula-autofill.png"), await view.screenshot({format: "png"}));
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').click()`);
  await wait(view, `document.querySelector('[role="status"]')?.textContent === 'Saved locally' && Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').disabled`);
  expect(await saved()).toEqual(before);
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Redo').click()`);
  await wait(view, `document.querySelector('[role="status"]')?.textContent === 'Saved locally' && Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Redo').disabled`);
  expect(await saved()).toEqual(after);
}, 20_000);

test("compiled spill-child selection shows localized values in the formula bar without authoring inputs", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {}), adapter = new RuntimeMsheetFormatAdapter({});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "={1.5,2.5;3.5,4.5}"}]});
  await runtime.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR", decimalSeparator: ",", thousandsSeparator: " "}});
  const seed = await adapter.export(runtime.snapshot().document()); runtime.dispose();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin); await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  await writeRecord(view, "workbook-runtime-v2-autosave", await readNativeTestFile(seed.bytes)); await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  const before = await readRecord(view, "workbook-runtime-v2-autosave");
  await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'), rect = grid.getBoundingClientRect();
    for (const type of ['pointerdown', 'pointerup']) grid.dispatchEvent(new PointerEvent(type, {bubbles: true, cancelable: true, pointerId: 7, pointerType: 'mouse', isPrimary: true, button: 0, buttons: type === 'pointerdown' ? 1 : 0, clientX: rect.left + 160, clientY: rect.top + 54}));})()`);
  await wait(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === '4,5'`);
  expect(await view.evaluate(`document.querySelector('[data-testid="active-cell-label"]')?.value`)).toBe("B2");
  await Bun.write(resolve(artifacts, "workbook-spill-child-formula-bar.png"), await view.screenshot({format: "png"}));
  await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus(); grid.dispatchEvent(new KeyboardEvent('keydown', {key: 'ArrowLeft', bubbles: true}));})()`);
  await wait(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === '3,5'`);
  expect(await view.evaluate(`document.querySelector('[data-testid="active-cell-label"]')?.value`)).toBe("A2");
  expect(await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').disabled`)).toBe(true);
  expect(await readRecord(view, "workbook-runtime-v2-autosave")).toBe(before);
}, 20_000);

test("compiled temporal cells retain localized canvas text and grid pointers dismiss number formats", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, settings: {locale: "en-US"}}, () => {}), adapter = new RuntimeMsheetFormatAdapter({});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "2/1/2024"}]});
  await runtime.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR"}});
  const seed = await adapter.export(runtime.snapshot().document()); runtime.dispose();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin); await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  await writeRecord(view, "workbook-runtime-v2-autosave", await readNativeTestFile(seed.bytes)); await view.navigate(origin + "?temporalTextProbe");
  await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  const before = await readRecord(view, "workbook-runtime-v2-autosave");
  for (const pointerType of ["mouse", "touch"]) {
    await clickToolbarControl(view, '[data-testid="workbook-number-format"]');
    await wait(view, `!!document.querySelector('[role="menu"][aria-label="Number format options"]')`);
    await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'), rect = grid.getBoundingClientRect();
      for (const type of ['pointerdown', 'pointerup']) grid.dispatchEvent(new PointerEvent(type, {bubbles: true, cancelable: true,
        pointerId: 7, pointerType: '${pointerType}', isPrimary: true, button: 0, buttons: type === 'pointerdown' ? 1 : 0, clientX: rect.left + 160, clientY: rect.top + 54}));})()`);
    await wait(view, `!document.querySelector('[role="menu"][aria-label="Number format options"]')`);
  }
  await wait(view, `window.__temporalText.includes('01/02/2024')`);
  expect(await view.evaluate(`window.__temporalText.includes('45323')`)).toBe(false);
  expect(await readRecord(view, "workbook-runtime-v2-autosave")).toBe(before);
  await Bun.write(resolve(artifacts, "workbook-temporal-display.png"), await view.screenshot({format: "png"}));
}, 20_000);

test("compiled context menu opens the full paste dialog and restores grid focus", async () => {
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
    const data = new DataTransfer(); data.setData('text/plain', '2');
    grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData: data}));})()`);
  await wait(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === '2'`);
  await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]');
    grid.dispatchEvent(new ClipboardEvent('copy', {bubbles: true, cancelable: true, clipboardData: new DataTransfer()}));
    const rect = grid.getBoundingClientRect();
    grid.dispatchEvent(new MouseEvent('contextmenu', {bubbles: true, cancelable: true, clientX: rect.left + 60, clientY: rect.top + 34}));})()`);
  await wait(view, `!!document.querySelector('[data-testid="workbook-context-pasteSpecial-trigger"]')`);
  await view.click('[data-testid="workbook-context-pasteSpecial-trigger"]');
  await wait(view, `!!document.querySelector('[data-testid="workbook-context-pasteSpecial.dialog"]')`);
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-context-pasteSpecial.dialog"]').disabled`)).toBe(false);
  await view.click('[data-testid="workbook-context-pasteSpecial.dialog"]');
  await wait(view, `!!document.querySelector('[data-testid="workbook-paste-special-dialog"]') && !document.querySelector('[data-testid="workbook-context-menu"]')`);
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-paste-special-dialog"]').textContent`)).toContain('Copy A1 to A1');
  await view.evaluate(`document.activeElement.dispatchEvent(new KeyboardEvent('keydown', {key: 'Escape', bubbles: true, cancelable: true}))`);
  await wait(view, `!document.querySelector('[role="dialog"]') && document.activeElement?.getAttribute('data-testid') === 'workbook-grid'`);
  expect(await view.evaluate(`document.querySelector('textarea[aria-label="Formula bar"]').value`)).toBe('2');
}, 30_000);

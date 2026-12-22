import {readNativeTestFile} from "../../../../packages/msheet-format/src/__tests__/helpers/native-test-file";
import {readActiveLibraryRecord, readActiveSplitPreferences} from "./workbook-library-storage";
import {afterAll, beforeAll, expect, test} from "bun:test";
import {resolve} from "node:path";
import {readdir} from "node:fs/promises";
import {createWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {RuntimeWorkbookXlsxAdapter} from "@msheet/workbook-xlsx/runtime";
import {parseXlsxWorkbook, serializeXlsxWorkbook} from "@msheet/workbook-xlsx";
import {readXlsx} from "@msheet/xlsx";
import {exerciseWorkbookFileLifecycle} from "./workbook-file-lifecycle";
import {openPivotValueSettings, readMenuCommand, runFinderCommand, runMenuCommand, runSaveAs} from "./workbook-test-controls";
import {pageShortcutLabel, pageShortcutTitle} from "./workbook-shortcut-labels";
import {exerciseShowFormulas, exerciseWorksheetHeadings, exerciseFormulaBarVisibility} from "./workbook-view-behavior";
import {localizationScenarios} from "./workbook-localization-behavior";
import {cleanupScenarios} from "./workbook-cleanup-behavior";
import {artifacts, dist, withoutEvaluationInputs, revealToolbarControl, clickToolbarControl, wait, seedBytes, readSavedBytes, readRecord, writeRecord, startReleaseServer} from "./runtime-release-helpers";

let server: ReturnType<typeof Bun.serve>, origin: string;
let requests: string[];
let xlsxAssets: string[];
beforeAll(async () => {
  ({server, origin, requests, xlsxAssets} = await startReleaseServer());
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
    && document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`);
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
    && document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`);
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
  await wait(view, `!!document.querySelector('[data-testid="workbook-pivot-item-menu-sum"]') && document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`);
  await view.evaluate(`(() => {
    const blobs = new Map(), create = URL.createObjectURL, click = HTMLAnchorElement.prototype.click;
    URL.createObjectURL = blob => {const url = create(blob); blobs.set(url, blob); return url;};
    HTMLAnchorElement.prototype.click = function() {
      if (this.download && blobs.has(this.href)) {blobs.get(this.href).arrayBuffer().then(buffer => {window.__downloadBytes = Array.from(new Uint8Array(buffer));}); return;}
      return click.call(this);
    };
  })()`);
  await runFinderCommand(view, "file-download-xlsx");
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
  expect(await view.evaluate(`document.querySelector('[data-testid="command-finder-layer"] [role=option]')?.textContent`)).toContain(await pageShortcutLabel(view, "fill-down"));
  await search("fill right");
  expect(await view.evaluate(`document.querySelector('[data-testid="command-finder-layer"] [role=option]')?.textContent`)).toContain(await pageShortcutLabel(view, "fill-right"));
  await search("command finder");
  expect(await view.evaluate(`document.querySelector('[data-testid="command-finder-layer"] [role=option]')?.textContent`)).toContain(await pageShortcutLabel(view, "command-finder"));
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
  await wait(view, `!!document.querySelector('[role="dialog"][aria-label="Go to"]')`);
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
  // View options are View menu commands; zoom is the status bar slider.
  await view.evaluate(`(() => {const slider = document.querySelector('[data-testid="status-bar"] input[type=range]');
    Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(slider, '400');
    slider.dispatchEvent(new Event('input', {bubbles: true})); slider.dispatchEvent(new Event('change', {bubbles: true}));})()`);
  await wait(view, `document.querySelector('[data-testid="status-bar"] input[type=range]')?.getAttribute('aria-valuenow') === '200'`);
  expect(await view.evaluate(`document.querySelector('[aria-label="Zoom in"]').disabled`)).toBe(false);
  const point = async (x: number, y: number) => view.evaluate(`(() => {
    const grid = document.querySelector('[data-testid="workbook-grid"]'), rect = grid.getBoundingClientRect();
    for (const type of ['pointerdown', 'pointerup']) grid.dispatchEvent(new PointerEvent(type,
      {bubbles: true, cancelable: true, pointerId: 1, pointerType: "mouse", isPrimary: true, button: 0, buttons: type === "pointerup" ? 0 : 1, clientX: rect.left + ${x}, clientY: rect.top + ${y}}));
  })()`);
  // 200%: headers are 100×48, cells are 200×48. B2's center is (400,120).
  await point(400, 120);
  await wait(view, `document.querySelector('[data-testid="active-cell-label"]')?.value === 'B2'`);
  const toggle = async (index: number) => runMenuCommand(view, ["view-formula-bar", "view-formulas", "view-headings"][index]!);
  await toggle(1);
  await wait(view, `window.__viewText.includes('=1+2')`);
  await toggle(2);
  await point(10, 10);
  await wait(view, `document.querySelector('[data-testid="active-cell-label"]')?.value === 'A1'`);
  // Hide menus: the title and menu row goes, the grid host grows by its height, and clicks still hit the right cell
  // (headings hidden at 200%: cells are 200×48, so B2's center is (300,72)).
  const hostHeight = async () => Number(await view.evaluate(`document.querySelector('[data-testid="workbook-grid-host"]').getBoundingClientRect().height`));
  const rowHeight = Number(await view.evaluate(`document.querySelector('[data-testid="workbook-title-row"]').getBoundingClientRect().height`));
  const before = await hostHeight();
  expect(rowHeight).toBeGreaterThan(30);
  // One row (name, menus, save state), not the former header plus menu bar.
  expect(rowHeight).toBeLessThanOrEqual(40);
  await runMenuCommand(view, "view-menus");
  await wait(view, `!document.querySelector('[data-testid="workbook-title-row"]') && !!document.querySelector('[data-testid="workbook-show-menus"]')`);
  expect(await hostHeight()).toBeCloseTo(before + rowHeight, 0);
  await point(300, 72);
  await wait(view, `document.querySelector('[data-testid="active-cell-label"]')?.value === 'B2'`);
  expect(JSON.parse(String(await view.evaluate(`localStorage.getItem('msheet-ui-settings')`)))).toMatchObject({showMenus: false});
  // Show them again: the save state, read below, lives in that row.
  await view.click('[data-testid="workbook-show-menus"]');
  await wait(view, `!!document.querySelector('[data-testid="workbook-title-row"]') && !document.querySelector('[data-testid="workbook-show-menus"]')`);
  expect(await hostHeight()).toBeCloseTo(before, 0);
  await toggle(0);
  await wait(view, `!document.querySelector('textarea[aria-label="Formula bar"]')`);
  const saved = JSON.parse(String(await view.evaluate(`localStorage.getItem('msheet-ui-settings')`)));
  expect(saved).toMatchObject({showFormulaBar: false, showFormulas: true, showHeadings: false, showMenus: true});
  expect(saved.zoomPercent).toBeUndefined();
  await view.evaluate(`(() => {const slider = document.querySelector('[data-testid="status-bar"] input[type=range]');
    Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(slider, '600');
    slider.dispatchEvent(new Event('input', {bubbles: true})); slider.dispatchEvent(new Event('change', {bubbles: true}));})()`);
  await wait(view, `document.querySelector('[aria-label="Zoom in"]')?.disabled === true`);
  await wait(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`);
  await Bun.write(resolve(artifacts, "workbook-view-controls-browser.png"), await view.screenshot({format: "png"}));
  await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  expect(await view.evaluate(`!!document.querySelector('textarea[aria-label="Formula bar"]')`)).toBe(false);
  const shown = [];
  for (const id of ["view-menus", "view-formula-bar", "view-formulas", "view-headings"]) shown.push((await readMenuCommand(view, id)).checked);
  expect(shown).toEqual(["true", "false", "true", "false"]);
  expect(await view.evaluate(`document.querySelector('[data-testid="status-bar"] input[type=range]').getAttribute('aria-valuenow')`)).toBe('400');
}, 30_000);

test("compiled split controls scroll independently, drag dividers and restore preferences", async () => {
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  await runMenuCommand(view, "split-vertically");
  await wait(view, `!!document.querySelector('[data-testid="grid-vertical-split-bar"]')`);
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
  await runMenuCommand(view, "split-horizontally");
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
  await runMenuCommand(view, "view-freeze-top-row");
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
  const mode = async (id: string) => runMenuCommand(view, id);
  await mode('view-page-break-preview');
  await wait(view, `window.__pageLabels.includes('Page 1')`);
  expect(await view.evaluate(`JSON.parse(localStorage.getItem('msheet-ui-settings')).worksheetViewMode`)).toBe('page-break-preview');
  await Bun.write(resolve(artifacts, "workbook-page-break-preview-browser.png"), await view.screenshot({format: "png"}));
  await view.evaluate(`window.__pageStrokes = []`); await mode('view-page-layout');
  await wait(view, `window.__pageStrokes.includes('#64748b') && window.__pageStrokes.includes('#94a3b8')`);
  await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  expect((await readMenuCommand(view, "view-page-layout")).checked).toBe("true");
  await mode('view-normal');
  expect(await view.evaluate(`JSON.parse(localStorage.getItem('msheet-ui-settings')).worksheetViewMode`)).toBe('normal');
}, 30_000);

test("compiled default app previews Text to columns and preserves overwrite undo/redo", async () => {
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
  await runMenuCommand(view, "text-to-columns");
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
    await runFinderCommand(view, `file-export-${kind}`);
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
  await runMenuCommand(view, "file-new-workbook");
  await wait(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === ''`);
  expect((await readMenuCommand(view, "file-import-delimited")).enabled).toBe(true);
  await view.evaluate(`window.__finishTextRead()`);
  await importText("Fresh.tsv", "Name\tValue\nNew\t7");
  await wait(view, `document.querySelector('[data-testid="delimited-import-dialog"]')?.textContent.includes('New')`);
  await view.click('[data-testid="delimited-import-apply"]');
  await wait(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === 'Name'`);
  await exportText("tsv", 4);
  expect(await view.evaluate(`window.__textDownloads[3].name`)).toBe("Fresh.tsv");
  expect(await view.evaluate(`window.__textDownloads[3].blob.text()`)).toBe("Name\tValue\nNew\t7");
  await wait(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`);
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
      condition: {kind: "list", source: {kind: "reference", formula: "=$B$1:$B$2"}, formulaAnchor: {row: 0, col: 0}},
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
  await openPivotValueSettings(view, "sum");
  await view.evaluate(`(() => {const select = document.querySelector('${select}'); select.value = 'average'; select.dispatchEvent(new Event('change', {bubbles: true}));})()`);
  await wait(view, `document.querySelector('${select}')?.value === 'average' && document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`);
  expect(await view.evaluate(`window.__releaseWorkers.pivots`)).toBeGreaterThan(0);
  expect(await view.evaluate(`window.__releaseWorkers.saves`)).toBeGreaterThan(0);
  expect(await view.evaluate(`window.__releaseWorkers`)).toMatchObject({savers: 1, saveTerminations: 0});
  await view.navigate(origin);
  await openPivotValueSettings(view, "sum");
  await wait(view, `document.querySelector('${select}')?.value === 'average'`);
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-save-state"]')?.textContent`)).toBe("Saved in this browser");
  const savedBeforeFailure = await readRecord(view, "workbook-runtime-v2-autosave");
  await view.evaluate(`(() => {
    const put = IDBObjectStore.prototype.put; window.__failSave = true;
    IDBObjectStore.prototype.put = function(...args) {if (window.__failSave) throw new DOMException('Test quota failure', 'QuotaExceededError'); return put.apply(this, args);};
    const select = document.querySelector('${select}'); select.value = 'sum'; select.dispatchEvent(new Event('change', {bubbles: true}));
  })()`);
  await wait(view, `!!document.querySelector('[role="alert"]') && Array.from(document.querySelectorAll('button')).some(button => button.textContent === 'Retry save')`);
  expect(await readRecord(view, "workbook-runtime-v2-autosave")).toBe(savedBeforeFailure);
  await view.evaluate(`(() => {window.__failSave = false; Array.from(document.querySelectorAll('button')).find(button => button.textContent === 'Retry save').click();})()`);
  await wait(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved' && !document.querySelector('[role="alert"]')`);
  const savedAfterRetry = await readRecord(view, "workbook-runtime-v2-autosave");
  expect(JSON.parse(savedAfterRetry!).document.workbook.pivotTables["pivot-1"].definition.measures[0].summarizeBy).toBe("sum");
  await view.evaluate(`(() => {
    const blobs = new Map(), create = URL.createObjectURL, click = HTMLAnchorElement.prototype.click;
    URL.createObjectURL = blob => {const url = create(blob); blobs.set(url, blob); return url;};
    HTMLAnchorElement.prototype.click = function() {
      if (this.download && blobs.has(this.href)) {blobs.get(this.href).arrayBuffer().then(buffer => {window.__downloadBytes = Array.from(new Uint8Array(buffer));}); return;}
      return click.call(this);
    };
  })()`);
  await runSaveAs(view, "msheet");
  await wait(view, `!!window.__downloadBytes`);
  const downloaded = new Uint8Array(JSON.parse(String(await view.evaluate(`JSON.stringify(window.__downloadBytes)`))));
  const adapter = new RuntimeMsheetFormatAdapter({formulaFunctionPacks: FORMULA_FUNCTION_PACKS});
  expect((await adapter.import(downloaded)).document).toEqual((await adapter.import((await readSavedBytes(view))!)).document);
  await view.evaluate(`window.__downloadBytes = null`);
  await runFinderCommand(view, "file-download-xlsx");
  await wait(view, `!!window.__downloadBytes`);
  const xlsx = new Uint8Array(JSON.parse(String(await view.evaluate(`JSON.stringify(window.__downloadBytes)`))));
  const importedXlsx = await new RuntimeWorkbookXlsxAdapter({formulaFunctionPacks: FORMULA_FUNCTION_PACKS}).import(xlsx);
  const xlsxSheet = importedXlsx.document.sheetOrder[0];
  expect(importedXlsx.document.results.cells[xlsxSheet].some(cell => cell.row === 11 && cell.col === 0 && cell.data.value?.kind === "number" && cell.data.value.value === 3)).toBe(true);
  await view.navigate(origin);
  await openPivotValueSettings(view, "sum");
  await wait(view, `document.querySelector('${select}')?.value === 'sum'`);
  await view.evaluate(`(() => {
    const files = new DataTransfer(); files.items.add(new File([new Uint8Array(${JSON.stringify([...xlsx])})], 'Release.xlsx'));
    const input = document.querySelector('[data-testid="workbook-open-file"]'); input.files = files.files;
    input.dispatchEvent(new Event('change', {bubbles: true}));
  })()`);
  await wait(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved' && !document.querySelector('[role="alert"]')`);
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
  await wait(view, `!!document.querySelector('[data-testid="workbook-pivot-item-menu-sum"]')`);
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState`)).toBe("saved");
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
    && document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`);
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
  await runMenuCommand(view, "duplicate-object");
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
  expect(await view.evaluate(`document.querySelector('[data-testid="status-bar"]').textContent.includes('Count nonblank: 3')`)).toBe(true);
  await view.evaluate(`document.querySelector('[data-testid="status-primary-summary"]').click()`);
  await wait(view, `!!document.querySelector('[data-testid="status-calculation-picker"]')`);
  expect(await view.evaluate(`document.querySelectorAll('[data-testid="status-bar"] [role="menuitemradio"]').length`)).toBe(6);
  await Bun.write(resolve(artifacts, "workbook-status-bar-browser.png"), await view.screenshot({format: "png"}));
  await view.evaluate(`document.querySelector('[data-testid="status-bar"] [role="menuitemradio"][aria-label="Maximum: 20"]').click()`);
  await wait(view, `document.querySelector('[data-testid="status-primary-summary"]')?.textContent === 'Maximum: 20'`);
  expect(await view.evaluate(`JSON.parse(localStorage.getItem('msheet-status-bar-preferences')).primarySummary`)).toBe("maximum");
  await view.evaluate(`document.querySelector('[data-testid="status-bar"] button[aria-label="Zoom in"]').click()`);
  await wait(view, `document.querySelector('[data-testid="status-bar"] button[aria-label="Reset zoom to 100%"]')?.textContent === '110%'`);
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
  await view.evaluate(`(() => {const bold = document.querySelector('[data-testid="workbook-formatting-toolbar"] button[aria-label="${await pageShortcutTitle(view, "Bold", "format-bold")}"]'); bold.focus();
    bold.dispatchEvent(new KeyboardEvent('keydown', {key:'ArrowRight', bubbles:true}));})()`);
  expect(await view.evaluate(`document.activeElement.getAttribute('aria-label')`)).toBe(await pageShortcutTitle(view, "Italic", "format-italic"));
  await revealToolbarControl(view, 'select[aria-label="Font family"]');
  expect(await view.evaluate(`(() => {const select = document.querySelector('select[aria-label="Font family"]'); select.focus();
    const allowed = select.dispatchEvent(new KeyboardEvent('keydown', {key:'Home', bubbles:true, cancelable:true}));
    return allowed && document.activeElement === select;})()`)).toBe(true);
}, 35_000);

const headerTriggers = `document.querySelectorAll('[data-testid="app-menu-bar"] > div > button')`;
const titleRowFits = `(() => {
  const row = document.querySelector('[data-identity-line]'), rect = row.getBoundingClientRect(), triggers = Array.from(${headerTriggers});
  return triggers.length > 0 && document.documentElement.scrollWidth <= innerWidth && row.scrollWidth <= row.clientWidth
    && triggers.every(button => {const box = button.getBoundingClientRect(); return box.width > 0 && box.left >= rect.left && box.right <= rect.right;});
})()`;
const menuFits = (id: string) => `(() => {
  const menu = document.getElementById(${JSON.stringify(id)}); if (!menu) return false;
  const box = menu.getBoundingClientRect();
  return box.width > 0 && box.left >= 0 && box.right <= innerWidth && box.top >= 0 && box.bottom <= innerHeight;
})()`;

for (const width of [360, 640]) test(`compiled ${width}px toolbars expose collapsed groups in the overflow and keep file failures visible`, async () => {
  await using view = new Bun.WebView({width, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  await wait(view, `Array.from(document.querySelectorAll('[role="toolbar"]')).every(toolbar => toolbar.dataset.layoutMode !== 'full')`);
  expect(await view.evaluate(`Array.from(document.querySelectorAll('[role="toolbar"]')).every(toolbar => toolbar.getBoundingClientRect().height < 65)`)).toBe(true);
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-command-toolbar"] button[aria-label="Align left"]').getClientRects().length`)).toBe(0);
  await Bun.write(resolve(artifacts, `workbook-compact-toolbars-${width}-browser.png`), await view.screenshot({format: "png"}));
  await view.evaluate(`document.querySelector('[data-testid="workbook-command-toolbar"] button[aria-label="More tools"]').click()`);
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-command-toolbar"] button[aria-label="Align left"]').getClientRects().length > 0`)).toBe(true);
  await view.evaluate(`document.querySelector('[data-testid="workbook-command-toolbar"] button[aria-label="More tools"]').click()`);
  await wait(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`);
  expect(await view.evaluate(titleRowFits)).toBe(true);
  const more = '[data-testid="app-menu-more"]';
  const data = '[aria-controls="app-menu-data"]';
  if (width === 360) {
    expect(await view.evaluate(`!!document.querySelector('${more}') && !document.querySelector('${data}')`)).toBe(true);
    await view.click(more);
    expect(await view.evaluate(menuFits("app-menu-more"))).toBe(true);
    expect(await readMenuCommand(view, "data-validation")).toEqual({enabled: true, checked: null});
    await runMenuCommand(view, "data-validation");
    const panel = '[role="complementary"][aria-label="Data validation"]';
    await wait(view, `!!document.querySelector('${panel}')`);
    await view.click(`${panel} button[aria-label="Close inspector"]`);
    await wait(view, `!document.querySelector('${panel}')`);
  } else {
    expect(await view.evaluate(`Array.from(${headerTriggers}, button => button.textContent)`))
      .toEqual(["File", "Edit", "View", "Insert", "Format", "Data"]);
    expect(await view.evaluate(`document.querySelector('${more}') === null`)).toBe(true);
    await view.click(data);
    expect(await view.evaluate(menuFits("app-menu-data"))).toBe(true);
    await view.click(data);
    // Choose a width eight pixels below the full-text row, from its measured intrinsic content and padding.
    const shrinkWidth = Number(await view.evaluate(`(() => {
      const row = document.querySelector('[data-identity-line]'), spacer = row.querySelector('[data-identity-spacer]');
      const name = row.querySelector('[data-testid="workbook-name"]'), save = row.querySelector('[data-testid="workbook-save-state"]');
      return Math.floor(innerWidth - spacer.getBoundingClientRect().width
        + name.scrollWidth - name.clientWidth + save.scrollWidth - save.clientWidth) - 8;
    })()`));
    await view.resize(shrinkWidth, 900);
    await wait(view, `innerWidth === ${shrinkWidth}`);
    expect(await view.evaluate(`['workbook-save-state', 'workbook-name'].map(id => {
      const text = document.querySelector('[data-testid="' + id + '"]'); return text.scrollWidth > text.clientWidth;
    })`)).toEqual([true, false]);
    expect(await view.evaluate(titleRowFits)).toBe(true);
  }
  await view.evaluate(`(() => {const input = document.querySelector('[data-testid="workbook-open-file"]');
    const data = new DataTransfer(); data.items.add(new File(['invalid-json'], 'broken.msheet', {type:'application/json'}));
    input.files = data.files; input.dispatchEvent(new Event('change', {bubbles:true}));})()`);
  await wait(view, `!!document.querySelector('[role="alert"]')`);
  expect(await view.evaluate(`Array.from(document.querySelectorAll('[role="alert"]')).some(alert => alert.getClientRects().length > 0 && !alert.closest('[hidden]'))`)).toBe(true);
}, 35_000);

test("compiled title row fits six English and French categories at 800px and 1024px", async () => {
  await using view = new Bun.WebView({width: 800, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin);
  for (const [language, labels] of [
    ["en", ["File", "Edit", "View", "Insert", "Format", "Data"]],
    ["fr", ["Fichier", "Édition", "Affichage", "Insertion", "Format", "Données"]],
  ] as const) {
    await view.evaluate(`localStorage.setItem('msheet-ui-settings', JSON.stringify({displayLanguage: '${language}'}))`);
    await view.navigate(origin);
    await wait(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`);
    for (const width of [800, 1024]) {
      await view.resize(width, 900);
      await wait(view, `innerWidth === ${width}`);
      expect(await view.evaluate(`Array.from(${headerTriggers}, button => button.textContent)`)).toEqual(labels);
      expect(await view.evaluate(titleRowFits)).toBe(true);
    }
  }
}, 35_000);

test("compiled File menu scrolls to its last command in an 800×360 viewport", async () => {
  await using view = new Bun.WebView({width: 800, height: 360, dataStore: "ephemeral"});
  await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  await view.click('button[aria-controls="app-menu-file"]');
  const settings = '#app-menu-file [data-command-id="settings"]';
  await wait(view, `!!document.querySelector('${settings}')`);
  expect(await view.evaluate(menuFits("app-menu-file"))).toBe(true);
  expect(await view.evaluate(`(() => {const menu = document.getElementById('app-menu-file');
    return menu.scrollHeight > menu.clientHeight;})()`)).toBe(true);
  await view.evaluate(`(() => {const first = document.querySelector('#app-menu-file [data-command-id="file-new-workbook"]');
    first.focus(); first.dispatchEvent(new KeyboardEvent('keydown', {key: 'End', bubbles: true, cancelable: true}));})()`);
  const endState = await view.evaluate(`(() => {const item = document.querySelector('${settings}'), menu = item.closest('[role="menu"]');
    return [document.activeElement?.dataset.commandId, menu.scrollTop > 0,
      item.getBoundingClientRect().bottom <= menu.getBoundingClientRect().bottom];})()`);
  expect(endState).toEqual(["settings", true, true]);
  await view.click(settings);
  await wait(view, `!!document.querySelector('[role="dialog"]') && !document.getElementById('app-menu-file')`);
}, 30_000);

test("compiled More > Data > Group runs Group rows through the menu helper", async () => {
  await using view = new Bun.WebView({width: 360, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  expect(await view.evaluate(`!!document.querySelector('[data-testid="app-menu-more"]') && !document.querySelector('[aria-controls="app-menu-data"]')`)).toBe(true);
  await view.evaluate(`(() => {const input = document.querySelector('[data-testid="active-cell-label"]'); input.focus();
    Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, 'A2');
    input.dispatchEvent(new Event('input', {bubbles: true})); input.dispatchEvent(new KeyboardEvent('keydown', {key: 'Enter', bubbles: true, cancelable: true}));})()`);
  await runMenuCommand(view, "group-rows");
  await wait(view, `!document.querySelector('#app-menu-more')
    && document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`);
  const saved = await readSavedBytes(view);
  expect(saved).not.toBeNull();
  const {document} = await new RuntimeMsheetFormatAdapter({}).import(saved!);
  expect(document.sheets["sheet-1"].rowGroups).toEqual([{id: "outline-1", start: 1, end: 1, collapsed: false}]);
}, 30_000);

async function renameWorkbookHeader(view: Bun.WebView, name: string) {
  await view.click('[data-testid="workbook-name"]');
  await view.evaluate(`(() => {const input = document.querySelector('[data-testid="workbook-name-input"]');
    Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, ${JSON.stringify(name)});
    input.dispatchEvent(new Event('input', {bubbles:true}));})()`);
  await view.evaluate(`document.querySelector('[data-testid="workbook-name-input"]').dispatchEvent(new KeyboardEvent('keydown', {key:'Enter', bubbles:true, cancelable:true}))`);
  await wait(view, `document.querySelector('[data-testid="workbook-name"]')?.textContent === ${JSON.stringify(name)}`);
}

test("compiled workbook name ellipsizes after the save floor with every category still visible", async () => {
  await using view = new Bun.WebView({width: 800, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin);
  await wait(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`);
  const name = '[data-testid="workbook-name"]', save = '[data-testid="workbook-save-state"]';
  await renameWorkbookHeader(view, "Quarterly operating forecast");
  await wait(view, `document.querySelector('${save}')?.dataset.saveState === 'saved'`);
  const widths = `['${name}', '${save}'].map(selector => document.querySelector(selector).clientWidth)`;
  const before = await view.evaluate(widths) as number[];
  expect(before).toHaveLength(2);
  expect(before[1]).toBeGreaterThan(80);
  await view.resize(600, 900);
  await wait(view, `innerWidth === 600 && document.querySelector('${name}').clientWidth < ${before[0]}`);
  expect(await view.evaluate(`Array.from(${headerTriggers}, button => button.textContent)`))
    .toEqual(["File", "Edit", "View", "Insert", "Format", "Data"]);
  expect(await view.evaluate(`(() => {const name = document.querySelector('${name}'), save = document.querySelector('${save}');
    return [save.clientWidth, save.scrollWidth > save.clientWidth, name.scrollWidth > name.clientWidth, getComputedStyle(name).textOverflow];})()`))
    .toEqual([80, true, true, "ellipsis"]);
  expect(await view.evaluate(titleRowFits)).toBe(true);
}, 30_000);

test("compiled workbook header persists renames, follows undo and names downloaded copies", async () => {
  await using view = new Bun.WebView({width: 360, height: 760, dataStore: "ephemeral"});
  await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-name"]')`);
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-name"]').textContent`)).toBe("Untitled spreadsheet");
  const waitForSave = () => wait(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`);
  await renameWorkbookHeader(view, "Q3 Planning");
  await waitForSave();
  expect(await view.evaluate(`(${readActiveLibraryRecord}).then(record => record.entry.name)`)).toBe("Q3 Planning");
  await clickToolbarControl(view, '[data-testid="workbook-command-toolbar"] button[aria-label="Undo"]');
  await wait(view, `document.querySelector('[data-testid="workbook-name"]')?.textContent === 'Untitled spreadsheet'`);
  await waitForSave();
  expect(await view.evaluate(`(${readActiveLibraryRecord}).then(record => record.entry.name)`)).toBeNull();
  await renameWorkbookHeader(view, "Annual Budget");
  await waitForSave();
  const saved = await readSavedBytes(view); expect(saved).not.toBeNull();
  const adapter = new RuntimeMsheetFormatAdapter({formulaFunctionPacks: FORMULA_FUNCTION_PACKS});
  expect((await adapter.import(saved!)).document.settings.workbookName).toBe("Annual Budget");
  await view.navigate(origin);
  await wait(view, `document.querySelector('[data-testid="workbook-name"]')?.textContent === 'Annual Budget'`);
  await view.evaluate(`HTMLAnchorElement.prototype.click = function() {if (this.download) window.__identityDownload = this.download;}`);
  await view.evaluate(`Array.from(document.querySelectorAll('[role="menubar"] > div > button')).find(button => button.textContent === 'File').click()`);
  await view.click('[data-command-id="file-save-as"]');
  await wait(view, `!!document.querySelector('[data-testid="workbook-save-as-download"]')`);
  await view.click('[data-testid="workbook-save-as-download"]');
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
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-sheet-feedback"]').textContent.includes('Renamed sheet to Data')`)).toBe(true);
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
  await wait(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`);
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
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-sheet-feedback"]').textContent.includes('Sheet added')`)).toBe(true);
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


for (const [name, width, exercise] of cleanupScenarios) test(`compiled data cleanup: ${name}`, async () => {
  await using view = new Bun.WebView({width, height: 900, dataStore: "ephemeral"});
  await exercise(view, origin);
}, 25_000);



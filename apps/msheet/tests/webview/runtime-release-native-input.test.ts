import {afterAll, beforeAll, expect, test} from "bun:test";
import {mkdir, mkdtemp, readdir, rm} from "node:fs/promises";
import {tmpdir} from "node:os";
import {join} from "node:path";
import {loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {startCompiledWorkbookServer} from "./compiled-workbook-server";
import {nativeWorkbookBrowser} from "./native-browser";
import {exerciseDelimitedTextImport} from "./workbook-delimited-import-behavior";
import {saveAsWithDefaults} from "./workbook-test-controls";

let server: Awaited<ReturnType<typeof startCompiledWorkbookServer>>;
beforeAll(async () => {
  await mkdir(new URL('../../../../.tmp', import.meta.url), {recursive: true});
  server = await startCompiledWorkbookServer();
});
afterAll(() => server?.server.stop(true));
const chrome = {type: "chrome" as const, url: false as const};

test("compiled native CSV preview, text choices, history and file round trips", async () => {
  await using view = new Bun.WebView({width: 1280, height: 900, backend: chrome, dataStore: "ephemeral"});
  await exerciseDelimitedTextImport(view, server.origin);
}, 30_000);

test("compiled native keyboard editing, formula calculation, cancel, undo/redo and reload", async () => {
  await using view = new Bun.WebView({width: 1280, height: 800, backend: chrome, dataStore: "ephemeral"});
  const ui = await nativeWorkbookBrowser(view, server.origin);
  await view.evaluate(`(() => {window.__nativeKeys = []; document.addEventListener('keydown', event =>
    window.__nativeKeys.push({key: event.key, trusted: event.isTrusted}), true);})()`);
  await ui.editCell(0, 0); await view.type("12"); await view.press("Tab");
  await ui.wait(`document.querySelector('[data-testid="active-cell-label"]')?.value`, "B1");
  await view.press("=");
  await ui.wait(`document.activeElement?.getAttribute('aria-label')`, "Cell editor");
  await view.type("A1*2"); await view.press("Enter"); await ui.saved();
  const after = await ui.document();
  const loaded = loadWorkbookRuntime(after, {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    expect(loaded.runtime.snapshot().cell(after.sheetOrder[0]!, {row: 0, col: 0})?.value).toEqual({kind: "number", value: 12});
    expect(loaded.runtime.snapshot().cell(after.sheetOrder[0]!, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 24});
  } finally {loaded.runtime.dispose();}
  await ui.goTo("A2"); await view.press("x");
  await ui.wait(`document.activeElement?.getAttribute('aria-label')`, "Cell editor");
  await view.type("cancelled"); await view.press("Escape");
  expect(await ui.document()).toEqual(after);
  await view.press("z", {modifiers: ["Meta"]}); await ui.saved();
  expect((await ui.document()).sheets[after.sheetOrder[0]!].cells).toHaveLength(1);
  await view.press("z", {modifiers: ["Meta", "Shift"]});
  expect(await ui.document()).toEqual(after);
  expect(await view.evaluate(`window.__nativeKeys.length > 0 && window.__nativeKeys.every(event => event.trusted)`)).toBe(true);
  await view.reload(); await ui.goTo("B1"); await ui.value("=A1*2");
  expect(await ui.document()).toEqual(after);
}, 30_000);

for (const editor of ["cell", "formula bar"] as const) test(`compiled CDP IME in the ${editor} stays a draft and commits once with saved history`, async () => {
  await using view = new Bun.WebView({width: 1280, height: 800, backend: chrome, dataStore: "ephemeral"});
  const ui = await nativeWorkbookBrowser(view, server.origin), before = await ui.document();
  await view.evaluate(`(() => {window.__compositionEvents = []; for (const type of ['compositionstart', 'compositionupdate', 'compositionend', 'input'])
    document.addEventListener(type, event => window.__compositionEvents.push({type, trusted: event.isTrusted}), true);})()`);
  const selector = editor === "cell" ? 'textarea[aria-label="Cell editor"]' : ui.formula;
  if (editor === "cell") await ui.editCell(0, 0);
  else {await view.click(ui.formula); await ui.wait(`document.querySelector('[data-testid="active-cell-label"]').disabled`);}
  await view.cdp("Input.imeSetComposition", {text: "漢", selectionStart: 1, selectionEnd: 1});
  await ui.wait(`document.querySelector('${selector}')?.value`, "漢");
  await view.cdp("Input.dispatchKeyEvent", {type: "keyDown", key: "Enter", code: "Enter", windowsVirtualKeyCode: 229});
  await view.cdp("Input.dispatchKeyEvent", {type: "keyUp", key: "Enter", code: "Enter", windowsVirtualKeyCode: 229});
  expect(await ui.document()).toEqual(before);
  await ui.wait(`document.activeElement === document.querySelector('${selector}')`);
  await view.cdp("Input.imeSetComposition", {text: "漢字", selectionStart: 2, selectionEnd: 2});
  await view.cdp("Input.insertText", {text: "漢字"});
  await ui.wait(`document.querySelector('${selector}')?.value`, "漢字");
  // The active editor's composition draft can precede the session update.
  // The other editor reflects that update before Enter can commit it.
  const otherEditor = editor === "cell" ? ui.formula : 'textarea[aria-label="Cell editor"]';
  await ui.wait(`document.querySelector('${otherEditor}')?.value`, "漢字");
  expect(await ui.document()).toEqual(before);
  await view.press("Enter"); await ui.goTo("A1"); await ui.value("漢字");
  const after = await ui.document();
  expect(await view.evaluate(`window.__compositionEvents[0]?.type === 'compositionstart'
    && window.__compositionEvents.filter(event => event.type === 'compositionend').length === 1
    && window.__compositionEvents.filter(event => event.type === 'compositionupdate').length >= 2`)).toBe(true);
  // Chrome's insertText ends composition with an untrusted compositionend.
  // Start/update/input still come from browser editing, never DOM dispatchEvent.
  expect(await view.evaluate(`window.__compositionEvents.filter(event => event.type !== 'compositionend').every(event => event.trusted)
    && window.__compositionEvents.some(event => event.type === 'input' && event.trusted)`)).toBe(true);
  await view.press("z", {modifiers: ["Meta"]}); expect(await ui.document()).toEqual(before);
  await view.press("z", {modifiers: ["Meta", "Shift"]}); expect(await ui.document()).toEqual(after);
  await view.reload(); await ui.goTo("A1"); await ui.value("漢字"); expect(await ui.document()).toEqual(after);
}, 30_000);

test("compiled touch selects and edits cells in compact layout through reload", async () => {
  await using view = new Bun.WebView({width: 390, height: 760, backend: chrome, dataStore: "ephemeral"});
  await view.navigate("about:blank");
  await view.cdp("Emulation.setDeviceMetricsOverride", {width: 390, height: 760, deviceScaleFactor: 1, mobile: true});
  const ui = await nativeWorkbookBrowser(view, server.origin);
  expect(await view.evaluate("innerWidth")).toBe(390);
  await view.cdp("Emulation.setTouchEmulationEnabled", {enabled: true, maxTouchPoints: 1});
  await view.evaluate(`(() => {window.__touchEvents = []; document.addEventListener('pointerdown', event =>
    window.__touchEvents.push({type: event.pointerType, trusted: event.isTrusted}), true);})()`);
  const tap = async (x: number, y: number) => {
    await view.cdp("Input.dispatchTouchEvent", {type: "touchStart", touchPoints: [{x, y, id: 1}]});
    await view.cdp("Input.dispatchTouchEvent", {type: "touchEnd", touchPoints: []});
  };
  const point = await ui.cellPoint(1, 1); await tap(point.x, point.y);
  await ui.wait(`document.querySelector('[data-testid="active-cell-label"]')?.value`, "B2");
  const formulaPoint = await view.evaluate(`(() => {const r = document.querySelector('${ui.formula}').getBoundingClientRect();
    return {x: r.left + r.width / 2, y: r.top + r.height / 2};})()`) as {x: number; y: number};
  await tap(formulaPoint.x, formulaPoint.y); await view.type("Touch entry"); await view.press("Enter");
  await ui.saved(); const after = await ui.document();
  expect(await view.evaluate(`window.__touchEvents.length >= 2 && window.__touchEvents.every(event => event.type === 'touch' && event.trusted)`)).toBe(true);
  await ui.goTo("B2"); await ui.value("Touch entry");
  expect(after.sheets[after.sheetOrder[0]!].cells).toHaveLength(1);
  expect(await view.evaluate(`document.documentElement.scrollWidth <= innerWidth`)).toBe(true);
  await Bun.write(new URL('../../../../.tmp/e2e-native-touch.png', import.meta.url), await view.screenshot({format: "png"}));
  await view.reload(); await ui.goTo("B2"); await ui.value("Touch entry"); expect(await ui.document()).toEqual(after);
}, 30_000);

test("compiled browser downloads a native file to disk and reopens it through the file input", async () => {
  const directory = await mkdtemp(join(tmpdir(), "msheet-e2e-download-"));
  try {
    await using view = new Bun.WebView({width: 1280, height: 800, backend: chrome, dataStore: "ephemeral"});
    const ui = await nativeWorkbookBrowser(view, server.origin);
    await view.cdp("Browser.setDownloadBehavior", {behavior: "allow", downloadPath: directory});
    await ui.editCell(0, 0); await view.type("Downloaded workbook"); await view.press("Enter");
    const before = await ui.document();
    await saveAsWithDefaults(view);
    const deadline = Date.now() + 8000;
    let files: string[] = [];
    do {files = (await readdir(directory)).filter(file => file.endsWith(".msheet")); if (files.length) break; await Bun.sleep(50);} while (Date.now() < deadline);
    expect(files).toEqual(["Untitled spreadsheet.msheet"]);
    const filePath = join(directory, files[0]!);
    const imported = await new RuntimeMsheetFormatAdapter({formulaFunctionPacks: FORMULA_FUNCTION_PACKS}).import(new Uint8Array(await Bun.file(filePath).arrayBuffer()));
    expect(imported.document).toEqual(before);
    const previousId = await view.evaluate(`document.querySelector('[data-testid="workbook-workspace"]').dataset.workbookId`);
    await view.press("n", {modifiers: ["Meta"]});
    await ui.wait(`document.querySelector('[data-testid="workbook-workspace"]').dataset.workbookId !== ${JSON.stringify(previousId)}`);
    await ui.value(""); await ui.saved();
    const {root} = await view.cdp("DOM.getDocument");
    const {nodeId} = await view.cdp("DOM.querySelector", {nodeId: root.nodeId, selector: '[data-testid="workbook-open-file"]'});
    await view.cdp("DOM.setFileInputFiles", {nodeId, files: [filePath]});
    await ui.goTo("A1"); await ui.value("Downloaded workbook");
    const reopened = await ui.document();
    // The filename becomes workbook identity on open; authored cells stay exact.
    expect(reopened.sheets).toEqual(before.sheets);
    await view.reload(); await ui.goTo("A1"); await ui.value("Downloaded workbook"); expect(await ui.document()).toEqual(reopened);
  } finally {await rm(directory, {recursive: true, force: true});}
}, 30_000);

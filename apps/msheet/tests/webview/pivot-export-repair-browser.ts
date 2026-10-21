import {expect} from "bun:test";
import {mkdir, readdir} from "node:fs/promises";
import {resolve} from "node:path";
import {nativeWorkbookBrowser} from "./native-browser";

export const repairOutput = resolve(import.meta.dir, "../../../../.tmp/pivot-xlsx-repair");

/** Production UI input only; evaluate observes DOM and persisted documents. */
export async function pivotExportBrowser(view: Bun.WebView, origin: string) {
  const ui = await nativeWorkbookBrowser(view, origin);
  const input = async (selector: string, text: string) => {
    await view.click(selector);
    await view.cdp("Input.dispatchKeyEvent", {type: "keyDown", key: "a", code: "KeyA", modifiers: 4, commands: ["SelectAll"]});
    await view.cdp("Input.dispatchKeyEvent", {type: "keyUp", key: "a", code: "KeyA", modifiers: 4});
    await view.type(text);
  };
  const button = async (label: string, root = "body") => {
    const expression = `(() => {const e=[...document.querySelector(${JSON.stringify(root)}).querySelectorAll('button')].find(e=>(e.textContent.trim()===${JSON.stringify(label)}||e.getAttribute('aria-label')===${JSON.stringify(label)})&&!e.disabled);if(!e)return null;const r=e.getBoundingClientRect();return {x:r.left+r.width/2,y:r.top+r.height/2};})()`;
    await ui.wait(`!!(${expression})`);
    const point = await view.evaluate(expression);
    await view.click(point.x, point.y);
  };
  const command = async (id: string, query: string) => {
    await view.click('[data-testid="workbook-command-toolbar"] button[aria-label^="Search commands"]');
    await input('[data-testid="command-finder-input"]', query);
    await ui.wait(`!!document.querySelector('[role="option"][data-command-id="${id}"]:not(:disabled)')`);
    const index = await view.evaluate(`Array.from(document.querySelectorAll('[role="option"]')).findIndex(e=>e.getAttribute('data-command-id')===${JSON.stringify(id)})`);
    expect(index).toBeGreaterThanOrEqual(0);
    for (let i = 0; i < index; i++) await view.press("ArrowDown");
    await ui.wait(`document.querySelector('[role="option"][aria-selected="true"]')?.getAttribute('data-command-id')`, id);
    await view.press("Enter");
    await ui.wait(`!document.querySelector('[data-testid="command-finder-layer"]')`);
  };
  const open = async (path: string) => {
    expect(await Bun.file(path).exists()).toBe(true);
    const before = await view.evaluate(`document.querySelector('[data-testid="workbook-workspace"]')?.dataset.workbookId`);
    const {root} = await view.cdp("DOM.getDocument");
    const {nodeId} = await view.cdp("DOM.querySelector", {nodeId: root.nodeId, selector: '[data-testid="workbook-open-file"]'});
    await view.cdp("DOM.setFileInputFiles", {nodeId, files: [resolve(path)]});
    await ui.wait(`document.querySelector('[data-testid="workbook-workspace"]')?.dataset.workbookId!==${JSON.stringify(before)}`);
    await ui.saved();
  };
  const download = async (name: string, native = false) => {
    const directory = resolve(repairOutput, "downloads", crypto.randomUUID());
    await mkdir(directory, {recursive: true});
    await view.cdp("Browser.setDownloadBehavior", {behavior: "allow", downloadPath: directory});
    await command(native ? "file-save-copy" : "file-download-xlsx", native ? "Save copy" : "XLSX");
    const extension = native ? ".msheet" : ".xlsx";
    let files: string[] = [];
    const deadline = Date.now() + 15000;
    do {files = (await readdir(directory)).filter(f => f.endsWith(extension)); if (files.length) break; await Bun.sleep(50);} while (Date.now() < deadline);
    expect(files).toHaveLength(1);
    const path = resolve(repairOutput, name + extension);
    await Bun.write(path, Bun.file(resolve(directory, files[0]!)));
    return path;
  };
  const edit = async (ref: string, text: string) => {await ui.goTo(ref); await input(ui.formula, text); await view.press("Enter"); await ui.saved();};
  // Focus the native select using real keyboard navigation. Type-ahead chooses
  // its existing option; no authored DOM values or synthetic change events.
  const select = async (selector: string, label: string) => {
    await ui.wait(`!!document.querySelector(${JSON.stringify(selector)}) && !document.querySelector(${JSON.stringify(selector)}).disabled`);
    const previous = await view.evaluate(`(() => {const target=document.querySelector(${JSON.stringify(selector)});const e=[...document.querySelectorAll('input:not([type="checkbox"]):not([type="radio"]),textarea')].filter(e=>e.offsetParent!==null && (e.compareDocumentPosition(target)&Node.DOCUMENT_POSITION_FOLLOWING)).at(-1);if(!e)throw Error('No prior input');const r=e.getBoundingClientRect();return {x:r.left+r.width/2,y:r.top+r.height/2};})()`);
    await view.click(previous.x,previous.y);
    const focused = `document.activeElement===document.querySelector(${JSON.stringify(selector)})`;
    for (let i = 0; i < 100 && !await view.evaluate(focused); i++) await view.press("Tab");
    await ui.wait(focused);
    const option = await view.evaluate(`(() => {const e=document.querySelector(${JSON.stringify(selector)});return [...e.options].find(o=>o.textContent.trim()===${JSON.stringify(label)}&&!o.disabled)?.value;})()`);
    expect(typeof option).toBe("string");
    for (const character of label) await view.cdp("Input.dispatchKeyEvent", {type: "char", key: character, text: character, unmodifiedText: character});
    await ui.saved();
  };
  const tab = async (id: string) => {await view.click(`[role="tab"][data-sheet-id="${id}"]`);};
  return {...ui, input, button, command, open, download, edit, select, tab};
}

export function pivotState(doc: Awaited<ReturnType<Awaited<ReturnType<typeof pivotExportBrowser>>["document"]>>) {
  const reports = Object.values(doc.pivotTables);
  expect(reports).toHaveLength(1);
  const report = reports[0]!;
  const result = doc.results.pivots[report.id]!.result;
  expect(report.definition.columnFieldIds).toEqual([]);
  expect(report.definition.measures).toHaveLength(1);
  expect(report.definition.measures[0]!.summarizeBy).toBe("sum");
  const totals = result.cells.filter(c => c.coordinates.row.length === 0 && c.coordinates.column.length === 0);
  expect(totals).toHaveLength(1);
  return {report, total: totals[0]!.value, result};
}

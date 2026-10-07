import {expect} from "bun:test";
import {loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";

export async function openWorkbookBrowser(view: Bun.WebView, origin: string) {
  const wait = async (expression: string, expected = "true") => {
    const deadline = Date.now() + 6000; let actual = "";
    do {actual = String(await view.evaluate(expression) ?? ""); if (actual === expected) return; await Bun.sleep(50);} while (Date.now() < deadline);
    expect(actual).toBe(expected);
  };
  const formula = 'textarea[aria-label="Formula bar"]', grid = '[data-testid="workbook-grid"]';
  const value = (input: string) => wait(`document.querySelector('${formula}')?.value`, input);
  const saved = () => wait(`['Saved locally', 'Enregistré localement'].includes(document.querySelector('[role="status"]')?.textContent)`);
  const key = async (key: string) => {await view.evaluate(`document.activeElement.dispatchEvent(new KeyboardEvent('keydown', {key: ${JSON.stringify(key)}, bubbles: true, cancelable: true}))`);};
  const goTo = async (reference: string) => {
    await view.evaluate(`(() => {const input = document.querySelector('[data-testid="active-cell-label"]'); input.focus();
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, ${JSON.stringify(reference)});
      input.dispatchEvent(new Event('input', {bubbles: true})); input.dispatchEvent(new KeyboardEvent('keydown', {key: 'Enter', bubbles: true, cancelable: true}));})()`);
    await wait(`document.querySelector('[data-testid="active-cell-label"]')?.value`, reference);
  };
  const paste = async (text: string) => {await view.evaluate(`(() => {const grid = document.querySelector('${grid}'); grid.focus();
    const data = new DataTransfer(); data.setData('text/plain', ${JSON.stringify(text)});
    grid.dispatchEvent(new ClipboardEvent('paste', {clipboardData: data, bubbles: true, cancelable: true}));})()`); await saved();};
  const settings = async (values: Record<string, string>) => {
    if (await view.evaluate(`document.querySelector('[data-testid="workbook-formatting-toolbar"]').dataset.layoutMode !== 'full' && document.querySelector('[data-testid="workbook-command-toolbar-more"]').getAttribute('aria-expanded') !== 'true'`)) await view.click('[data-testid="workbook-command-toolbar-more"]');
    await view.click('button[aria-label="Settings"]');
    await wait(`!!document.querySelector('[role="dialog"][aria-label="Global settings"]')`);
    for (const [label, value] of Object.entries(values)) {
      await view.evaluate(`(() => {const dialog = document.querySelector('[role="dialog"]');
        const label = Array.from(dialog.querySelectorAll('label')).find(label => label.textContent.includes(${JSON.stringify(label)}));
        const input = label?.querySelector('select, input'); if (!input) throw Error('Missing setting ' + ${JSON.stringify(label)});
        if (input instanceof HTMLSelectElement) {input.value = ${JSON.stringify(value)}; input.dispatchEvent(new Event('change', {bubbles: true}));}
        else {Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, ${JSON.stringify(value)}); input.dispatchEvent(new Event('input', {bubbles: true}));}})()`);
    }
    await view.evaluate(`Array.from(document.querySelector('[role="dialog"]').querySelectorAll('button')).find(button => ['Apply', 'Appliquer'].includes(button.textContent.trim())).click()`);
    await wait(`!document.querySelector('[role="dialog"]')`);
    await view.evaluate(`(() => {const more = document.querySelector('[data-testid="workbook-command-toolbar-more"]'); if (more.getAttribute('aria-expanded') === 'true') more.click();})()`);
  };
  const document = async () => {
    await saved();
    const raw = await view.evaluate(`new Promise((resolve, reject) => {const open = indexedDB.open('msheet-persistence', 1);
      open.onerror = () => reject(open.error); open.onsuccess = () => {const db = open.result, tx = db.transaction('workbooks', 'readonly');
        const request = tx.objectStore('workbooks').get('workbook-runtime-v2-autosave'); request.onsuccess = () => resolve(request.result ?? null);
        request.onerror = () => reject(request.error); tx.oncomplete = () => db.close();};})`);
    expect(typeof raw).toBe("string");
    return (await new RuntimeMsheetFormatAdapter({formulaFunctionPacks: FORMULA_FUNCTION_PACKS}).import(new TextEncoder().encode(String(raw)))).document;
  };
  const cell = async (row: number, col: number) => {
    const doc = await document(), loaded = loadWorkbookRuntime(doc, {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    try {return loaded.runtime.snapshot().cell(doc.sheetOrder[0]!, {row, col});} finally {loaded.runtime.dispose();}
  };
  await view.navigate(origin); await wait(`!!document.querySelector('${grid}') && !!document.querySelector('${formula}')`);
  return {wait, formula, grid, value, saved, key, goTo, paste, settings, document, cell};
}

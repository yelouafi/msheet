import {expect} from "bun:test";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";

/** Browser controls and native saves are the oracle for both development and release hosts. */
async function setup(view: Bun.WebView, origin: string, input: string) {
  const wait = async (expression: string, expected = "true") => {
    const deadline = Date.now() + 5000;
    let actual = "";
    do {actual = String(await view.evaluate(expression) ?? ""); if (actual === expected) return; await Bun.sleep(50);} while (Date.now() < deadline);
    expect(actual).toBe(expected);
  };
  const grid = '[data-testid="workbook-grid"]';
  const canvas = '[data-testid="grid-viewport-canvas"]';
  const formula = 'textarea[aria-label="Formula bar"]';
  const layout = async () => {
    await wait(`(() => {const root = document.querySelector('${grid}'), canvas = document.querySelector('${canvas}');
      return !!root && !!canvas && root.getBoundingClientRect().height > 0 && canvas.width > 0 && canvas.height > 0;})()`);
    await view.evaluate(`new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))`);
  };
  const focus = () => wait(`document.activeElement?.getAttribute('data-testid')`, "workbook-grid");
  const active = (cell: string) => wait(`document.querySelector('[data-testid="active-cell-label"]')?.value`, cell);
  const saved = () => wait(`document.querySelector('[role="status"]')?.textContent`, "Saved locally");
  const document = async () => {
    await saved();
    const raw = await view.evaluate(`new Promise((resolve, reject) => {
      const open = indexedDB.open('msheet-persistence', 1); open.onerror = () => reject(open.error);
      open.onsuccess = () => {const db = open.result, tx = db.transaction('workbooks', 'readonly');
        const request = tx.objectStore('workbooks').get('workbook-runtime-v2-autosave');
        request.onsuccess = () => resolve(request.result ?? null); request.onerror = () => reject(request.error);
        tx.oncomplete = () => db.close();};})`);
    expect(typeof raw).toBe("string");
    return (await new RuntimeMsheetFormatAdapter({formulaFunctionPacks: FORMULA_FUNCTION_PACKS}).import(new TextEncoder().encode(String(raw)))).document;
  };
  const open = async () => {
    await view.click('[data-testid="app-menu-bar"] button[aria-controls="app-menu-view"]');
    await wait(`!!document.querySelector('[data-menu-category="view"]')`);
    await view.click('[data-testid="app-menu-submenu-view-show"]');
    await wait(`!!document.querySelector('[data-testid="app-menu-submenu-view-show-menu"]')`);
  };
  const checked = (command: string, value: boolean) => wait(`document.querySelector('[data-command-id="${command}"]')?.getAttribute('aria-checked')`, String(value));
  const toggle = async (command: string) => {
    await view.click(`[data-command-id="${command}"]`);
    await wait(`!document.querySelector('[data-testid="app-menu-submenu-view-show-menu"]')`);
    await layout(); await focus();
  };
  const preference = (name: string, value: boolean) => wait(`String(JSON.parse(localStorage.getItem('msheet-ui-settings') ?? '{}').${name})`, String(value));
  const selectionText = async () => String(await view.evaluate(`(() => {
    const data = new DataTransfer(); document.querySelector('${grid}').dispatchEvent(new ClipboardEvent('copy', {clipboardData: data, bubbles: true, cancelable: true}));
    return data.getData('text/plain');})()`));
  await view.navigate(origin);
  await wait(`!!document.querySelector('${grid}') && !!document.querySelector('${formula}')`);
  await view.evaluate(`(() => {const grid = document.querySelector('${grid}'); grid.focus();
    const data = new DataTransfer(); data.setData('text/plain', ${JSON.stringify(input)});
    grid.dispatchEvent(new ClipboardEvent('paste', {clipboardData: data, bubbles: true, cancelable: true}));})()`);
  await wait(`document.querySelector('${formula}')?.value`, input);
  await active("A1"); await saved(); await layout();
  const before = await document();
  const loaded = loadWorkbookRuntime(before, {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    const cell = loaded.runtime.snapshot().cell(before.sheetOrder[0]!, {row: 0, col: 0});
    expect(cell?.input).toBe(input);
    if (input === "=1+2") expect(cell?.value).toEqual({kind: "number", value: 3});
  } finally {loaded.runtime.dispose();}
  return {wait, grid, canvas, formula, layout, focus, active, document, open, checked, toggle, preference, selectionText, before};
}

export async function exerciseShowFormulas(view: Bun.WebView, origin: string) {
  const ui = await setup(view, origin, "=1+2");
  const pixels = () => view.evaluate(`document.querySelector('${ui.canvas}').toDataURL()`);
  const values = await pixels();
  await ui.open(); await ui.checked("view-formulas", false); await ui.toggle("view-formulas");
  expect(await pixels()).not.toBe(values);
  await ui.preference("showFormulas", true); expect(await ui.document()).toEqual(ui.before);
  await ui.open(); await ui.checked("view-formulas", true); await ui.toggle("view-formulas");
  await ui.preference("showFormulas", false); expect(await ui.document()).toEqual(ui.before);
  await ui.open(); await ui.checked("view-formulas", false);
}

export async function exerciseWorksheetHeadings(view: Bun.WebView, origin: string) {
  const ui = await setup(view, origin, "heading-preserved");
  const clickB2 = async (headings: boolean) => {
    await view.evaluate(`(() => {const surface = document.querySelector('${ui.canvas}'), rect = surface.getBoundingClientRect();
      const init = {bubbles: true, cancelable: true, clientX: rect.left + ${headings ? 200 : 150}, clientY: rect.top + ${headings ? 60 : 36},
        button: 0, buttons: 1, pointerId: 1, pointerType: 'mouse', isPrimary: true};
      surface.dispatchEvent(new PointerEvent('pointerdown', init)); document.dispatchEvent(new PointerEvent('pointerup', {...init, buttons: 0}));})()`);
    await ui.active("B2"); await ui.focus();
    // Copying a single blank cell has no row/column separators.
    expect(await ui.selectionText()).toBe('""');
  };
  await clickB2(true);
  await ui.open(); await ui.checked("view-headings", true); await ui.toggle("view-headings");
  await ui.preference("showHeadings", false);
  await ui.open(); await ui.checked("view-headings", false); await clickB2(false);
  expect(await ui.document()).toEqual(ui.before);
  await ui.open(); await ui.toggle("view-headings"); await ui.preference("showHeadings", true);
  await ui.open(); await ui.checked("view-headings", true); await clickB2(true);
  expect(await ui.document()).toEqual(ui.before);
}

export async function exerciseFormulaBarVisibility(view: Bun.WebView, origin: string) {
  const ui = await setup(view, origin, "=1+2");
  const height = () => view.evaluate(`document.querySelector('${ui.grid}').getBoundingClientRect().height`);
  const originalHeight = Number(await height()), originalSelection = await ui.selectionText();
  expect(originalSelection).toBe("3");
  await ui.open(); await ui.checked("view-formula-bar", true); await ui.toggle("view-formula-bar");
  await ui.wait(`!document.querySelector('${ui.formula}')`);
  expect(Number(await height())).toBeGreaterThan(originalHeight + 20);
  expect(await ui.selectionText()).toBe(originalSelection);
  await ui.preference("showFormulaBar", false); expect(await ui.document()).toEqual(ui.before);
  await ui.open(); await ui.checked("view-formula-bar", false); await ui.toggle("view-formula-bar");
  await ui.wait(`document.querySelector('${ui.formula}')?.value`, "=1+2");
  expect(Number(await height())).toBe(originalHeight); await ui.active("A1");
  expect(await ui.selectionText()).toBe(originalSelection); await ui.preference("showFormulaBar", true);
  // Display toggles must add no undo entries: one undo removes the only edit.
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => (button.textContent === 'Undo' || button.getAttribute('aria-label') === 'Undo')).click()`);
  await ui.wait(`document.querySelector('${ui.formula}')?.value === '' && Array.from(document.querySelectorAll('button')).find(button => (button.textContent === 'Undo' || button.getAttribute('aria-label') === 'Undo'))?.disabled === true`);
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => (button.textContent === 'Redo' || button.getAttribute('aria-label') === 'Redo')).click()`);
  await ui.wait(`document.querySelector('${ui.formula}')?.value`, "=1+2");
  expect(await ui.document()).toEqual(ui.before);
  await view.click(ui.formula); await ui.wait(`document.activeElement?.getAttribute('aria-label')`, "Formula bar");
  await ui.open(); await ui.wait(`String(document.querySelector('[data-command-id="view-formula-bar"]')?.disabled)`, "true");
}

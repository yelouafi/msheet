import {expect} from "bun:test";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT} from "@msheet/core/spreadsheet-defaults";
import {openWorkbookBrowser} from "./workbook-browser";

type Browser = Awaited<ReturnType<typeof openWorkbookBrowser>>;
const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
const menu = '[data-testid="workbook-table-filter-menu"]', header = '[data-testid="workbook-table-filter-0"]';
async function fixture(view: Bun.WebView, origin: string, rows: string[][], top = 0, left = 0, filtered = true, setup: readonly WorkbookCommand[] = []) {
  const ui = await openWorkbookBrowser(view, origin), runtime = createWorkbookRuntime({...options, rows: 300, cols: 30}, error => {throw error;});
  let bytes: Uint8Array;
  try {
    expect((await runtime.execute({kind: "workbook.setSettings", settings: {workbookName: "Filter fixture"}})).status).toBe("committed");
    for (const command of setup) expect((await runtime.execute(command)).status).not.toBe("rejected");
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: rows.flatMap((row, r) => row.map((input, col) => ({row: top + r, col: left + col, input})))})).status).toBe("committed");
    if (filtered) expect((await runtime.execute({kind: "filter.set", target: {kind: "range", sheetId: "sheet-1"}, range: {start: {row: top, col: left}, end: {row: top + rows.length - 1, col: left + rows[0]!.length - 1}}, hasHeaders: true, criteria: {}})).status).toBe("committed");
    bytes = (await new RuntimeMsheetFormatAdapter(options).export(runtime.snapshot().document())).bytes;
  } finally {runtime.dispose();}
  await view.evaluate(`(() => {const data = new DataTransfer(); data.items.add(new File([new Uint8Array(${JSON.stringify([...bytes])})], 'Filters.msheet'));
    const input = document.querySelector('[data-testid="workbook-open-file"]'); input.files = data.files; input.dispatchEvent(new Event('change', {bubbles: true}));})()`);
  await ui.wait(`document.querySelector('[data-testid="workbook-name"]')?.textContent`, "Filter fixture");
  await ui.saved(); return ui;
}
async function state(ui: Browser) {
  const document = await ui.document(), loaded = loadWorkbookRuntime(document, options, error => {throw error;});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  try {return {document, filters: loaded.runtime.snapshot().sheet("sheet-1").filters, filteredRows: loaded.runtime.snapshot().sheet("sheet-1").filteredRows};}
  finally {loaded.runtime.dispose();}
}
async function open(view: Bun.WebView, ui: Browser, col = 0) {
  await view.click(`[data-testid="workbook-table-filter-${col}"]`); await ui.wait(`!!document.querySelector('${menu}')`);
}

export async function exerciseFilterKeyboard(view: Bun.WebView, origin: string) {
  const ui = await fixture(view, origin, [["Status"], ["Open"], ["Closed"], ["Pending"]]);
  const before = await ui.document(); await open(view, ui);
  await view.click('[data-testid="workbook-table-filter-auto-apply"]'); await view.click('[data-testid="workbook-table-filter-search"]');
  await ui.wait(`document.activeElement?.getAttribute('data-testid')`, "workbook-table-filter-search");
  await ui.key("ArrowDown"); await ui.wait(`document.activeElement?.getAttribute('data-testid')`, "workbook-table-filter-all");
  await ui.key("ArrowDown"); await ui.wait(`document.activeElement?.closest('[data-testid^="workbook-table-filter-value-"]')?.textContent?.includes('Closed') ?? false`);
  await ui.key("Enter"); await ui.wait(`document.activeElement instanceof HTMLInputElement && !document.activeElement.checked`);
  await ui.key("Home"); await ui.wait(`document.activeElement?.getAttribute('data-testid')`, "workbook-table-sort-asc");
  await ui.key("End"); await ui.wait(`document.activeElement?.getAttribute('data-testid')`, "workbook-table-filter-apply");
  await ui.key("Tab"); await ui.wait(`document.activeElement?.getAttribute('data-testid')`, "workbook-table-sort-asc");
  await view.evaluate(`document.activeElement.dispatchEvent(new KeyboardEvent('keydown', {key: 'Tab', shiftKey: true, bubbles: true, cancelable: true}))`);
  await ui.wait(`document.activeElement?.getAttribute('data-testid')`, "workbook-table-filter-apply");
  await ui.key("Escape"); await ui.wait(`!document.querySelector('${menu}') && document.activeElement?.getAttribute('data-testid') === 'workbook-table-filter-0'`);
  expect(await ui.document()).toEqual(before);
}

export async function exerciseFilterWheel(view: Bun.WebView, origin: string) {
  const ui = await fixture(view, origin, [["Product", "Amount"], ...Array.from({length: 80}, (_, index) => [`P${index}`, String(index + 1)])]);
  await open(view, ui, 1); await view.click('[data-testid="workbook-table-filter-auto-apply"]'); await ui.wait(`!!document.querySelector('[data-testid="workbook-table-filter-value-40"]')`);
  const list = `document.querySelector('[data-testid="workbook-table-filter-all"]').closest('label').parentElement`;
  await view.evaluate(`(() => {const menu = document.querySelector('${menu}'), list = ${list}, rect = list.getBoundingClientRect(), root = menu.getBoundingClientRect();
    menu.style.left = root.left + innerWidth / 2 - (rect.left + rect.width / 2) + 'px';
    menu.style.top = root.top + innerHeight / 2 - (rect.top + rect.height / 2) + 'px';
    window.__filterWheelTop = document.querySelector('[data-testid="workbook-table-filter-1"]').getBoundingClientRect().top;})()`);
  await ui.wait(`!!document.elementFromPoint(innerWidth / 2, innerHeight / 2)?.closest('${menu}')`);
  await view.click('[data-testid="workbook-table-filter-value-0"] label'); await view.scroll(0, 160);
  await ui.wait(`(${list}).scrollTop > 0 && Math.abs(document.querySelector('[data-testid="workbook-table-filter-1"]').getBoundingClientRect().top - window.__filterWheelTop) <= 1`);
  await view.evaluate(`(${list}).scrollTop = (${list}).scrollHeight`); await view.scroll(0, 160);
  await ui.wait(`Math.abs(document.querySelector('[data-testid="workbook-table-filter-1"]').getBoundingClientRect().top - window.__filterWheelTop) <= 1`);
  expect(await view.evaluate(`!!document.querySelector('${menu}')`)).toBe(true);
  await view.evaluate(`(() => {const grid = document.querySelector('${ui.grid}'), rect = grid.getBoundingClientRect();
    grid.dispatchEvent(new WheelEvent('wheel', {bubbles: true, cancelable: true, clientX: rect.left + 100, clientY: rect.top + 100, deltaY: 12}));})()`);
  await ui.wait(`!document.querySelector('${menu}')`);
}

export async function exerciseFilterScrollAlignment(view: Bun.WebView, origin: string) {
  const ui = await fixture(view, origin, [["Status", "Amount"], ["Open", "10"], ["Closed", "20"]], 20, 5);
  const x = 4 * DEFAULT_COL_WIDTH, y = 18 * DEFAULT_ROW_HEIGHT;
  await view.evaluate(`(() => {const grid = document.querySelector('${ui.grid}'), rect = grid.getBoundingClientRect();
    grid.dispatchEvent(new WheelEvent('wheel', {bubbles: true, cancelable: true, clientX: rect.left + 100, clientY: rect.top + 100, deltaX: ${x}, deltaY: ${y}}));})()`);
  await ui.wait(`(() => {const canvas = document.querySelector('[data-testid="grid-viewport-canvas"]'), button = document.querySelector('[data-testid="workbook-table-filter-5"]');
    if (!canvas || !button) return false; const rect = canvas.getBoundingClientRect(), b = button.getBoundingClientRect();
    return Math.abs(b.right - (rect.left + 50 + ${6 * DEFAULT_COL_WIDTH - x} - 1)) <= 1
      && Math.abs((b.top + b.bottom) / 2 - (rect.top + 24 + ${20.5 * DEFAULT_ROW_HEIGHT - y})) <= 1
      && b.left >= rect.left && b.top >= rect.top && b.right <= rect.right && b.bottom <= rect.bottom;})()`);
}

export async function exerciseFilterToolbarToggle(view: Bun.WebView, origin: string) {
  const ui = await fixture(view, origin, [["Status", "Amount"], ["Open", "10"], ["Closed", "20"], ["Open", "30"]], 0, 0, false);
  await ui.goTo("B3"); const before = await ui.document();
  const button = (label: string) => `Array.from(document.querySelectorAll('[data-testid="workbook-formatting-toolbar"] button')).find(button => (button.textContent.trim() === '${label}' || button.getAttribute('aria-label') === '${label}'))`;
  await view.evaluate(`(() => {const button = ${button("Create filter")}; if (!button) throw Error('Missing Create filter'); const toolbar = button.closest('[role="toolbar"]'); if (button.closest('[hidden]')) toolbar.querySelector('button[aria-label="More tools"]').click();})()`);
  await view.evaluate(`(${button("Create filter")}).click()`); await ui.wait(`!!document.querySelector('${header}') && !!document.querySelector('[data-testid="workbook-table-filter-1"]')`);
  const created = await state(ui); expect(Object.values(created.filters)).toHaveLength(1);
  expect(Object.values(created.filters)[0]?.range).toEqual({start: {row: 0, col: 0}, end: {row: 3, col: 1}});
  await view.evaluate(`(${button("Clear filter")}).click()`); await ui.wait(`!document.querySelector('${header}')`);
  expect((await state(ui)).filters).toEqual({});
  await view.evaluate(`document.querySelector('[data-testid="workbook-command-toolbar"] button[aria-label="Undo"]').click()`);
  await ui.wait(`!!document.querySelector('${header}')`); expect(await ui.document()).toEqual(created.document);
  await view.evaluate(`document.querySelector('[data-testid="workbook-command-toolbar"] button[aria-label="Undo"]').click()`);
  await ui.wait(`!document.querySelector('${header}')`); expect(await ui.document()).toEqual(before);
}

export const filterNavigationScenarios = [
  ["supports keyboard navigation inside the filter header menu", exerciseFilterKeyboard],
  ["keeps wheel scrolling inside the filter value checklist", exerciseFilterWheel],
  ["keeps filter header buttons aligned while virtual scrolling", exerciseFilterScrollAlignment],
  ["creates and clears a filter using the current region", exerciseFilterToolbarToggle],
] as const;


async function setControl(view: Bun.WebView, testId: string, value: string) {
  await view.evaluate(`(() => {const input = document.querySelector('[data-testid="${testId}"]');
    if (input instanceof HTMLSelectElement) {input.value = ${JSON.stringify(value)}; input.dispatchEvent(new Event('change', {bubbles: true}));}
    else {Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, ${JSON.stringify(value)}); input.dispatchEvent(new Event('input', {bubbles: true}));}})()`);
}
async function settled(ui: Browser) {await ui.wait(`document.querySelector('${menu}')?.getAttribute('aria-busy')`, "false"); await ui.saved();}
async function toggleValue(view: Bun.WebView, label: string) {
  await view.evaluate(`(() => {const option = Array.from(document.querySelectorAll('[data-testid^="workbook-table-filter-value-"]')).find(node => node.querySelector('label')?.textContent.trim() === ${JSON.stringify(label)});
    if (!option) throw Error('Missing filter option'); option.querySelector('input').click();})()`);
}

export async function exerciseFilterValues(view: Bun.WebView, origin: string) {
  const ui = await fixture(view, origin, [["Status", "Amount"], ["Open", "10"], ["Closed", "20"], ["Open", "30"]]);
  await open(view, ui); await view.click('[data-testid="workbook-table-sort-asc"]');
  await ui.wait(`!document.querySelector('${menu}')`); await ui.goTo("A2"); await ui.value("Closed");
  await open(view, ui);
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-table-sort-asc"]').getAttribute('aria-pressed')`)).toBe("true");
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-table-sort-desc"]').getAttribute('aria-pressed')`)).toBe("false");
  await view.click('[data-testid="workbook-table-filter-auto-apply"]');
  const before = await ui.document();
  await setControl(view, "workbook-table-filter-search", "clo");
  await ui.wait(`document.querySelectorAll('[data-testid^="workbook-table-filter-value-"]').length`, "1");
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-table-filter-value-0"] label').textContent.trim()`)).toBe("Closed");
  await setControl(view, "workbook-table-filter-search", "");
  await toggleValue(view, "Open"); expect(await ui.document()).toEqual(before);
  expect(await view.evaluate(`Array.from(document.querySelectorAll('[data-testid^="workbook-table-filter-value-"] input')).filter(input => input.checked).length`)).toBe(1);
  await view.click('[data-testid="workbook-table-filter-apply"]'); await ui.wait(`!document.querySelector('${menu}')`);
  expect((await state(ui)).filteredRows).toEqual({2: true, 3: true});
  await open(view, ui); expect(await view.evaluate(`document.querySelector('[data-testid="workbook-table-filter-auto-apply"]').checked`)).toBe(true);
  await toggleValue(view, "Open"); await settled(ui); expect((await state(ui)).filteredRows).toEqual({});
  await toggleValue(view, "Open"); await settled(ui); expect((await state(ui)).filteredRows).toEqual({2: true, 3: true});
  await ui.key("Escape"); await view.navigate(origin); await ui.saved(); expect((await state(ui)).filteredRows).toEqual({2: true, 3: true});
}

export async function exerciseFilterColors(view: Bun.WebView, origin: string) {
  const ui = await fixture(view, origin, [["Status"], ["Pending"], ["Open"], ["Closed"]], 0, 0, true, [
    {kind: "cells.format", sheetId: "sheet-1", writes: [{row: 2, col: 0, format: {bgColor: "#34a853"}}]},
  ]);
  await open(view, ui); await view.click('[data-testid="workbook-table-filter-mode-color"]');
  // Absent text color is offered as Excel's Automatic choice; no authored text colors are invented.
  expect(await view.evaluate(`Array.from(document.querySelectorAll('[data-testid^="workbook-table-filter-color-textColor-"]')).map(input => input.closest('label').textContent.trim())`)).toEqual(["Automatic"]);
  expect(await view.evaluate(`(() => {const b = document.querySelector('${header}').getBoundingClientRect(), m = document.querySelector('${menu}').getBoundingClientRect(); return m.left >= 0 && m.right <= innerWidth && m.top >= b.bottom - 2 && m.bottom <= innerHeight;})()`)).toBe(true);
  await view.click('[data-testid="workbook-table-filter-color-bgColor-1"]'); await settled(ui);
  expect((await state(ui)).filteredRows).toEqual({1: true, 3: true});
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-table-filter-color-bgColor-1"]').checked`)).toBe(true);
  await view.click('[data-testid="workbook-table-filter-clear"]'); await ui.wait(`!document.querySelector('${menu}')`);
  expect((await state(ui)).filteredRows).toEqual({});
  await open(view, ui); await view.click('[data-testid="workbook-table-filter-mode-color"]');
  await view.click('[data-testid="workbook-table-sort-color-bgColor-1"]'); await ui.wait(`!document.querySelector('${menu}')`);
  await ui.goTo("A2"); await ui.value("Open"); await ui.saved();
  expect(await view.evaluate(`document.querySelector('${header}').dataset.sorted`)).toBe("true");
  await view.navigate(origin); await ui.wait(`!!document.querySelector('${header}')`); await ui.goTo("A2"); await ui.value("Open");
  expect(await view.evaluate(`document.querySelector('${header}').dataset.sorted`)).toBe("true");
  await open(view, ui);
  expect(await view.evaluate(`['asc', 'desc'].map(order => document.querySelector('[data-testid="workbook-table-sort-' + order + '"]').getAttribute('aria-pressed'))`)).toEqual(["false", "false"]);
  await ui.key("Escape");
}

export async function exerciseNumericFilter(view: Bun.WebView, origin: string) {
  const ui = await fixture(view, origin, [["Product", "Amount"], ["P1", "1,5"], ["P2", "3"], ["P3", "12,5"]], 0, 0, true, [
    {kind: "workbook.setSettings", settings: {locale: "fr-FR", decimalSeparator: ",", thousandsSeparator: "."}},
  ]);
  await open(view, ui, 1); await view.click('[data-testid="workbook-table-filter-mode-conditions"]');
  const operators = await view.evaluate(`Array.from(document.querySelector('[data-testid="workbook-table-filter-condition-0-operator"]').options).map(option => option.value)`);
  expect(operators).toContain("greaterThan"); expect(operators).toContain("blank"); expect(operators).not.toContain("beginsWith");
  await setControl(view, "workbook-table-filter-condition-0-operator", "greaterThan");
  const before = await ui.document(); await setControl(view, "workbook-table-filter-condition-0-value", "invalid");
  expect(await ui.document()).toEqual(before);
  await setControl(view, "workbook-table-filter-condition-0-value", "2,5"); await settled(ui);
  expect((await state(ui)).filteredRows).toEqual({1: true});
  await setControl(view, "workbook-table-filter-condition-0-value", "4"); await settled(ui);
  expect((await state(ui)).filteredRows).toEqual({1: true, 2: true});
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-table-filter-condition-0-value"]').value`)).toBe("4");
}

export async function exerciseDateFilter(view: Bun.WebView, origin: string) {
  const ui = await fixture(view, origin, [["Due"], ["1/1/2024"], ["1/2/2024"], ["1/3/2024"]], 0, 0, true, [
    {kind: "workbook.setSettings", settings: {locale: "en-US", dateOrderPreference: "mdy"}},
  ]);
  await open(view, ui); await view.click('[data-testid="workbook-table-filter-mode-conditions"]');
  const operators = await view.evaluate(`Array.from(document.querySelector('[data-testid="workbook-table-filter-condition-0-operator"]').options).map(option => ({value: option.value, label: option.textContent.trim()}))`);
  expect(operators).toContainEqual({value: "dateAfter", label: "After"}); expect(operators).toContainEqual({value: "dateEquals", label: "On Date"});
  expect(operators.map(option => option.value)).toContain("dateBefore"); expect(operators.map(option => option.value)).not.toContain("greaterThan"); expect(operators.map(option => option.value)).not.toContain("beginsWith");
  await setControl(view, "workbook-table-filter-condition-0-operator", "dateAfter");
  await setControl(view, "workbook-table-filter-condition-0-value", "1/2/2024"); await settled(ui);
  expect((await state(ui)).filteredRows).toEqual({1: true, 2: true});
  await ui.key("Escape"); await view.navigate(origin); await ui.saved(); expect((await state(ui)).filteredRows).toEqual({1: true, 2: true});
}

async function exerciseContextValueFilter(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin); await ui.goTo("C6"); await ui.paste("Status\nOpen\nClosed\nOpen");
  await ui.goTo("C8");
  await view.evaluate(`(() => {const grid = document.querySelector('${ui.grid}'), rect = grid.getBoundingClientRect();
    grid.dispatchEvent(new MouseEvent('contextmenu', {bubbles: true, cancelable: true, clientX: rect.left + 260, clientY: rect.top + 202}));})()`);
  await ui.wait(`!!document.querySelector('[data-testid="workbook-context-filterByCellValue"]')`);
  await view.evaluate(`document.querySelector('[data-testid="workbook-context-filterByCellValue"]').scrollIntoView({block: "nearest"})`);
  await view.click('[data-testid="workbook-context-filterByCellValue"]');
  const filtered = await state(ui);
  expect(filtered.filters.default).toMatchObject({range: {start: {row: 5, col: 2}, end: {row: 8, col: 2}}, criteria: {2: {type: "equals", value: "Closed"}}});
  expect(filtered.filteredRows).toEqual({6: true, 8: true});
}

export const filterApplyScenarios = [
  ["filters the current region by the selected context-menu value", exerciseContextValueFilter],
  ["applies explicit-range value choices in manual and automatic modes", exerciseFilterValues],
  ["automatically filters by fill color and sorts the chosen color first", exerciseFilterColors],
  ["automatically applies numeric conditions with decimal-comma input", exerciseNumericFilter],
  ["automatically applies date conditions with date-specific operators", exerciseDateFilter],
] as const;

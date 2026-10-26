import {createWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {expect} from "bun:test";
import {openWorkbookBrowser} from "./workbook-browser";
import {cellMenu} from "./workbook-context-menu-behavior";
import {runMenuCommand} from "./workbook-test-controls";
type Browser = Awaited<ReturnType<typeof openWorkbookBrowser>>;
const menu = (category: string) => `[data-menu-category="${category}"]`;
async function openMenu(view: Bun.WebView, ui: Browser, category: string) {
  await view.click(`[role="menuitem"][aria-controls="app-menu-${category}"]`); await ui.wait(`!!document.querySelector('${menu(category)}')`);
}
async function finder(view: Bun.WebView, ui: Browser, query: string) {
  await view.click('[data-testid="workbook-command-toolbar"] button[aria-label^="Search commands"]');
  await ui.wait(`document.activeElement?.getAttribute('data-testid')`, "command-finder-input");
  await view.type(query);
}
async function clickText(view: Bun.WebView, text: string, root = "document") {
  await view.evaluate(`Array.from((${root}).querySelectorAll('button')).find(button => button.textContent.trim() === ${JSON.stringify(text)}).click()`);
}
async function copy(view: Bun.WebView, ui: Browser) {
  await view.evaluate(`(() => {const data = new DataTransfer(); document.querySelector('${ui.grid}').dispatchEvent(new ClipboardEvent('copy', {bubbles: true, cancelable: true, clipboardData: data}));})()`);
}
async function historyKey(view: Bun.WebView, ui: Browser, redo: boolean) {
  await view.evaluate(`(() => {const grid = document.querySelector('${ui.grid}'); grid.focus(); grid.dispatchEvent(new KeyboardEvent('keydown', {key: 'z', ctrlKey: true, shiftKey: ${redo}, bubbles: true, cancelable: true}));})()`); await ui.saved();
}
export async function exerciseCommandEntryPoints(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin); await ui.paste("Anchor"); const before = await ui.document();
  expect(await view.evaluate(`document.querySelectorAll('[data-testid="app-menu-bar"] > div > [role="menuitem"]').length`)).toBe(6);
  await openMenu(view, ui, "insert");
  await ui.wait(`(() => {const menu = document.querySelector('${menu("insert")}'), rect = menu.getBoundingClientRect(); return !!menu.querySelector('[data-command-id="create-table"]:not(:disabled)') && rect.left >= 0 && rect.right <= innerWidth && rect.top >= 0 && rect.bottom <= innerHeight;})()`);
  await view.click(`${menu("insert")} [data-command-id="create-table"]`); await ui.wait(`document.querySelector('[role="dialog"] h2')?.textContent === 'Create table'`);
  await ui.key("Escape"); await ui.wait(`!document.querySelector('[role="dialog"]')`);
  await finder(view, ui, "create table");
  await ui.wait(`document.querySelector('[role="option"][data-command-id="create-table"]')?.textContent.includes('Create table')`);
  await view.click('[role="option"][data-command-id="create-table"]'); await ui.wait(`document.querySelector('[role="dialog"] h2')?.textContent === 'Create table'`);
  await ui.key("Escape"); expect(await ui.document()).toEqual(before);
  await openMenu(view, ui, "insert"); await view.click('[data-testid="app-menu-submenu-insert-rows"]');
  await ui.wait(`!!document.querySelector('${menu("insert")} [data-command-id="insert-rows-above"]:not(:disabled)')`);
  await view.click(`${menu("insert")} [data-command-id="insert-rows-above"]`); expect(await ui.cell(1, 0)).toMatchObject({input: "Anchor"});
  await historyKey(view, ui, false); expect(await ui.document()).toEqual(before);
  await ui.goTo("A1"); await cellMenu(view, 0, 0);
  await ui.wait(`!!document.querySelector('[data-testid="workbook-context-row.insertBefore"]:not(:disabled)')`);
  await view.evaluate(`document.querySelector('[data-testid="workbook-context-row.insertBefore"]').scrollIntoView({block: 'nearest'})`);
  await view.click('[data-testid="workbook-context-row.insertBefore"]'); expect(await ui.cell(1, 0)).toMatchObject({input: "Anchor"});
  await historyKey(view, ui, false); expect(await ui.document()).toEqual(before);
  await ui.goTo("A1"); await finder(view, ui, "insert rows above");
  await ui.wait(`!!document.querySelector('[role="option"][data-command-id="insert-rows-above"]:not(:disabled)')`);
  await view.click('[role="option"][data-command-id="insert-rows-above"]'); expect(await ui.cell(1, 0)).toMatchObject({input: "Anchor"});
  await historyKey(view, ui, false); expect(await ui.document()).toEqual(before);
}
export async function exerciseGridlineVisibility(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin); await ui.paste("Gridlines");
  const pixels = `(() => {const canvas = document.querySelector('[data-testid="grid-viewport-canvas"]'), rect = canvas.getBoundingClientRect(), ctx = canvas.getContext('2d');
    const sx = canvas.width / rect.width, sy = canvas.height / rect.height;
    const left = Math.ceil(52 * sx), top = Math.ceil(26 * sy), data = ctx.getImageData(left, top, canvas.width - left - Math.ceil(20 * sx), canvas.height - top - Math.ceil(20 * sy)).data;
    let count = 0; for (let i = 0; i < data.length; i += 4) if (data[i] === 229 && data[i + 1] === 231 && data[i + 2] === 235) count++; return count > 100;})()`;
  await ui.wait(pixels); const before = await ui.document();
  const open = async () => {await openMenu(view, ui, "view"); await view.click('[data-testid="app-menu-submenu-view-show"]');};
  await open(); await ui.wait(`document.querySelector('[data-command-id="view-gridlines"]')?.getAttribute('aria-checked')`, "true");
  await view.click('[data-command-id="view-gridlines"]'); await ui.wait(pixels, "false");
  const hidden = await ui.document(); expect(hidden.sheets[hidden.sheetOrder[0]].showGridlines).toBe(false);
  await view.navigate(origin); await ui.wait(`!!document.querySelector('${ui.grid}')`); await ui.wait(pixels, "false"); expect(await ui.document()).toEqual(hidden);
  await open(); await ui.wait(`document.querySelector('[data-command-id="view-gridlines"]')?.getAttribute('aria-checked')`, "false");
  await ui.key("Escape"); await ui.key("Escape");
  await runMenuCommand(view, "view-gridlines");
  await ui.wait(pixels); expect((await ui.document()).sheets[before.sheetOrder[0]].showGridlines).toBe(true);
  const shown = await ui.document(); await view.navigate(origin); await ui.wait(`!!document.querySelector('${ui.grid}')`); await ui.wait(pixels); expect(await ui.document()).toEqual(shown);
}
export async function exercisePasteSpecialOptions(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin); await ui.paste("2"); await ui.goTo("D4"); await ui.paste("10\tKeep");
  await ui.goTo("A1:A2"); await copy(view, ui); await ui.goTo("D4"); const before = await ui.document();
  await openMenu(view, ui, "edit"); await view.click('[data-testid="app-menu-submenu-edit-paste-special"]');
  await view.click('[data-command-id="paste-special"]'); await ui.wait(`!!document.querySelector('[data-testid="workbook-paste-special-dialog"]')`);
  await ui.wait(`document.querySelector('[role="dialog"]')?.textContent.includes('Copy A1:A2 to D4:D5')`);
  for (const id of ["operation-add", "skip-blanks", "transpose"]) await view.click(`[data-testid="workbook-paste-${id}"]`);
  await ui.wait(`document.querySelector('[role="dialog"]')?.textContent.includes('Copy A1:A2 to D4:E4')`);
  await Bun.write(new URL("../../../../.tmp/paste-special-range-preview.png", import.meta.url), await view.screenshot({format: "png"}));
  await view.click('[data-testid="workbook-paste-special-apply"]'); await ui.wait(`!document.querySelector('[role="dialog"]')`);
  const verify = async () => {expect(await ui.cell(3, 3)).toMatchObject({input: "12", value: {kind: "number", value: 12}}); expect(await ui.cell(3, 4)).toMatchObject({input: "Keep"});};
  await verify(); await ui.wait(`document.querySelector('[data-testid="active-cell-label"]')?.value`, "D4:E4"); const after = await ui.document();
  await historyKey(view, ui, false); expect(await ui.document()).toEqual(before);
  await historyKey(view, ui, true); await verify(); expect(await ui.document()).toEqual(after); await ui.wait(`document.querySelector('[data-testid="active-cell-label"]')?.value`, "D4:E4");
  await view.navigate(origin); await ui.wait(`!!document.querySelector('${ui.grid}')`); expect(await ui.document()).toEqual(after);
}
async function input(view: Bun.WebView, id: string, value: string) {
  await view.evaluate(`(() => {const input = document.querySelector('[data-testid="${id}"]');
    const proto = input instanceof HTMLSelectElement ? HTMLSelectElement.prototype : input instanceof HTMLTextAreaElement ? HTMLTextAreaElement.prototype : HTMLInputElement.prototype;
    Object.getOwnPropertyDescriptor(proto, 'value').set.call(input, ${JSON.stringify(value)}); input.dispatchEvent(new Event(input instanceof HTMLSelectElement ? 'change' : 'input', {bubbles: true}));})()`);
}
const validationPanel = `document.querySelector('[role="complementary"][aria-label="Data validation"]')`;
/** Opens the data validation panel on the selection; a new rule starts at "Any value". */
async function openValidation(view: Bun.WebView, ui: Browser) {
  await openMenu(view, ui, "data"); await view.click('[data-menu-category="data"] [data-command-id="data-validation"]');
  await ui.wait(`!!${validationPanel}?.querySelector('[data-testid="data-validation-source-kind"]')`);
}
/** Invalid behavior and messages sit under the panel's "More options". */
async function moreOptions(view: Bun.WebView, ui: Browser) {
  await view.click('[data-testid="data-validation-more-options"] [data-panel-section-toggle]');
  await ui.wait(`!!document.querySelector('[data-testid="data-validation-input-message"]')`);
}
/** Save leaves the panel open on its target with a clean draft. */
async function applyValidation(view: Bun.WebView, ui: Browser) {
  await clickText(view, "Save", validationPanel);
  await ui.wait(`Array.from(${validationPanel}.querySelectorAll('button')).find(button => button.textContent.trim() === 'Save').disabled`); await ui.saved();
}
async function edit(view: Bun.WebView, ui: Browser, value: string) {
  await view.click(ui.formula); await view.evaluate(`(() => {const input = document.querySelector('${ui.formula}'); Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype, 'value').set.call(input, ${JSON.stringify(value)}); input.dispatchEvent(new Event('input', {bubbles: true}));})()`);
  await ui.key("Enter");
}
async function rules(ui: Browser) {const doc = await ui.document(); return Object.values(doc.sheets[doc.sheetOrder[0]].dataValidationRules);}
async function reload(view: Bun.WebView, ui: Browser, origin: string, expected: Awaited<ReturnType<Browser["document"]>>) {
  await view.navigate(origin); await ui.wait(`!!document.querySelector('${ui.grid}')`); expect(await ui.document()).toEqual(expected);
}
export async function exerciseLiteralValidation(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin); await openValidation(view, ui); await input(view, "data-validation-source-kind", "literal");
  await input(view, "data-validation-values-input", "North\nSouth"); await moreOptions(view, ui); await input(view, "data-validation-invalid-behavior", "warn");
  await input(view, "data-validation-input-message", "Choose North or South"); await input(view, "data-validation-error-message", "Pick a region");
  await applyValidation(view, ui);
  expect(await rules(ui)).toEqual([expect.objectContaining({condition: {kind: "list", source: {kind: "literal", values: ["North", "South"]}, values: ["North", "South"]}, invalidBehavior: "warn", errorMessage: {message: "Pick a region"}})]);
  await ui.wait(`!!document.querySelector('[data-testid="workbook-validation-dropdown"]')`);
  await ui.wait(`document.querySelector('[data-testid="workbook-validation-input-help"]')?.textContent`, "Choose North or South");
  await edit(view, ui, "West"); await ui.wait(`document.querySelector('[data-testid="workbook-validation-feedback"]')?.textContent.includes('Pick a region')`);
  expect(await ui.cell(0, 0)).toMatchObject({input: "West"}); await ui.goTo("A1");
  await view.click('[data-testid="workbook-validation-dropdown"]');
  expect(await view.evaluate(`Array.from(document.querySelectorAll('[data-testid="workbook-validation-menu"] [role="menuitemradio"]')).map(button => button.textContent.trim())`)).toEqual(["North", "South"]);
  await clickText(view, "South", `document.querySelector('[data-testid="workbook-validation-menu"]')`);
  await ui.value("South"); expect(await ui.cell(0, 0)).toMatchObject({input: "South"}); const after = await ui.document();
  await historyKey(view, ui, false); expect(await ui.cell(0, 0)).toMatchObject({input: "West"});
  await historyKey(view, ui, true); expect(await ui.document()).toEqual(after); await reload(view, ui, origin, after);
}
export async function exerciseValidationPaste(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin); await ui.paste("Allowed"); await ui.goTo("C3"); await ui.paste("Keep"); await ui.goTo("A1");
  await openValidation(view, ui); await input(view, "data-validation-source-kind", "literal"); await input(view, "data-validation-values-input", "Allowed"); await view.click('[data-testid="data-validation-allow-blank"]'); await applyValidation(view, ui);
  const source = (await rules(ui))[0]; await copy(view, ui); await ui.goTo("C3"); const before = await ui.document();
  await runMenuCommand(view, "paste-special-validation");
  expect(await ui.cell(2, 2)).toMatchObject({input: "Keep"});
  const pasted = await rules(ui); expect(pasted).toContainEqual(expect.objectContaining({...source, id: expect.any(String), ranges: [{start: {row: 2, col: 2}, end: {row: 2, col: 2}}]}));
  const after = await ui.document(); await historyKey(view, ui, false); expect(await ui.document()).toEqual(before); await historyKey(view, ui, true); expect(await ui.document()).toEqual(after);
  await reload(view, ui, origin, after); await ui.goTo("C3"); await view.click('[data-testid="workbook-validation-dropdown"]');
  await clickText(view, "Allowed", `document.querySelector('[data-testid="workbook-validation-menu"]')`); expect(await ui.cell(2, 2)).toMatchObject({input: "Allowed"});
}
export async function exerciseCheckboxValidation(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin); await openValidation(view, ui); await input(view, "data-validation-source-kind", "checkbox"); await applyValidation(view, ui);
  expect(await rules(ui)).toEqual([expect.objectContaining({condition: {kind: "boolean"}, presentation: {kind: "checkbox"}})]);
  const selector = '[data-testid="data-validation-checkbox-0-0"]';
  await ui.wait(`document.querySelector('${selector}')?.getAttribute('aria-label')`, "Checkbox: Unchecked (blank value)");
  await ui.goTo("C3");
  await view.click(selector); await ui.wait(`document.querySelector('${selector}')?.getAttribute('aria-checked')`, "true"); expect(await ui.cell(0, 0)).toMatchObject({input: "TRUE", value: true});
  await ui.wait(`document.querySelector('[data-testid="active-cell-label"]')?.value`, "A1");
  const checked = await ui.document(); await view.evaluate(`document.querySelector('${ui.grid}').focus()`); await ui.key(" ");
  await ui.wait(`document.querySelector('${selector}')?.getAttribute('aria-checked')`, "false"); expect(await ui.cell(0, 0)).toMatchObject({input: "FALSE", value: false});
  const unchecked = await ui.document(); await historyKey(view, ui, false); expect(await ui.document()).toEqual(checked); await historyKey(view, ui, true); expect(await ui.document()).toEqual(unchecked); await reload(view, ui, origin, unchecked);
}
export async function exerciseNumericValidation(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin); await ui.settings({Locale: "fr-FR", "Decimal separator": ",", "Thousands separator": " "});
  await ui.goTo("A1:A3"); await openValidation(view, ui); await input(view, "data-validation-source-kind", "decimal");
  await input(view, "data-validation-numeric-operator", "between"); await input(view, "data-validation-numeric-operand", "1,5"); await input(view, "data-validation-numeric-operand-2", "2,5"); await applyValidation(view, ui);
  expect(await rules(ui)).toEqual([expect.objectContaining({condition: {kind: "number", mode: "decimal", operator: "between", operand: {kind: "literal", value: 1.5}, operand2: {kind: "literal", value: 2.5}}})]);
  const before = await ui.document(); await edit(view, ui, "3,5");
  await ui.wait(`document.querySelector('[data-testid="workbook-validation-feedback"] span')?.textContent.trim()`, "Enter a number that meets the validation rule."); expect(await ui.document()).toEqual(before);
  await edit(view, ui, "2"); expect(await ui.cell(0, 0)).toMatchObject({input: "2", value: {kind: "number", value: 2}});
  await ui.goTo("A2"); await edit(view, ui, "=1+1"); expect(await ui.cell(1, 0)).toMatchObject({input: "=1+1", value: {kind: "number", value: 2}});
  const accepted = await ui.document(); await ui.goTo("A3"); await edit(view, ui, "=1/2");
  await ui.wait(`!!document.querySelector('[data-testid="workbook-validation-feedback"] span')`); expect(await ui.document()).toEqual(accepted);
  await ui.settings({"Display language": "fr"});
  await ui.wait(`document.querySelector('[data-testid="workbook-validation-feedback"] span')?.textContent.trim()`, "Saisissez un nombre qui respecte la règle de validation.");
  await ui.wait(`document.activeElement?.getAttribute('aria-label')`, "Cell editor"); await ui.key("Escape");
  await ui.wait(`document.activeElement?.getAttribute('data-testid')`, "workbook-grid"); expect(await ui.document()).toEqual(accepted); await reload(view, ui, origin, accepted);
}
export async function exerciseTextLengthValidation(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin); await openValidation(view, ui); await input(view, "data-validation-source-kind", "textLength");
  await input(view, "data-validation-numeric-operator", "between"); await input(view, "data-validation-numeric-operand", "2"); await input(view, "data-validation-numeric-operand-2", "4"); await applyValidation(view, ui);
  expect(await rules(ui)).toEqual([expect.objectContaining({condition: {kind: "number", mode: "textLength", operator: "between", operand: {kind: "literal", value: 2}, operand2: {kind: "literal", value: 4}}})]);
  await edit(view, ui, '="abc"'); expect(await ui.cell(0, 0)).toMatchObject({input: '="abc"', value: "abc"}); const accepted = await ui.document();
  await ui.goTo("A1"); await edit(view, ui, '="a"');
  await ui.wait(`document.querySelector('[data-testid="workbook-validation-feedback"] span')?.textContent.trim()`, "Enter text with a valid length."); expect(await ui.document()).toEqual(accepted);
  await ui.settings({"Display language": "fr"});
  await ui.wait(`document.querySelector('[data-testid="workbook-validation-feedback"] span')?.textContent.trim()`, "Saisissez un texte dont la longueur respecte la règle de validation.");
  await ui.wait(`document.activeElement?.getAttribute('aria-label')`, "Cell editor"); await ui.key("Escape"); expect(await ui.document()).toEqual(accepted); await reload(view, ui, origin, accepted);
}
export async function exerciseCustomValidation(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin); await ui.goTo("A1:A3"); await openValidation(view, ui);
  await input(view, "data-validation-source-kind", "customFormula"); await view.click('[data-testid="data-validation-custom-formula-pick"]');
  await ui.wait(`document.querySelector('[data-testid="data-validation-custom-formula"]')?.getAttribute('data-picking')`, "true");
  await pointerRange(view, [0, 0], [0, 0]);
  await ui.wait(`document.querySelector('[data-testid="data-validation-custom-formula"]')?.getAttribute('data-picking')`, "true");
  await view.click('[data-testid="data-validation-custom-formula-done"]');
  await ui.wait(`document.querySelector('[data-testid="data-validation-custom-formula"]')?.value`, "=A1");
  await ui.wait(`document.querySelector('[data-testid="active-cell-label"]')?.value`, "A1:A3");
  await input(view, "data-validation-custom-formula", "=AND(A1>0,A1<10)"); await view.click('[data-testid="data-validation-allow-blank"]'); await applyValidation(view, ui);
  expect(await rules(ui)).toEqual([expect.objectContaining({condition: {kind: "customFormula", formula: "=AND(A1>0,A1<10)", formulaAnchor: {row: 0, col: 0}}, allowBlank: false})]);
  await ui.goTo("A1"); await edit(view, ui, "5"); expect(await ui.cell(0, 0)).toMatchObject({input: "5"}); const accepted = await ui.document();
  await ui.goTo("A2"); await edit(view, ui, "10"); await ui.wait(`document.querySelector('[data-testid="workbook-validation-feedback"] span')?.textContent.trim()`, "Enter a value that satisfies the custom formula.");
  await ui.settings({"Display language": "fr"});
  await ui.wait(`document.querySelector('[data-testid="workbook-validation-feedback"] span')?.textContent.trim()`, "Saisissez une valeur qui respecte la formule personnalisée.");
  await ui.wait(`document.activeElement?.getAttribute('aria-label')`, "Cell editor"); await ui.key("Escape");
  await ui.goTo("A3"); await ui.paste("-1"); await ui.wait(`document.querySelector('[data-testid="workbook-validation-feedback"]')?.getAttribute('role')`, "alert"); expect(await ui.document()).toEqual(accepted);
  await ui.goTo("A1"); await view.evaluate(`document.querySelector('${ui.grid}').focus()`); await ui.key("Delete");
  await ui.wait(`document.querySelector('[data-testid="workbook-validation-feedback"]')?.getAttribute('role')`, "alert"); expect(await ui.document()).toEqual(accepted); await reload(view, ui, origin, accepted);
}
async function pointerRange(view: Bun.WebView, start: readonly [number, number], end: readonly [number, number]) {
  await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'), rect = grid.getBoundingClientRect();
    const at = (row, col) => ({clientX: rect.left + 50 + (col + .5) * 100, clientY: rect.top + 24 + (row + .5) * 24, bubbles: true, cancelable: true, pointerId: 1, pointerType: 'mouse', isPrimary: true, button: 0});
    grid.dispatchEvent(new PointerEvent('pointerdown', {...at(${start}), buttons: 1}));
    grid.dispatchEvent(new PointerEvent('pointermove', {...at(${end}), buttons: 1}));
    grid.dispatchEvent(new PointerEvent('pointerup', {...at(${end}), buttons: 0}));})()`);
}
export async function exerciseValidationRangePicker(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin); await ui.goTo("E1"); await ui.paste("Open\nClosed"); await ui.goTo("A1"); const before = await ui.document();
  await openValidation(view, ui); await input(view, "data-validation-source-kind", "range"); await view.click('[data-testid="data-validation-source-range-pick"]');
  await ui.wait(`document.querySelector('[data-testid="data-validation-source-range"]')?.getAttribute('data-picking')`, "true");
  await pointerRange(view, [0, 4], [1, 4]);
  await ui.wait(`document.querySelector('[data-testid="data-validation-source-range"]')?.getAttribute('data-picking')`, "true");
  await view.click('[data-testid="data-validation-source-range-done"]');
  await ui.wait(`document.querySelector('[data-testid="data-validation-source-range"]')?.value`, "E1:E2");
  await ui.wait(`document.querySelector('[data-testid="data-validation-source-range"]')?.getAttribute('data-picking')`, "false");
  await ui.wait(`document.querySelector('[data-testid="active-cell-label"]')?.value`, "A1");
  expect(await ui.document()).toEqual(before); await applyValidation(view, ui);
  expect(await rules(ui)).toEqual([expect.objectContaining({ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], condition: {kind: "list", source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 4}, end: {row: 1, col: 4}}}}})]);
  const after = await ui.document(); await reload(view, ui, origin, after); await ui.goTo("A1"); await dropdown(view, ui, ["Open", "Closed"]);
}
async function dropdown(view: Bun.WebView, ui: Browser, values: string[]) {
  await view.click('[data-testid="workbook-validation-dropdown"]'); await ui.wait(`!!document.querySelector('[data-testid="workbook-validation-menu"]')`);
  await ui.wait(`JSON.stringify(Array.from(document.querySelectorAll('[data-testid="workbook-validation-menu"] [role="menuitemradio"]')).map(button => button.textContent.trim()))`, JSON.stringify(values));
  await view.click('[data-testid="active-cell-label"]'); await ui.wait(`!document.querySelector('[data-testid="workbook-validation-menu"]')`);
}
export async function exerciseLiveValidationSources(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin); await ui.goTo("E1"); await ui.paste("Open\nClosed"); await ui.goTo("A1");
  await openValidation(view, ui); await input(view, "data-validation-source-kind", "range"); await input(view, "data-validation-source-range", "E1:E2"); await applyValidation(view, ui);
  await dropdown(view, ui, ["Open", "Closed"]);
  await ui.goTo("E1"); await edit(view, ui, "In progress"); await ui.goTo("A1"); await dropdown(view, ui, ["In progress", "Closed"]);
  await ui.goTo("E1:E2"); await ui.goTo("BrowserStatuses"); await ui.goTo("A2");
  await openValidation(view, ui); await input(view, "data-validation-source-kind", "namedRange"); await input(view, "data-validation-source-named-range", "BrowserStatuses"); await applyValidation(view, ui);
  expect(await rules(ui)).toContainEqual(expect.objectContaining({ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}], condition: {kind: "list", source: {kind: "namedRange", name: "BrowserStatuses"}}}));
  await dropdown(view, ui, ["In progress", "Closed"]);
  await ui.goTo("E2"); await edit(view, ui, "Resolved"); await ui.goTo("A2"); await dropdown(view, ui, ["In progress", "Resolved"]);
  const after = await ui.document(); await reload(view, ui, origin, after); await ui.goTo("A1"); await dropdown(view, ui, ["In progress", "Resolved"]); await ui.goTo("A2"); await dropdown(view, ui, ["In progress", "Resolved"]);
}
export async function exerciseFormatPainter(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin), sheetId = "sheet-1";
  const runtime = createWorkbookRuntime({rows: 100, cols: 26}, error => {throw error;}); let bytes: Uint8Array;
  try {
    const writes = [{row: 0, col: 0, input: "Source A"}, {row: 0, col: 1, input: "Source B"}];
    for (let row = 3; row <= 4; row++) for (let col = 3; col <= 6; col++) writes.push({row, col, input: row === 3 && col === 4 ? '=D4&" kept"' : `Keep ${row},${col}`});
    const commands: WorkbookCommand[] = [
      {kind: "workbook.setSettings", settings: {workbookName: "Format painter fixture"}}, {kind: "cells.write", sheetId, writes},
      {kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {bold: true, displayFormat: "#,##0.00"}}, {row: 0, col: 1, format: {bgColor: "#ffee88", italic: true}}]},
      {kind: "cells.borders", sheetId, writes: [{row: 0, col: 1, side: "top", style: {color: "#000000", width: 1, lineStyle: "solid"}}]},
      {kind: "conditionalFormat.create", sheetId, definition: {ranges: [{start: {row: 0, col: 1}, end: {row: 0, col: 1}}], condition: {type: "formula", formula: "=A1>0"}, format: {textColor: "#aa0000"}}},
    ];
    for (const command of commands) expect((await runtime.execute(command)).status).toBe("committed");
    bytes = (await new RuntimeMsheetFormatAdapter({}).export(runtime.snapshot().document())).bytes;
  } finally {runtime.dispose();}
  await view.evaluate(`(() => {const data = new DataTransfer(); data.items.add(new File([new Uint8Array(${JSON.stringify([...bytes])})], 'Painter.msheet'));
    const input = document.querySelector('[data-testid="workbook-open-file"]'); input.files = data.files; input.dispatchEvent(new Event('change', {bubbles: true}));})()`);
  await ui.wait(`document.querySelector('[data-testid="workbook-name"]')?.textContent`, "Format painter fixture");
  await ui.goTo("A1:B1"); const before = await ui.document(), painter = '[data-testid="workbook-format-painter"]';
  if (await view.evaluate(`document.querySelector('[data-testid="workbook-command-toolbar"]').dataset.layoutMode !== 'full'`)) await view.click('[data-testid="workbook-command-toolbar"] button[aria-label="More tools"]');
  await view.click(painter); await ui.wait(`document.querySelector('${painter}')?.getAttribute('aria-pressed')`, "true"); await ui.wait(`document.querySelector('${ui.grid}').style.cursor`, "crosshair");
  await pointerRange(view, [3, 3], [3, 3]); await ui.wait(`document.querySelector('${painter}')?.getAttribute('aria-pressed')`, "false");
  expect(await view.evaluate(`document.querySelector('${ui.grid}').style.cursor`)).not.toBe("crosshair");
  expect(await ui.cell(3, 3)).toMatchObject({input: "Keep 3,3", format: {bold: true, displayFormat: "#,##0.00"}});
  expect(await ui.cell(3, 4)).toMatchObject({input: '=D4&" kept"', value: "Keep 3,3 kept", format: {bgColor: "#ffee88", italic: true}});
  const after = await ui.document(), sheet = after.sheets[sheetId];
  expect(Object.values(sheet.conditionalFormats).filter(rule => rule.ranges.some(range => range.start.row >= 3))).toEqual([expect.objectContaining({condition: {type: "formula", formula: "=D4>0"}})]);
  expect(sheet.borderEdges["h:3:4"]).toMatchObject({end: {style: {color: "#000000", width: 1, lineStyle: "solid"}}});
  await pointerRange(view, [4, 5], [4, 5]); expect(await ui.document()).toEqual(after);
  await historyKey(view, ui, false); expect(await ui.document()).toEqual(before); await historyKey(view, ui, true); expect(await ui.document()).toEqual(after);
  await ui.goTo("A1:B1"); await view.click(painter); await view.evaluate(`document.querySelector('${ui.grid}').focus()`); await ui.key("Escape");
  await ui.wait(`document.querySelector('${painter}')?.getAttribute('aria-pressed')`, "false"); await pointerRange(view, [4, 5], [4, 5]); expect(await ui.document()).toEqual(after);
  await reload(view, ui, origin, after);
}

export const validationCommandScenarios = [
  ["paints formatting once through a pointer and persists it in a real browser", exerciseFormatPainter],
  ["dispatches the shared command registry from application menus and finder", exerciseCommandEntryPoints],
  ["toggles and persists worksheet gridline visibility in a real browser", exerciseGridlineVisibility],
  ["transposes, skips blanks, calculates, persists, and restores Paste Special in a real browser", exercisePasteSpecialOptions],
] as const;
export const validationRuleScenarios = [
  ["keeps range and named-range validation dropdowns live in a real browser", exerciseLiveValidationSources],
  ["picks a data-validation source range from the grid in a real browser", exerciseValidationRangePicker],
  ["pastes data validation without replacing cell content in a real browser", exerciseValidationPaste],
  ["applies and uses a literal-list data validation rule in a real browser", exerciseLiteralValidation],
] as const;
export const validationEditorScenarios = [
  ["configures and enforces custom-formula validation in a real browser", exerciseCustomValidation],
  ["configures and enforces text-length validation with calculated text in a real browser", exerciseTextLengthValidation],
  ["enforces locale-aware numeric validation in editor and formula bar in a real browser", exerciseNumericValidation],
  ["applies and toggles a checkbox data validation rule in a real browser", exerciseCheckboxValidation],
] as const;

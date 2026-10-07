import {expect} from "bun:test";
import {parseDelimitedText, serializeDelimitedText} from "@msheet/core/delimited-text";
import {openWorkbookBrowser} from "./workbook-browser";

type Browser = Awaited<ReturnType<typeof openWorkbookBrowser>>;
async function select(view: Bun.WebView, ui: Browser, rows: number, cols: number) {
  await ui.goTo("A1"); await view.evaluate(`document.querySelector('${ui.grid}').focus()`);
  for (const [key, count] of [["ArrowRight", cols - 1], ["ArrowDown", rows - 1]] as const)
    for (let index = 0; index < count; index++) await view.evaluate(`document.activeElement.dispatchEvent(new KeyboardEvent('keydown', {key: ${JSON.stringify(key)}, shiftKey: true, bubbles: true, cancelable: true}))`);
}
async function copied(view: Bun.WebView, ui: Browser) {
  const text = await view.evaluate(`(() => {const data = new DataTransfer(); document.querySelector('${ui.grid}').dispatchEvent(new ClipboardEvent('copy', {clipboardData: data, bubbles: true, cancelable: true})); return data.getData('text/plain');})()`);
  return parseDelimitedText(String(text), {delimiter: "\t"});
}
async function command(view: Bun.WebView, ui: Browser, id: string) {
  const selector = id === "undo" || id === "redo" ? `[data-testid="workbook-command-toolbar"] button[aria-label="${id === "undo" ? "Undo" : "Redo"}"]` : `[data-testid="workbook-${id}"]`;
  const owner = await view.evaluate(`document.querySelector('${selector}')?.closest('[hidden]')?.closest('[role="toolbar"]')?.getAttribute('data-testid') ?? null`);
  if (typeof owner === "string") await view.evaluate(`document.querySelector('[data-testid="${owner}"] button[aria-label="More tools"]').click()`);
  await ui.wait(`(() => {const control = document.querySelector('${selector}'); return !!control && !control.disabled && control.getBoundingClientRect().width > 0;})()`);
  await view.click(selector);
}
async function history(view: Bun.WebView, ui: Browser, before: Awaited<ReturnType<Browser["document"]>>, after: Awaited<ReturnType<Browser["document"]>>) {
  await command(view, ui, "undo"); await ui.saved(); expect(await ui.document()).toEqual(before);
  await command(view, ui, "redo"); await ui.saved(); expect(await ui.document()).toEqual(after);
}

export async function exerciseTrimWhitespace(view: Bun.WebView, origin: string, compact = false) {
  const ui = await openWorkbookBrowser(view, origin);
  const rows = compact ? [["  Compact   toolbar  "]] : [["  Tea   house  ", '="  formula   text  "', "42", ""], ["  Mint  ", "", "", "  outside  "]];
  await ui.paste(serializeDelimitedText(rows, {delimiter: "\t"})); await ui.value(rows[0]![0]!);
  await select(view, ui, compact ? 1 : 2, compact ? 1 : 3);
  const before = await ui.document();
  const toolbar = '[data-testid="workbook-formatting-toolbar"]';
  await ui.wait(`document.querySelector('${toolbar}')?.getAttribute('data-layout-mode') ${compact ? "!==" : "==="} 'full'`);
  if (compact) await ui.wait(`(() => {const content = document.querySelector('[data-testid="workbook-command-toolbar-content"]');
    const more = document.querySelector('${toolbar} button[aria-label="More tools"]')?.getBoundingClientRect();
    const search = document.querySelector('[data-testid="workbook-command-toolbar"] button[aria-label^="Search commands"]')?.getBoundingClientRect();
    return content.scrollWidth <= content.clientWidth + 1 && more && more.right <= innerWidth && search && search.right <= innerWidth
      && !document.querySelector('[data-testid="workbook-trim-whitespace"]').getBoundingClientRect().width;})()`);
  await command(view, ui, "trim-whitespace"); await ui.value(compact ? "Compact toolbar" : "Tea house");
  await ui.wait(`document.activeElement?.getAttribute('data-testid')`, "workbook-grid");
  expect(await copied(view, ui)).toEqual(compact ? [["Compact toolbar"]] : [["Tea house", "  formula   text  ", "42"], ["Mint", "", ""]]);
  if (!compact) {
    expect(await ui.cell(0, 1)).toMatchObject({input: '="  formula   text  "', source: {kind: "formula"}, value: "  formula   text  "});
    expect(await ui.cell(0, 2)).toMatchObject({source: {kind: "number"}});
    expect(await ui.cell(1, 3)).toMatchObject({input: "  outside  "});
  }
  const after = await ui.document(); await history(view, ui, before, after);
  await view.navigate(origin); await ui.value(compact ? "Compact toolbar" : "Tea house"); expect(await ui.document()).toEqual(after);
}

export async function exerciseRemoveDuplicates(view: Bun.WebView, origin: string, table = false, context = false) {
  const ui = await openWorkbookBrowser(view, origin);
  await ui.paste("Product\tQty\tPrice\nTea\t2\t5\nCoffee\t3\t7\ntea\t2\t9\nMint\t4\t11"); await ui.value("Product");
  await ui.goTo(table ? "E4" : "E5"); await ui.paste("outside"); await ui.value("outside");
  await select(view, ui, 5, 3);
  if (table) {
    await view.evaluate(`(() => {const toolbar = document.querySelector('[data-testid="workbook-formatting-toolbar"]'); const button = Array.from(toolbar.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Create table'); if (!button) throw Error('Missing Create table'); if (button.closest('[hidden]')) toolbar.querySelector('button[aria-label="More tools"]').click();})()`);
    await view.evaluate(`Array.from(document.querySelectorAll('[data-testid="workbook-formatting-toolbar"] button')).find(button => button.getAttribute('aria-label') === 'Create table').click()`);
    await ui.wait(`document.querySelector('[data-testid="workbook-create-table-range"]')?.value`, "=$A$1:$C$5");
    await view.click('[role="dialog"] button[type="submit"]'); await ui.wait(`!document.querySelector('[role="dialog"]')`);
    await ui.goTo("A2");
  }
  const before = await ui.document();
  if (context) {
    await view.evaluate(`(() => {const grid = document.querySelector('${ui.grid}'), rect = grid.getBoundingClientRect();
      grid.dispatchEvent(new MouseEvent('contextmenu', {bubbles: true, cancelable: true, clientX: rect.left + 60, clientY: rect.top + 58}));})()`);
    const entry = '[data-testid="workbook-context-removeDuplicates"]';
    await ui.wait(`!!document.querySelector('${entry}')`);
    await view.evaluate(`document.querySelector('${entry}').scrollIntoView({block: 'nearest'})`);
    await view.click(entry);
  } else await command(view, ui, "remove-duplicates");
  const dialog = '[data-testid="workbook-remove-duplicates-dialog"]';
  await ui.wait(`!!document.querySelector('${dialog}')`);
  if (table) expect(await view.evaluate(`(() => {const checkbox = document.querySelector('${dialog} input[type="checkbox"]'); return checkbox.checked && checkbox.disabled;})()`)).toBe(true);
  await view.evaluate(`(() => {const dialog = document.querySelector('${dialog}'); const checkbox = Array.from(dialog.querySelectorAll('label')).find(label => label.textContent.trim() === 'Price')?.querySelector('input'); if (!checkbox) throw Error('Missing Price column'); checkbox.click();})()`);
  await view.click(`${dialog} button[type="submit"]`);
  await ui.wait(`document.querySelector('${dialog} [role="status"]')?.textContent`, "Duplicate rows removed: 1. Unique rows remaining: 3.");
  await view.click(`${dialog} button[type="submit"]`); await ui.wait(`!document.querySelector('${dialog}')`);
  await ui.wait(`document.activeElement?.getAttribute('data-testid')`, "workbook-grid");
  if (table) await select(view, ui, 4, 3);
  expect(await copied(view, ui)).toEqual([["Product", "Qty", "Price"], ["Tea", "2", "5"], ["Coffee", "3", "7"], ["Mint", "4", "11"]]);
  for (const col of [0, 1, 2]) expect(await ui.cell(4, col)).toBeUndefined();
  expect(await ui.cell(table ? 3 : 4, 4)).toMatchObject({input: "outside"});
  const after = await ui.document();
  if (table) expect(Object.values(after.tables)[0]?.range).toEqual({start: {row: 0, col: 0}, end: {row: 3, col: 2}});
  await history(view, ui, before, after);
  await view.navigate(origin); await ui.value("Product"); expect(await ui.document()).toEqual(after);
}

export const cleanupScenarios = [
  ["removes duplicates from the selected context-menu range", 1440, (view: Bun.WebView, origin: string) => exerciseRemoveDuplicates(view, origin, false, true)],
  ["trims selected literal text from the full toolbar", 3200, (view: Bun.WebView, origin: string) => exerciseTrimWhitespace(view, origin)],
  ["trims selected text from the compact toolbar and restores grid focus", 768, (view: Bun.WebView, origin: string) => exerciseTrimWhitespace(view, origin, true)],
  ["removes duplicates from an ordinary range", 1440, exerciseRemoveDuplicates],
  ["removes table duplicates from the toolbar dialog", 1440, (view: Bun.WebView, origin: string) => exerciseRemoveDuplicates(view, origin, true)],
] as const;

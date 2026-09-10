import {expect} from "bun:test";
import {openWorkbookBrowser} from "./workbook-browser";
import {DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT} from "@msheet/core/spreadsheet-defaults";
type Browser = Awaited<ReturnType<typeof openWorkbookBrowser>>;
async function primary(view: Bun.WebView, ui: Browser, key: string) {
  const prevented = await view.evaluate(`(() => {const grid = document.querySelector('${ui.grid}'); grid.focus();
    const event = new KeyboardEvent('keydown', {key: ${JSON.stringify(key)}, code: ${JSON.stringify(`Key${key.toUpperCase()}`)}, ctrlKey: true, bubbles: true, cancelable: true});
    grid.dispatchEvent(event); grid.dispatchEvent(new KeyboardEvent('keyup', {key: ${JSON.stringify(key)}, ctrlKey: true, bubbles: true})); return event.defaultPrevented;})()`);
  expect(prevented).toBe(true);
}
async function history(view: Bun.WebView, ui: Browser, before: Awaited<ReturnType<Browser["document"]>>, after: Awaited<ReturnType<Browser["document"]>>, reference: string, value: string) {
  await ui.goTo(reference); await ui.value(value);
  await view.click('[data-testid="workbook-command-toolbar"] button[aria-label="Undo"]'); await ui.goTo(reference); await ui.value("");
  expect(await ui.document()).toEqual(before);
  await view.click('[data-testid="workbook-command-toolbar"] button[aria-label="Redo"]'); await ui.goTo(reference); await ui.value(value);
  expect(await ui.document()).toEqual(after);
}
export async function exerciseFillCommands(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin);
  await primary(view, ui, "r");
  await ui.paste("2\t1\n\n\n\nContext"); await ui.value("2");
  await ui.goTo("A1:A3");
  const beforeDown = await ui.document();
  await primary(view, ui, "d"); await ui.goTo("A3"); await ui.value("2");
  expect(await ui.cell(1, 0)).toMatchObject({input: "2", value: {kind: "number", value: 2}});
  const afterDown = await ui.document(); await history(view, ui, beforeDown, afterDown, "A3", "2");

  await ui.goTo("B1:D1"); const beforeSeries = await ui.document();
  await view.evaluate(`Array.from(document.querySelectorAll('button[role="menuitem"]')).find(button => button.textContent.trim() === 'Edit').click()`);
  await view.click('[data-testid="app-menu-submenu-edit-fill"]');
  await ui.wait(`!!document.querySelector('[data-command-id="fill-series"]')`);
  await view.click('[data-command-id="fill-series"]');
  await ui.wait(`!!document.querySelector('[data-testid="fill-series-step"]')`);
  await view.evaluate(`(() => {for (const [id, value] of [['fill-series-step', '2'], ['fill-series-stop', '4']]) {
    const input = document.querySelector('[data-testid="' + id + '"]'); Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, value);
    input.dispatchEvent(new Event('input', {bubbles: true}));}})()`);
  await view.click('[role="dialog"] button[type="submit"]'); await ui.wait(`!document.querySelector('[role="dialog"]')`);
  await ui.goTo("C1"); await ui.value("3"); expect(await ui.cell(0, 3)).toBeUndefined();
  const afterSeries = await ui.document(); await history(view, ui, beforeSeries, afterSeries, "C1", "3");

  await ui.goTo("A5:A7"); const beforeContext = await ui.document();
  await view.evaluate(`(() => {const grid = document.querySelector('${ui.grid}'), rect = grid.getBoundingClientRect();
    grid.dispatchEvent(new MouseEvent('contextmenu', {bubbles: true, cancelable: true, button: 2,
      clientX: rect.left + 50 + ${DEFAULT_COL_WIDTH / 2}, clientY: rect.top + 24 + ${DEFAULT_ROW_HEIGHT * 5.5}}));})()`);
  await ui.wait(`!!document.querySelector('[data-testid="workbook-context-fill.down"]:not(:disabled)')`);
  await view.evaluate(`document.querySelector('[data-testid="workbook-context-fill.down"]').scrollIntoView({block: 'nearest'})`);
  await view.click('[data-testid="workbook-context-fill.down"]'); await ui.wait(`!document.querySelector('[data-testid="workbook-context-menu"]')`);
  await ui.goTo("A7"); await ui.value("Context"); expect(await ui.cell(5, 0)).toMatchObject({input: "Context"});
  const afterContext = await ui.document(); await history(view, ui, beforeContext, afterContext, "A7", "Context");

  // Exercise the prevented browser shortcut with a real relative-formula fill too.
  await ui.goTo("A10"); await ui.paste("5\t=A10*2"); await ui.value("5"); await ui.goTo("B10:D10");
  const beforeRight = await ui.document(); await primary(view, ui, "r"); await ui.goTo("D10"); await ui.value("=C10*2");
  expect(await ui.cell(9, 2)).toMatchObject({input: "=B10*2", value: {kind: "number", value: 20}});
  expect(await ui.cell(9, 3)).toMatchObject({input: "=C10*2", value: {kind: "number", value: 40}});
  const afterRight = await ui.document(); await history(view, ui, beforeRight, afterRight, "D10", "=C10*2");
  await view.navigate(origin); await ui.wait(`!!document.querySelector('${ui.grid}')`); expect(await ui.document()).toEqual(afterRight);
  await ui.goTo("C1"); await ui.value("3"); await ui.goTo("A7"); await ui.value("Context");
  expect(await ui.cell(9, 3)).toMatchObject({value: {kind: "number", value: 40}});
}

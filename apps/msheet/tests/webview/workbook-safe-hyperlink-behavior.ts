import {expect} from "bun:test";
import {loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {openWorkbookBrowser} from "./workbook-browser";

export async function exerciseSafeHyperlinks(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin);
  const input = async (id: string, value: string) => {await view.evaluate(`(() => {const node = document.querySelector('[data-testid="${id}"]');
    Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(node, ${JSON.stringify(value)}); node.dispatchEvent(new Event('input', {bubbles: true}));})()`);};
  const menu = async () => {await view.evaluate(`(() => {const grid = document.querySelector('${ui.grid}'); grid.focus(); grid.dispatchEvent(new KeyboardEvent('keydown', {key: 'ContextMenu', bubbles: true, cancelable: true}));})()`);
    await ui.wait(`!!document.querySelector('[data-testid="workbook-context-menu"]')`);};
  await view.evaluate(`(() => {const grid = document.querySelector('${ui.grid}'); grid.focus(); grid.dispatchEvent(new KeyboardEvent('keydown', {key: 'k', code: 'KeyK', ctrlKey: true, bubbles: true, cancelable: true}));})()`);
  await ui.wait(`!!document.querySelector('[data-testid="hyperlink-dialog"]')`);
  await input("hyperlink-display-text", "Documentation"); await input("hyperlink-tooltip", "Open the guide");
  await input("hyperlink-target", "javascript:alert(1)");
  expect(await view.evaluate(`document.querySelector('[data-testid="hyperlink-save"]').disabled`)).toBe(true);
  await input("hyperlink-target", "example.com/guide"); await view.click('[data-testid="hyperlink-save"]'); await ui.value("Documentation");
  expect(await ui.cell(0, 0)).toMatchObject({input: "Documentation", hyperlink: {kind: "external", target: "https://example.com/guide", display: "Documentation", tooltip: "Open the guide"}});
  await view.evaluate(`(() => {window.__safeLinks = []; window.open = (...args) => {window.__safeLinks.push(args); return null;};})()`);
  await ui.goTo("A1");
  await view.evaluate(`(() => {const rect = document.querySelector('${ui.grid}').getBoundingClientRect(), clientX = rect.left + 75, clientY = rect.top + 36;
    const target = document.elementFromPoint(clientX, clientY), init = {bubbles: true, cancelable: true, clientX, clientY, button: 0, pointerId: 1, pointerType: 'mouse', isPrimary: true};
    target.dispatchEvent(new PointerEvent('pointerdown', {...init, buttons: 1})); target.dispatchEvent(new PointerEvent('pointerup', {...init, buttons: 0}));})()`);
  await ui.value("Documentation");
  expect(await view.evaluate(`window.__safeLinks`)).toEqual([]);
  await ui.goTo("A1"); await menu(); await view.evaluate(`document.querySelector('[data-testid="workbook-context-hyperlink.open"]').scrollIntoView({block: 'center'})`); await view.click('[data-testid="workbook-context-hyperlink.open"]');
  const opened = [["https://example.com/guide", "_blank", "noopener,noreferrer"]];
  expect(await view.evaluate(`window.__safeLinks`)).toEqual(opened);
  // Imported annotations can contain unsafe URLs; every activation entry stays disabled.
  const document = await ui.document(), loaded = loadWorkbookRuntime(document, {}, error => {throw error;});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  let bytes: Uint8Array;
  try {
    expect((await loaded.runtime.execute({kind: "cells.annotate", sheetId: document.sheetOrder[0]!, writes: [{row: 0, col: 0, hyperlink: {kind: "external", target: "javascript:alert(1)"}}]})).status).toBe("committed");
    bytes = (await new RuntimeMsheetFormatAdapter({}).export(loaded.runtime.snapshot().document())).bytes;
  } finally {loaded.runtime.dispose();}
  await view.evaluate(`(() => {const input = document.querySelector('[data-testid="workbook-open-file"]'), files = new DataTransfer();
    files.items.add(new File([new Uint8Array(${JSON.stringify([...bytes])})], 'Unsafe links.msheet')); input.files = files.files; input.dispatchEvent(new Event('change', {bubbles: true}));})()`);
  await ui.wait(`document.querySelector('[data-testid="workbook-name"]')?.textContent`, "Unsafe links"); await ui.value("Documentation");
  expect((await ui.cell(0, 0))?.hyperlink).toMatchObject({kind: "external", target: "javascript:alert(1)"});
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-hyperlink-follow"]').disabled`)).toBe(true);
  await menu(); expect(await view.evaluate(`document.querySelector('[data-testid="workbook-context-hyperlink.open"]').disabled`)).toBe(true);
  await view.evaluate(`document.querySelector('[data-testid="workbook-context-hyperlink.open"]').click()`);
  expect(await view.evaluate(`window.__safeLinks`)).toEqual(opened);
  await ui.key("Escape"); await view.evaluate(`document.querySelector('[data-testid="workbook-hyperlink-edit"]').click()`);
  await ui.wait(`!!document.querySelector('[data-testid="hyperlink-dialog"]')`);
  expect(await view.evaluate(`document.querySelector('[data-testid="hyperlink-save"]').disabled`)).toBe(true);
  expect(await view.evaluate(`document.querySelector('[data-testid="hyperlink-dialog"] [role="alert"]')?.textContent.includes('Only HTTP, HTTPS, and email links can be opened.')`)).toBe(true);
}

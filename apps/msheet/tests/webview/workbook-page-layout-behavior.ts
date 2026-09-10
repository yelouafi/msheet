import {expect} from "bun:test";
import {createWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {DEFAULT_WORKSHEET_PRINT_SETTINGS} from "@msheet/core/print-settings";
import {openWorkbookBrowser} from "./workbook-browser";

export async function exercisePageLayoutEditing(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin), runtime = createWorkbookRuntime({rows: 100, cols: 20}, error => {throw error;});
  let bytes: Uint8Array;
  try {
    expect((await runtime.execute({kind: "workbook.setSettings", settings: {workbookName: "Page view fixture"}})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "page-view-preserved"}, {row: 40, col: 9, input: "extent"}]})).status).toBe("committed");
    expect((await runtime.execute({kind: "sheet.setPrintSettings", sheetId: "sheet-1", settings: {...DEFAULT_WORKSHEET_PRINT_SETTINGS,
      printArea: [{start: {row: 0, col: 0}, end: {row: 11, col: 3}}, {start: {row: 20, col: 0}, end: {row: 40, col: 3}}],
      manualColumnBreaks: [2], manualRowBreaks: [5, 25]}})).status).toBe("committed");
    bytes = (await new RuntimeMsheetFormatAdapter({}).export(runtime.snapshot().document())).bytes;
  } finally {runtime.dispose();}
  await view.evaluate(`(() => {const data = new DataTransfer(); data.items.add(new File([new Uint8Array(${JSON.stringify([...bytes])})], 'Pages.msheet'));
    const input = document.querySelector('[data-testid="workbook-open-file"]'); input.files = data.files; input.dispatchEvent(new Event('change', {bubbles: true}));})()`);
  await ui.wait(`document.querySelector('[data-testid="workbook-name"]')?.textContent`, "Page view fixture");
  await ui.value("page-view-preserved");
  const before = await ui.document();
  await view.evaluate(`new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))`);
  const canvas = () => view.evaluate(`document.querySelector('[data-testid="grid-viewport-canvas"]').toDataURL()`);
  const normalCanvas = await canvas();
  // Observe native canvas operations without adding production inspection APIs.
  await view.evaluate(`(() => {window.__pageRects = []; window.__pageLabels = [];
    const fillRect = CanvasRenderingContext2D.prototype.fillRect, fillText = CanvasRenderingContext2D.prototype.fillText;
    CanvasRenderingContext2D.prototype.fillRect = function(...args) {if (this.fillStyle === 'rgba(255, 255, 255, 0.54)') window.__pageRects.push(JSON.stringify(args)); return fillRect.apply(this, args);};
    CanvasRenderingContext2D.prototype.fillText = function(...args) {if (String(args[0]).startsWith('Page ')) window.__pageLabels.push(String(args[0])); return fillText.apply(this, args);};})()`);
  const menu = async () => {
    await view.click('[aria-controls="app-menu-view"]');
    await ui.wait(`!!document.querySelector('[data-testid="app-menu-submenu-view-view-mode"]')`);
    await view.click('[data-testid="app-menu-submenu-view-view-mode"]');
    await ui.wait(`!!document.querySelector('[data-command-id="view-page-layout"]')`);
  };
  const mode = (value: string) => ui.wait(`JSON.parse(localStorage.getItem('msheet-ui-settings') ?? '{}').worksheetViewMode`, value);
  await menu(); await ui.wait(`document.querySelector('[data-command-id="view-normal"]')?.getAttribute('aria-checked')`, "true");
  await view.click('[data-command-id="view-page-layout"]'); await mode("page-layout");
  await ui.wait(`new Set(window.__pageRects).size > 1`);
  const pageLayoutCanvas = await canvas(); expect(pageLayoutCanvas).not.toBe(normalCanvas);
  await view.evaluate(`document.querySelector('${ui.grid}').focus()`); await ui.key("F2");
  await ui.wait(`document.activeElement?.getAttribute('aria-label')`, "Cell editor");
  await view.evaluate(`(() => {const input = document.querySelector('textarea[aria-label="Cell editor"]');
    Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype, 'value').set.call(input, 'page-view-preserved draft'); input.dispatchEvent(new Event('input', {bubbles: true}));})()`);
  await ui.value("page-view-preserved draft");
  await view.evaluate(`(() => {const input = document.querySelector('textarea[aria-label="Cell editor"]'); input.setSelectionRange(5, 9);
    input.dispatchEvent(new KeyboardEvent('keyup', {key: 'ArrowLeft', bubbles: true, cancelable: true}));})()`);
  await menu(); await view.click('[data-command-id="view-page-break-preview"]'); await mode("page-break-preview");
  await ui.wait(`document.activeElement?.getAttribute('aria-label')`, "Cell editor");
  await ui.wait(`document.querySelector('textarea[aria-label="Cell editor"]')?.value`, "page-view-preserved draft");
  await ui.wait(`(() => {const input = document.querySelector('textarea[aria-label="Cell editor"]'); return input.selectionStart === 5 && input.selectionEnd === 9;})()`);
  await ui.wait(`document.querySelector('[data-testid="active-cell-label"]')?.value`, "A1");
  await ui.wait(`new Set(window.__pageLabels).size > 1`);
  expect(await canvas()).not.toBe(pageLayoutCanvas); expect(await ui.document()).toEqual(before);
  await ui.key("Escape"); await ui.value("page-view-preserved");
  await ui.wait(`document.querySelector('[data-testid="workbook-command-toolbar"] button[aria-label="Undo"]')?.disabled`);
  expect(await ui.document()).toEqual(before);
  await view.navigate(origin); await ui.wait(`!!document.querySelector('${ui.grid}')`); await mode("page-break-preview");
  await ui.value("page-view-preserved"); expect(await ui.document()).toEqual(before);
  await menu(); await ui.wait(`document.querySelector('[data-command-id="view-page-break-preview"]')?.getAttribute('aria-checked')`, "true");
}

import {expect} from "bun:test";
import {createWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {DEFAULT_WORKSHEET_PRINT_SETTINGS} from "@msheet/core/print-settings";
import {openWorkbookBrowser} from "./workbook-browser";

export async function exerciseXlsxWorkbookSemantics(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin), sheetId = "sheet-1", tableId = "table-1", range = {start: {row: 0, col: 0}, end: {row: 1, col: 1}};
  const dataBar = {type: "dataBar" as const, color: "#2563eb", negativeColor: "#dc2626", axisColor: "#111827", showValue: false};
  const commands: WorkbookCommand[] = [
    {kind: "cells.write", sheetId, writes: [["Label", "Value"], ["Browser XLSX", "=1+2"]].flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))},
    {kind: "sheet.setTabColor", sheetId, color: "#7c3aed"},
    {kind: "name.setRange", name: "BrowserData", sheetId, ...range},
    {kind: "table.create", sheetId, name: "BrowserTable", ...range, hasHeaders: true},
    {kind: "filter.set", target: {kind: "table", sheetId, tableId}, criteria: {0: {type: "equals", value: "Browser XLSX"}}},
    {kind: "table.sort", tableId, keys: [{kind: "value", col: 1, order: "desc"}]},
    {kind: "outline.create", sheetId, axis: "row", start: 2, end: 3, collapsed: true},
    {kind: "outline.create", sheetId, axis: "column", start: 2, end: 3, collapsed: false},
    {kind: "conditionalFormat.create", sheetId, definition: {ranges: [{start: {row: 1, col: 1}, end: {row: 1, col: 1}}], condition: {type: "cellValue", operator: "greaterThan", value: 2}, format: {bgColor: "#dcfce7"}}},
    {kind: "conditionalFormat.create", sheetId, definition: {ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}], condition: {type: "text", operator: "equalTo", value: "Browser XLSX"}, format: {bold: true}}},
    {kind: "conditionalFormat.create", sheetId, definition: {ranges: [{start: {row: 1, col: 1}, end: {row: 1, col: 1}}], condition: dataBar, format: {}}},
    {kind: "sheet.setPrintSettings", sheetId, settings: {...DEFAULT_WORKSHEET_PRINT_SETTINGS, orientation: "landscape", scaling: {kind: "fit-width"}, printGridlines: true, printArea: [range]}},
    {kind: "cells.format", sheetId, writes: [{row: 1, col: 0, format: {wrapStyle: "clip"}}]},
  ];
  const runtime = createWorkbookRuntime({rows: 40, cols: 12}, error => {throw error;}); let bytes: Uint8Array;
  try {for (const command of commands) expect((await runtime.execute(command)).status).toBe("committed"); bytes = (await new RuntimeMsheetFormatAdapter({}).export(runtime.snapshot().document())).bytes;}
  finally {runtime.dispose();}
  await view.evaluate(`(() => {const input = document.querySelector('[data-testid="workbook-open-file"]'), files = new DataTransfer();
    files.items.add(new File([new Uint8Array(${JSON.stringify([...bytes])})], 'Workbook semantics.msheet')); input.files = files.files; input.dispatchEvent(new Event('change', {bubbles: true}));})()`);
  await ui.wait(`document.querySelector('[data-testid="workbook-name"]')?.textContent`, "Workbook semantics"); await ui.saved();
  await view.evaluate(`(() => {window.__semanticsDownloads = []; const urls = new Map(), create = URL.createObjectURL, click = HTMLAnchorElement.prototype.click;
    URL.createObjectURL = blob => {const url = create(blob); urls.set(url, blob); return url;};
    HTMLAnchorElement.prototype.click = function() {if (this.download && urls.has(this.href)) {window.__semanticsDownloads.push({blob: urls.get(this.href), name: this.download}); return;} return click.call(this);};})()`);
  await view.click('[aria-controls="app-menu-file"]'); await ui.wait(`!!document.querySelector('[data-testid="app-menu-submenu-file-download"]')`);
  await view.click('[data-testid="app-menu-submenu-file-download"]'); await ui.wait(`!!document.querySelector('[data-command-id="file-download-xlsx"]')`);
  await view.click('[data-command-id="file-download-xlsx"]'); await ui.wait(`window.__semanticsDownloads.length`, "1");
  expect(await view.evaluate(`(async () => {const entry = window.__semanticsDownloads[0], bytes = new Uint8Array(await entry.blob.arrayBuffer());
    return {name: entry.name, mimeType: entry.blob.type, zip: String.fromCharCode(bytes[0], bytes[1])};})()`)).toEqual({name: "Workbook semantics.xlsx", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", zip: "PK"});
  await ui.wait(`document.querySelector('[data-testid="workbook-file-warnings"] summary')?.textContent.includes('1 compatibility warning')`);
  await view.click('[data-testid="workbook-file-warnings"] summary');
  await ui.wait(`document.querySelector('[data-testid="workbook-file-warnings"] li')?.textContent.trim()`, "Sheet1: Clip text behavior is exported as ordinary unwrapped text.");
  await view.evaluate(`document.dispatchEvent(new KeyboardEvent('keydown', {key: 'n', ctrlKey: true, bubbles: true, cancelable: true}))`); await ui.value(""); await ui.saved();
  await view.evaluate(`(() => {const input = document.querySelector('[data-testid="workbook-open-file"]'), files = new DataTransfer();
    files.items.add(new File([window.__semanticsDownloads[0].blob], 'Browser roundtrip.xlsx')); input.files = files.files; input.dispatchEvent(new Event('change', {bubbles: true}));})()`);
  await ui.wait(`document.querySelector('[data-testid="workbook-name"]')?.textContent`, "Browser roundtrip"); await ui.saved();
  const after = await ui.document(), sheet = after.sheets[after.sheetOrder[0]!]!, table = Object.values(after.tables)[0]!;
  expect(await ui.cell(1, 0)).toMatchObject({input: "Browser XLSX"}); expect(await ui.cell(1, 1)).toMatchObject({input: "=1+2", value: {kind: "number", value: 3}});
  expect(Object.values(after.namedRanges)).toEqual([expect.objectContaining({name: "BrowserData", start: range.start, end: range.end})]);
  expect(sheet.tabColor).toBe("#7c3aed"); expect(sheet.rowGroups).toEqual([expect.objectContaining({start: 2, end: 3, collapsed: true})]);
  expect(sheet.columnGroups).toEqual([expect.objectContaining({start: 2, end: 3, collapsed: false})]);
  expect(sheet.printSettings).toMatchObject({orientation: "landscape", scaling: {kind: "fit-width"}, printGridlines: true, printArea: [range]});
  expect(sheet.conditionalFormats).toHaveLength(3); expect(sheet.conditionalFormats?.find(rule => rule.condition.type === "dataBar")?.condition).toEqual(dataBar);
  expect(sheet.conditionalFormats?.find(rule => rule.condition.type === "cellValue")).toMatchObject({ranges: [{start: {row: 1, col: 1}, end: {row: 1, col: 1}}], condition: {type: "cellValue", operator: "greaterThan", value: 2}, format: {bgColor: "#dcfce7"}});
  expect(sheet.conditionalFormats?.find(rule => rule.condition.type === "text")).toMatchObject({ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}], condition: {type: "text", operator: "equalTo", value: "Browser XLSX"}, format: {bold: true}});
  expect(table).toMatchObject({name: "BrowserTable", filter: {criteria: {0: {type: "equals", value: "Browser XLSX"}}, sort: {kind: "value", col: 1, order: "desc"}}});
  await view.evaluate(`(() => {window.__semanticsGrid = document.querySelector('[data-testid="workbook-grid"]'); const input = document.querySelector('[data-testid="workbook-open-file"]'), files = new DataTransfer();
    files.items.add(new File(['broken'], 'broken.xlsx')); input.files = files.files; input.dispatchEvent(new Event('change', {bubbles: true}));})()`);
  await ui.wait(`!!document.querySelector('[role="alert"]')`); expect(await view.evaluate(`window.__semanticsGrid === document.querySelector('[data-testid="workbook-grid"]')`)).toBe(true);
  expect(await ui.document()).toEqual(after); await view.navigate(origin); await ui.wait(`!!document.querySelector('${ui.grid}')`); expect(await ui.document()).toEqual(after);
}

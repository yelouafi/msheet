import {expect} from "bun:test";
import {createWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {openWorkbookBrowser} from "./workbook-browser";
import {runMenuCommand} from "./workbook-test-controls";
let fixtureIndex = 0;
async function fixture(view: Bun.WebView, origin: string, commands: readonly WorkbookCommand[]) {
  const ui = await openWorkbookBrowser(view, origin), name = `Print controls ${++fixtureIndex}`;
  const runtime = createWorkbookRuntime({rows: 100, cols: 20}, error => {throw error;});
  let bytes: Uint8Array;
  try {
    await runtime.execute({kind: "workbook.setSettings", settings: {workbookName: name}});
    for (const command of commands) expect((await runtime.execute(command)).status).toBe("committed");
    bytes = (await new RuntimeMsheetFormatAdapter({}).export(runtime.snapshot().document())).bytes;
  } finally {runtime.dispose();}
  await view.evaluate(`(() => {const data = new DataTransfer(); data.items.add(new File([new Uint8Array(${JSON.stringify([...bytes])})], 'Print controls.msheet'));
    const input = document.querySelector('[data-testid="workbook-open-file"]'); input.files = data.files; input.dispatchEvent(new Event('change', {bubbles: true}));})()`);
  await ui.wait(`document.querySelector('[data-testid="workbook-name"]')?.textContent`, name); await ui.saved();
  const ready = () => ui.wait(`document.querySelector('[data-testid="print-preview"]')?.getAttribute('aria-busy')`, "false");
  const open = async () => {await view.evaluate(`(() => {const grid = document.querySelector('${ui.grid}'); grid.focus(); grid.dispatchEvent(new KeyboardEvent('keydown', {key: 'p', ctrlKey: true, bubbles: true, cancelable: true}));})()`); await ready();};
  const click = async (id: string) => {await ready(); await view.evaluate(`document.querySelector('[data-testid="${id}"]').scrollIntoView({block: 'center'})`); await view.click(`[data-testid="${id}"]`); await ready();};
  const select = async (id: string, value: string) => {await ready(); await view.evaluate(`(() => {const input = document.querySelector('[data-testid="${id}"]'); input.value = ${JSON.stringify(value)}; input.dispatchEvent(new Event('change', {bubbles: true}));})()`); await ready();};
  return {...ui, ready, open, click, select};
}
export async function exercisePrintSetup(view: Bun.WebView, origin: string) {
  const sheetId = "sheet-1", ui = await fixture(view, origin, [
    {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Quarter"}, {row: 0, col: 1, input: "Summary"}, {row: 1, col: 0, input: "Q1"}, {row: 1, col: 1, input: "1250"}, {row: 10, col: 10, input: "Outside print area"}]},
    {kind: "cells.merge", sheetId, range: {start: {row: 0, col: 1}, end: {row: 0, col: 2}}, mode: "all", coveredContent: "reject"},
    {kind: "cells.borders", sheetId, writes: [{row: 0, col: 1, side: "left", style: {color: "#000000", width: 1, lineStyle: "solid"}}, {row: 0, col: 2, side: "right", style: {color: "#000000", width: 1, lineStyle: "solid"}}, ...[1, 2].flatMap(col => (["top", "bottom"] as const).map(side => ({row: 0, col, side, style: {color: "#000000", width: 1, lineStyle: "solid" as const}})))]},
    {kind: "conditionalFormat.create", sheetId, definition: {ranges: [{start: {row: 1, col: 1}, end: {row: 1, col: 1}}], condition: {type: "cellValue", operator: "greaterThan", value: 1000}, format: {bgColor: "#fef3c7", textColor: "#92400e", bold: true}}},
  ]);
  const menu = async (submenu: string, command: string) => {
    await view.click('[aria-controls="app-menu-file"]');
    for (const id of ["page-setup", submenu]) {await ui.wait(`!!document.querySelector('[data-testid="app-menu-submenu-file-${id}"]')`); await view.click(`[data-testid="app-menu-submenu-file-${id}"]`);}
    await ui.wait(`!!document.querySelector('[data-command-id="${command}"]')`); await view.click(`[data-command-id="${command}"]`);
  };
  await ui.goTo("A1:C2"); await menu("print-area", "set-print-area-from-selection");
  await ui.goTo("A1"); await menu("repeat-titles", "set-repeat-title-rows"); await menu("repeat-titles", "set-repeat-title-columns");
  await ui.goTo("B2"); await menu("page-breaks", "add-row-page-break"); await menu("page-breaks", "add-column-page-break");
  expect((await ui.document()).sheets[sheetId].printSettings).toMatchObject({printArea: [{start: {row: 0, col: 0}, end: {row: 1, col: 2}}], repeatRows: {start: 0, end: 0}, repeatColumns: {start: 0, end: 0}, manualRowBreaks: [1], manualColumnBreaks: [1]});
  await ui.open();
  await view.evaluate(`window.print = () => {window.__printInvoked = true;}`); await ui.click("print-browser-button"); await ui.wait(`window.__printInvoked === true`);
  await ui.wait(`document.querySelectorAll('[data-testid="print-preview-page"]').length`, "4");
  const text = (id: string, expected: string) => ui.wait(`document.querySelector('[data-testid="${id}"]')?.textContent.trim()`, expected);
  await text("print-area-reference", "A1:C2"); await text("repeat-title-rows-reference", "1"); await text("repeat-title-columns-reference", "A");
  await ui.wait(`!document.querySelector('[data-testid="print-preview"]').textContent.includes('Outside print area')`);
  await ui.wait(`document.querySelectorAll('[data-testid="manual-page-break-indicator"]').length`, "4");
  const quarters = () => `Array.from(document.querySelectorAll('[data-testid="print-preview-page"]')).filter(page => page.textContent.includes('Quarter')).length`;
  await ui.wait(quarters(), "4"); await ui.wait(`document.querySelectorAll('[data-merged="true"]').length`, "2");
  await ui.wait(`document.querySelector('[data-merged="true"]')?.textContent.trim()`, "Summary");
  await ui.wait(`document.querySelectorAll('[data-testid="print-border"]').length > 0`);
  await ui.wait(`(() => {const cell = document.querySelector('[data-testid="print-cell"][data-row="1"][data-col="1"]'); return cell && getComputedStyle(cell).backgroundColor;})()`, "rgb(254, 243, 199)");
  await ui.select("header-left-field-kind", "text"); await ui.wait(`!!document.querySelector('[data-testid="header-left-custom-text"]')`);
  await ui.ready();
  await view.evaluate(`(() => {const input = document.querySelector('[data-testid="header-left-custom-text"]'); input.focus(); Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, 'Quarterly report'); input.dispatchEvent(new Event('input', {bubbles: true}));})()`);
  await view.evaluate(`document.querySelector('[data-testid="header-left-custom-text"]').blur()`);
  await ui.ready();
  await ui.select("footer-center-field-kind", "page-number");
  await ui.wait(`Array.from(document.querySelectorAll('[data-testid="print-header-left"]')).map(node => node.textContent.trim()).join(',')`, "Quarterly report,Quarterly report,Quarterly report,Quarterly report");
  await ui.wait(`Array.from(document.querySelectorAll('[data-testid="print-footer-center"]')).map(node => node.textContent.trim()).join(',')`, "1,2,3,4");
  await ui.click("header-footer-clear"); await ui.wait(`document.querySelectorAll('[data-testid^="print-header-"], [data-testid^="print-footer-"]').length`, "0");
  await ui.click("repeat-titles-clear"); await ui.wait(quarters(), "1");
  await ui.click("print-area-clear"); await ui.wait(`document.querySelector('[data-testid="print-preview"]').textContent.includes('Outside print area')`);
  await ui.click("manual-page-breaks-clear"); await ui.wait(`document.querySelectorAll('[data-testid="manual-page-break-indicator"]').length`, "0");
  await ui.select("print-orientation", "landscape"); await ui.wait(`document.querySelector('[data-testid="print-preview-page"]')?.dataset.paperWidthMm`, "297");
  await ui.click("print-gridlines"); await ui.click("print-headings"); await ui.ready();
  const after = await ui.document(); expect(after.sheets[sheetId].printSettings).toMatchObject({orientation: "landscape", printGridlines: true, printHeadings: true});
  await view.navigate(origin); await ui.wait(`!!document.querySelector('${ui.grid}')`); expect(await ui.document()).toEqual(after);
  await ui.open(); await ui.wait(`document.querySelector('[data-testid="print-preview-page"]')?.dataset.paperWidthMm`, "297");
  await text("repeat-title-rows-reference", "None"); await text("repeat-title-columns-reference", "None");
}

export async function exerciseFrozenPrintFocus(view: Bun.WebView, origin: string) {
  const ui = await fixture(view, origin, [{kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Frozen header"}, {row: 1, col: 1, input: "Printable body"}]}]);
  await ui.goTo("B2");
  await runMenuCommand(view, "view-freeze-panes");
  const before = await ui.document(); expect(before.sheets["sheet-1"]).toMatchObject({frozenRows: 1, frozenColumns: 1});
  await ui.open(); await ui.wait(`document.activeElement?.getAttribute('aria-label')`, "Close print preview");
  for (const value of ["Frozen header", "Printable body"]) await ui.wait(`Array.from(document.querySelectorAll('[data-testid="print-cell-text"] span')).filter(entry => entry.textContent.trim() === ${JSON.stringify(value)}).length`, "1");
  for (const id of ["repeat-title-rows-reference", "repeat-title-columns-reference"]) await ui.wait(`document.querySelector('[data-testid="${id}"]')?.textContent.trim()`, "None");
  await view.evaluate(`(() => {const controls = document.querySelector('[data-testid="print-preview"]').querySelectorAll('button:not([disabled]), input:not([disabled]), select:not([disabled]), textarea:not([disabled])'); controls[controls.length - 1].focus();})()`);
  await ui.key("Tab"); await ui.wait(`document.activeElement?.getAttribute('aria-label')`, "Close print preview");
  await ui.key("Escape"); await ui.wait(`!document.querySelector('[data-testid="print-preview"]')`);
  await ui.wait(`document.activeElement?.getAttribute('data-testid')`, "workbook-grid"); expect(await ui.document()).toEqual(before);
}

export async function exercisePrintTableText(view: Bun.WebView, origin: string) {
  const sheetId = "sheet-1", ui = await fixture(view, origin, [
    {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Region"}, {row: 0, col: 1, input: "Amount"}, {row: 1, col: 0, input: "North"}, {row: 1, col: 1, input: "1250"},
      {row: 3, col: 0, input: "A long value that overflows"}, {row: 3, col: 3, input: "Blocker"}, {row: 4, col: 0, input: "A long clipped value"}, {row: 5, col: 0, input: "A long wrapped value"}]},
    {kind: "table.create", sheetId, name: "PrintTable", start: {row: 0, col: 0}, end: {row: 1, col: 1}, hasHeaders: true},
    {kind: "cells.format", sheetId, writes: [{row: 4, col: 0, format: {wrapStyle: "clip"}}, {row: 5, col: 0, format: {wrapStyle: "wrap"}}]},
  ]);
  const before = await ui.document(); await ui.open();
  const textClip = (text: string) => `Array.from(document.querySelectorAll('[data-testid="print-cell-text-clip"]')).find(entry => entry.textContent.trim() === ${JSON.stringify(text)})`;
  const cell = (text: string) => `(() => {const clip = ${textClip(text)}; return clip && Array.from(clip.closest('[data-testid="print-preview-page"]').querySelectorAll('[data-testid="print-cell"]')).find(entry => entry.dataset.row === clip.dataset.row && entry.dataset.col === clip.dataset.col);})()`;
  await ui.wait(`(() => {const cell = ${cell("Region")}; return cell?.getAttribute('data-structured-style') + ':' + (cell && getComputedStyle(cell).backgroundColor);})()`, "table:rgb(31, 95, 122)");
  await ui.wait(`(() => {const cell = ${cell("A long value that overflows")}, clip = ${textClip("A long value that overflows")}; return !!clip && parseFloat(clip.style.width) > parseFloat(cell.style.width);})()`);
  await ui.wait(`(${cell("A long clipped value")})?.getAttribute('data-wrap-style')`, "clip");
  await ui.wait(`(() => {const cell = ${cell("A long clipped value")}, clip = ${textClip("A long clipped value")}; return !!clip && parseFloat(clip.style.width) === parseFloat(cell.style.width);})()`);
  await ui.wait(`(${cell("A long wrapped value")})?.getAttribute('data-wrap-style')`, "wrap");
  await ui.wait(`getComputedStyle((${textClip("A long wrapped value")}).querySelector('[data-testid="print-cell-text"] span')).whiteSpace`, "pre-wrap");
  expect(await ui.document()).toEqual(before);
}

export async function exercisePrintConditionalGraphics(view: Bun.WebView, origin: string) {
  const sheetId = "sheet-1", ui = await fixture(view, origin, [
    {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "-100"}, {row: 0, col: 1, input: "200"}, {row: 1, col: 0, input: "10"}, {row: 1, col: 1, input: "90"}]},
    {kind: "conditionalFormat.create", sheetId, definition: {ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 1}}], condition: {type: "dataBar", color: "#2563eb", negativeColor: "#dc2626", axisColor: "#111827", showValue: false}, format: {}}},
    {kind: "conditionalFormat.create", sheetId, definition: {ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 1}}], condition: {type: "iconSet", iconSet: "3TrafficLights2", thresholds: [{type: "number", value: 33}, {type: "number", value: 67}], showValue: false}, format: {}}},
  ]);
  const before = await ui.document(); await ui.open();
  for (const id of ["print-data-bar", "print-data-bar-axis", "print-icon-set"]) await ui.wait(`document.querySelectorAll('[data-testid="${id}"]').length`, "2");
  await ui.wait(`Array.from(document.querySelectorAll('[data-testid="print-icon-set"]')).map(node => node.dataset.iconDirection).sort().join(',')`, "down,up");
  await ui.wait(`Array.from(document.querySelectorAll('[data-testid="print-data-bar"]')).map(node => node.dataset.direction).sort().join(',')`, "negative,positive");
  await ui.wait(`Array.from(document.querySelectorAll('[data-testid="print-data-bar"]')).map(node => getComputedStyle(node).backgroundColor).sort().join(',')`, "rgb(220, 38, 38),rgb(37, 99, 235)");
  await ui.wait(`(() => {const texts = Array.from(document.querySelectorAll('[data-testid="print-cell-text"]')).map(node => node.textContent.trim()); return ['-100', '200', '10', '90'].every(value => !texts.includes(value));})()`);
  await Bun.write(new URL("../../../../.tmp/print-conditional-preview.png", import.meta.url), await view.screenshot({format: "png"}));
  expect(await ui.document()).toEqual(before);
}

export async function exercisePrintChartSlicer(view: Bun.WebView, origin: string) {
  const sheetId = "sheet-1", range = {start: {row: 0, col: 0}, end: {row: 2, col: 1}};
  const ui = await fixture(view, origin, [
    {kind: "cells.write", sheetId, writes: [["Month", "Sales"], ["Jan", "100"], ["Feb", "200"]].flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))},
    {kind: "chart.create", definition: {sheetId, name: "Sales chart", zIndex: 0, anchor: {cell: {row: 4, col: 0}, offsetX: 0, offsetY: 0, width: 300, height: 180}, chart: {source: {kind: "range", sheetId, range, orientation: "columns"}}}},
    {kind: "pivot.create", name: "Sales report", sheetId, anchor: {row: 12, col: 0}, source: {kind: "range", sheetId, range, fieldIds: ["month", "sales"], refreshPolicy: "manual"},
      definition: {rowFieldIds: ["month"], columnFieldIds: [], filters: [], measures: [{id: "sales-sum", sourceFieldId: "sales", caption: "Sum of Sales", summarizeBy: "sum"}]}},
    {kind: "slicer.create", definition: {sheetId, name: "Month slicer", zIndex: 1, anchor: {cell: {row: 8, col: 3}, offsetX: 0, offsetY: 0, width: 180, height: 120}, slicer: {sourceId: "pivot-source-1", fieldId: "month", pivotTableIds: ["pivot-1"]}}},
  ]);
  const before = await ui.document(); await ui.open();
  await ui.wait(`!!document.querySelector('[data-testid="print-sheet-object"][data-object-kind="chart"] [data-chart-kind="column"]')`);
  await ui.wait(`document.querySelectorAll('[data-testid="print-sheet-object"] [data-testid^="chart-bar-"]').length > 0`);
  await ui.wait(`document.querySelectorAll('[data-testid="print-unsupported-object"]').length`, "1");
  await ui.wait(`!!document.querySelector('[data-testid="print-warning"][data-warning-kind="unsupported-sheet-object"]')`);
  await ui.wait(`document.querySelector('[data-testid="print-warnings"]')?.textContent.includes('cannot be printed yet')`);
  await Bun.write(new URL("../../../../.tmp/print-chart-slicer-preview.png", import.meta.url), await view.screenshot({format: "png"}));
  expect(await ui.document()).toEqual(before);
}

export async function exercisePrintPivotPalette(view: Bun.WebView, origin: string) {
  const sheetId = "sheet-1", ui = await fixture(view, origin, [
    {kind: "cells.write", sheetId, writes: [["Region", "Units", "Sales"], ["East", "2", "20"], ["West", "3", "30"]].flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))},
    {kind: "pivot.createOnNewSheet", name: "Regional totals", sheetName: "Printed Pivot", source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 2}}, fieldIds: ["region", "units", "sales"], refreshPolicy: "manual"},
      definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: [{id: "units-sum", sourceFieldId: "units", caption: "Sum of Units", summarizeBy: "sum"}, {id: "sales-sum", sourceFieldId: "sales", caption: "Sum of Sales", summarizeBy: "sum"}],
        style: {styleId: "lightGreen", showRowHeaders: true, showColumnHeaders: true, bandedRows: false, bandedColumns: false}}},
  ]);
  await view.evaluate(`Array.from(document.querySelectorAll('[data-testid="workbook-sheet-tabs"] [role="tab"]')).find(tab => tab.textContent.trim() === 'Printed Pivot').click()`);
  await ui.wait(`document.querySelector('[data-testid="workbook-sheet-tabs"] [role="tab"][aria-selected="true"]')?.textContent.trim()`, "Printed Pivot");
  const before = await ui.document(); await ui.open();
  await ui.wait(`document.querySelectorAll('[data-structured-style="pivot-table"]').length > 0`);
  await ui.wait(`(() => {const clip = Array.from(document.querySelectorAll('[data-testid="print-cell-text-clip"]')).find(entry => entry.textContent.trim() === 'Sum of Units'); const cell = clip && Array.from(document.querySelectorAll('[data-testid="print-cell"]')).find(entry => entry.dataset.row === clip.dataset.row && entry.dataset.col === clip.dataset.col); return cell && getComputedStyle(cell).backgroundColor;})()`, "rgb(217, 234, 211)");
  for (const value of ["East", "West", "Sum of Sales", "5", "50"]) await ui.wait(`Array.from(document.querySelectorAll('[data-testid="print-cell-text"]')).some(entry => entry.textContent.trim() === ${JSON.stringify(value)})`);
  await Bun.write(new URL("../../../../.tmp/print-pivot-palette-preview.png", import.meta.url), await view.screenshot({format: "png"}));
  expect(await ui.document()).toEqual(before);
}

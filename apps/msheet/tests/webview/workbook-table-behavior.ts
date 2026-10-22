import {expect} from "bun:test";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {parseDelimitedText} from "@msheet/core/delimited-text";
import {DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT} from "@msheet/core/spreadsheet-defaults";
import {openWorkbookBrowser} from "./workbook-browser";
import {runMenuCommand, waitForMenuCommandEnabled} from "./workbook-test-controls";

type Browser = Awaited<ReturnType<typeof openWorkbookBrowser>>;
const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
const tableId = "table-1", sheetId = "sheet-1";

async function fixture(view: Bun.WebView, origin: string, rows: string[][], configure: WorkbookCommand[] = []) {
  const ui = await openWorkbookBrowser(view, origin), runtime = createWorkbookRuntime(options, error => {throw error;});
  let bytes: Uint8Array;
  try {
    for (const command of [
      {kind: "cells.write", sheetId, writes: rows.flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))},
      {kind: "table.create", sheetId, name: "Table1", start: {row: 0, col: 0}, end: {row: rows.length - 1, col: rows[0]!.length - 1}, hasHeaders: true},
      ...configure,
    ] as WorkbookCommand[]) expect((await runtime.execute(command)).status).toBe("committed");
    bytes = (await new RuntimeMsheetFormatAdapter(options).export(runtime.snapshot().document())).bytes;
  } finally {runtime.dispose();}
  await view.evaluate(`(() => {const data = new DataTransfer(); data.items.add(new File([new Uint8Array(${JSON.stringify([...bytes])})], 'Table.msheet'));
    const input = document.querySelector('[data-testid="workbook-open-file"]'); input.files = data.files; input.dispatchEvent(new Event('change', {bubbles: true}));})()`);
  await ui.value(rows[0]![0]!); await ui.saved(); return ui;
}
async function read(ui: Browser) {
  const document = await ui.document(), loaded = loadWorkbookRuntime(document, options, error => {throw error;});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    const snapshot = loaded.runtime.snapshot(), table = Object.values(snapshot.tables)[0];
    const cells = Object.fromEntries(snapshot.cells(sheetId, {start: {row: 0, col: 0}, end: {row: 8, col: 6}}).map(entry => [`${entry.row}:${entry.col}`, entry.cell]));
    return {document, table, cells, filteredRows: snapshot.sheet(sheetId).filteredRows};
  } finally {loaded.runtime.dispose();}
}
async function clickControl(view: Bun.WebView, ui: Browser, selector: string) {
  const owner = await view.evaluate(`document.querySelector('${selector}')?.closest('[hidden]')?.closest('[role="toolbar"]')?.getAttribute('data-testid') ?? null`);
  if (typeof owner === "string") await view.evaluate(`document.querySelector('[data-testid="${owner}"] button[aria-label="More tools"]').click()`);
  await ui.wait(`(() => {const node = document.querySelector('${selector}'); return !!node && !node.disabled && node.getBoundingClientRect().width > 0;})()`);
  await view.click(selector);
}
async function history(view: Bun.WebView, ui: Browser, before: Awaited<ReturnType<Browser["document"]>>, after: Awaited<ReturnType<Browser["document"]>>) {
  await clickControl(view, ui, '[data-testid="workbook-command-toolbar"] button[aria-label="Undo"]'); await ui.saved(); expect(await ui.document()).toEqual(before);
  await clickControl(view, ui, '[data-testid="workbook-command-toolbar"] button[aria-label="Redo"]'); await ui.saved(); expect(await ui.document()).toEqual(after);
}
async function nameBox(ui: Browser, label: string) {await ui.wait(`document.querySelector('[data-testid="active-cell-label"]')?.value`, label);}
async function focus(view: Bun.WebView, ui: Browser) {await view.evaluate(`document.querySelector('${ui.grid}').focus()`);}
async function openCreate(view: Bun.WebView, ui: Browser) {
  await view.evaluate(`(() => {const toolbar = document.querySelector('[data-testid="workbook-formatting-toolbar"]'); const button = Array.from(toolbar.querySelectorAll('button')).find(button => (button.textContent.trim() === 'Create table' || button.getAttribute('aria-label') === 'Create table')); if (!button) throw Error('Missing Create table'); if (button.closest('[hidden]')) toolbar.querySelector('button[aria-label="More tools"]').click();})()`);
  await view.evaluate(`Array.from(document.querySelectorAll('[data-testid="workbook-formatting-toolbar"] button')).find(button => (button.textContent.trim() === 'Create table' || button.getAttribute('aria-label') === 'Create table')).click()`);
  await ui.wait(`!!document.querySelector('[data-testid="workbook-create-table-range"]')`);
}
async function copied(view: Bun.WebView, ui: Browser) {
  const text = await view.evaluate(`(() => {const data = new DataTransfer(); document.querySelector('${ui.grid}').dispatchEvent(new ClipboardEvent('copy', {clipboardData: data, bubbles: true, cancelable: true})); return data.getData('text/plain');})()`);
  return parseDelimitedText(String(text), {delimiter: "\t"});
}

export async function exerciseCreateTable(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin); await ui.paste("Product\tQty\nTea\t3"); await ui.value("Product"); await ui.goTo("B2");
  const before = await ui.document(); await openCreate(view, ui);
  await ui.wait(`document.querySelector('[data-testid="workbook-create-table-range"]')?.value`, "=$A$1:$B$2");
  await view.click('[role="dialog"] button[type="submit"]'); await ui.wait(`!document.querySelector('[role="dialog"]')`);
  await nameBox(ui, "A1:B2"); await ui.value("Product"); await ui.wait(`document.activeElement?.getAttribute('data-testid')`, "workbook-grid");
  expect(await copied(view, ui)).toEqual([["Product", "Qty"], ["Tea", "3"]]);
  const result = await read(ui);
  expect(result.table).toMatchObject({name: "Table1", hasHeaders: true, range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}});
  expect(result.table.columns.map(column => column.name)).toEqual(["Product", "Qty"]);
  await ui.wait(`(() => {const canvas = document.querySelector('[data-testid="grid-viewport-canvas"]'), button = document.querySelector('[data-testid="workbook-table-filter-0"]');
    if (!canvas || !button) return false; const cell = canvas.getBoundingClientRect(), rect = button.getBoundingClientRect();
    return Math.abs(rect.right - (cell.left + 50 + ${DEFAULT_COL_WIDTH} - 1)) <= 1
      && Math.abs((rect.top + rect.bottom) / 2 - (cell.top + 24 + ${DEFAULT_ROW_HEIGHT} / 2)) <= 1;})()`);
  await history(view, ui, before, result.document);
}

export async function exerciseTableTotals(view: Bun.WebView, origin: string) {
  const ui = await fixture(view, origin, [["Product", "Qty"], ["Tea", "3"], ["Coffee", "7"]]);
  const before = await ui.document();
  await runMenuCommand(view, "table-options");
  await ui.wait(`!!document.querySelector('[data-testid="workbook-table-design-panel"]')`);
  expect(await view.evaluate(`(() => {const label = Array.from(document.querySelectorAll('[data-testid="workbook-table-design-panel"] label')).find(node => node.textContent.trim() === 'Total row');
    const text = Array.from(label.querySelectorAll('span')).find(node => node.textContent.trim() === 'Total row');
    const range = document.createRange(); range.selectNodeContents(text); const rects = range.getClientRects(); return rects.length === 1 && rects[0].width > 0;})()`)).toBe(true);
  await view.evaluate(`Array.from(document.querySelectorAll('[data-testid="workbook-table-design-panel"] label')).find(node => node.textContent.trim() === 'Total row').querySelector('input').click()`);
  await ui.saved(); const totals = await read(ui);
  expect(totals.table.showTotals).toBe(true); expect(totals.cells['3:0']?.input).toBe("Total");
  // Close the table design panel (it returns focus to the grid).
  await view.click('[data-testid="workbook-table-design-panel"] button[aria-label="Close inspector"]');
  await ui.wait(`!document.querySelector('[data-testid="workbook-table-design-panel"]')`);
  await history(view, ui, before, totals.document);
  await ui.goTo("B4");
  const selector = '[data-testid="workbook-table-total-function"]';
  await ui.wait(`document.querySelector('${selector}')?.value`, "none");
  await view.evaluate(`(() => {const select = document.querySelector('${selector}'); select.value = 'average'; select.dispatchEvent(new Event('change', {bubbles: true}));})()`);
  await ui.saved(); const average = await read(ui);
  expect(average.table.columns[1].total).toEqual({function: "average"});
  expect(average.cells['3:1']?.input).toBe("=SUBTOTAL(101,Table1[Qty])");
  expect(average.cells['3:1']?.value).toEqual({kind: "number", value: 5});
  await ui.wait(`document.querySelector('${selector}')?.value`, "average");
  await history(view, ui, totals.document, average.document);
}

export async function exerciseTableEdgeSelection(view: Bun.WebView, origin: string) {
  const ui = await fixture(view, origin, [["Product", "Qty", "Region"], ["Tea", "3", "West"], ["Coffee", "7", "East"]]);
  const before = await ui.document();
  const click = async (x: number, y: number) => {
    await view.evaluate(`(() => {const grid = document.querySelector('${ui.grid}'), rect = grid.getBoundingClientRect();
      const init = {bubbles: true, cancelable: true, pointerId: 1, pointerType: 'mouse', isPrimary: true, button: 0, clientX: rect.left + ${x}, clientY: rect.top + ${y}};
      grid.dispatchEvent(new PointerEvent('pointerdown', {...init, buttons: 1})); grid.dispatchEvent(new PointerEvent('pointerup', init));})()`);
  };
  await click(50 + DEFAULT_COL_WIDTH + 12, 26);
  await nameBox(ui, "B2:B3"); expect(await copied(view, ui)).toEqual([["3"], ["7"]]);
  await click(50 + DEFAULT_COL_WIDTH + 12, 26);
  await nameBox(ui, "B1:B3"); expect(await copied(view, ui)).toEqual([["Qty"], ["3"], ["7"]]);
  await click(52, 24 + DEFAULT_ROW_HEIGHT * 2 + 8);
  await nameBox(ui, "A3:C3"); expect(await copied(view, ui)).toEqual([["Coffee", "7", "East"]]);
  await click(52, 26); await nameBox(ui, "A2:C3");
  await click(52, 26); await nameBox(ui, "A1:C3");
  expect(await ui.document()).toEqual(before);
}

export async function exerciseTableContextEdit(view: Bun.WebView, origin: string) {
  const ui = await fixture(view, origin, [["Product", "Qty"], ["Tea", "3"], ["Coffee", "4"]],
    [{kind: "table.setStyle", tableId, options: {showHeaderRow: false}}]);
  await ui.goTo("B2"); const before = await ui.document();
  await view.evaluate(`(() => {const grid = document.querySelector('${ui.grid}'), rect = grid.getBoundingClientRect();
    grid.dispatchEvent(new MouseEvent('contextmenu', {bubbles: true, cancelable: true, clientX: rect.left + 60 + ${DEFAULT_COL_WIDTH}, clientY: rect.top + 34 + ${DEFAULT_ROW_HEIGHT}}));})()`);
  await ui.wait(`!!document.querySelector('[data-testid="workbook-context-table-trigger"]')`);
  await view.click('[data-testid="workbook-context-table-trigger"]');
  const entry = '[data-testid="workbook-context-table.column.insertBefore"]';
  await ui.wait(`!!document.querySelector('${entry}')`);
  await view.evaluate(`document.querySelector('${entry}').scrollIntoView({block: 'nearest'})`);
  await view.click(entry); await nameBox(ui, "B2:B3");
  await ui.wait(`document.activeElement?.getAttribute('data-testid')`, "workbook-grid");
  const result = await read(ui);
  expect(result.table.columns.map(column => column.name)).toEqual(["Product", "Column2", "Qty"]);
  expect(result.cells["1:2"]?.input).toBe("3");
  expect(result.cells["2:2"]?.input).toBe("4");
  expect(result.cells["1:1"]).toBeUndefined();
  await history(view, ui, before, result.document);
  // Reload restores the local working position: the inserted column stays selected.
  await view.navigate(origin); await nameBox(ui, "B2:B3"); await ui.goTo("A1"); await ui.value("Product");
  expect(await ui.document()).toEqual(result.document);
}

export async function exerciseTableCustomSort(view: Bun.WebView, origin: string) {
  const ui = await fixture(view, origin, [["Region", "Product", "Qty"], ["West", "Tea", "1"], ["East", "Pear", "2"], ["East", "Banana", "5"]],
    [{kind: "cells.write", sheetId, writes: [{row: 2, col: 4, input: "outside"}]}]);
  await ui.goTo("A2"); const before = await ui.document();
  const panel = '[data-testid="workbook-table-design-panel"]';
  await runMenuCommand(view, "table-options");
  await ui.wait(`!!document.querySelector('${panel}')`);
  await view.evaluate(`Array.from(document.querySelectorAll('${panel} button')).find(button => button.textContent.trim() === 'Add Level').click()`);
  await ui.wait(`document.querySelectorAll('${panel} select').length`, "4");
  for (const [selector, text, value] of [[`${panel} select[aria-label="Then by 2"]`, "Qty", null], [`${panel} select[aria-label="Order 2"]`, null, "desc"]])
    await view.evaluate(`(() => {const select = document.querySelector(${JSON.stringify(selector)}); if (!select) throw Error('Missing sort selector'); select.value = ${text ? `Array.from(select.options).find(option => option.textContent === ${JSON.stringify(text)}).value` : JSON.stringify(value)}; select.dispatchEvent(new Event('change', {bubbles: true}));})()`);
  await view.evaluate(`(() => {const button = Array.from(document.querySelectorAll('${panel} button')).find(button => button.textContent.trim() === 'Apply'); button.focus(); button.click();})()`);
  await ui.wait(`document.activeElement?.getAttribute("data-testid")`, "workbook-grid");
  await ui.saved(); const result = await read(ui);
  expect([1, 2, 3].map(row => [0, 1, 2].map(col => result.cells[`${row}:${col}`]?.input))).toEqual([["East", "Banana", "5"], ["East", "Pear", "2"], ["West", "Tea", "1"]]);
  expect(result.cells['2:4']?.input).toBe("outside"); expect(result.table.filter?.sort).toEqual({kind: "value", col: 0, order: "asc"});
  await view.click(`${panel} button[aria-label="Close inspector"]`); await ui.wait(`!document.querySelector('${panel}')`);
  await history(view, ui, before, result.document);
  // Reload restores the local working position: A2 stays active.
  await view.navigate(origin); await nameBox(ui, "A2"); await ui.value("East"); await ui.goTo("A1"); await ui.value("Region");
  expect(await ui.document()).toEqual(result.document);
}

export async function exerciseTableTabEntry(view: Bun.WebView, origin: string) {
  const ui = await fixture(view, origin, [["Product", "Qty", "Amount", "Note"], ["Tea", "2", "", "old"], ["Coffee", "3", "", "draft"]], [
    {kind: "table.setColumnFormula", tableId, columnId: "column_3", formula: "=[@Qty]*2", overridePolicy: "replace"},
    {kind: "table.setTotalsVisible", tableId, visible: true},
    {kind: "table.setColumnTotal", tableId, columnId: "column_3", total: {kind: "aggregate", function: "sum"}},
  ]);
  await ui.goTo("D3"); await focus(view, ui); const before = await ui.document();
  await ui.key("u"); await ui.wait(`document.activeElement?.getAttribute('aria-label')`, "Cell editor"); await view.type("pdated");
  await ui.wait(`document.querySelector('textarea[aria-label="Cell editor"]')?.value`, "updated"); await ui.key("Tab"); await nameBox(ui, "A4");
  await ui.wait(`!document.querySelector('textarea[aria-label="Cell editor"]')`);
  const result = await read(ui); expect(result.table.range).toEqual({start: {row: 0, col: 0}, end: {row: 4, col: 3}});
  expect(result.table.columns[2].calculatedFormula).toBe("=[@Qty]*2");
  expect([result.cells['2:3']?.input, result.cells['3:2']?.input, result.cells['4:0']?.input, result.cells['4:2']?.input]).toEqual(["updated", "=[@Qty]*2", "Total", "=SUBTOTAL(109,Table1[Amount])"]);
  expect(result.cells['4:2']?.value).toEqual({kind: "number", value: 10});
  await history(view, ui, before, result.document);
}

export async function exerciseTableEditFocus(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin); await focus(view, ui);
  await ui.key("v"); await ui.wait(`document.activeElement?.getAttribute('aria-label')`, "Cell editor"); await view.type("alue"); await ui.key("Enter");
  await ui.wait(`document.activeElement?.getAttribute('data-testid')`, "workbook-grid"); await nameBox(ui, "A2");
  await ui.key("ArrowRight"); await nameBox(ui, "B2");
  await ui.key("d"); await ui.wait(`document.activeElement?.getAttribute('aria-label')`, "Cell editor"); await view.type("raft"); await ui.key("Escape");
  await ui.wait(`document.activeElement?.getAttribute('data-testid')`, "workbook-grid"); await ui.key("ArrowDown"); await nameBox(ui, "B3");
  expect(await ui.cell(0, 0)).toMatchObject({input: "value"}); expect(await ui.cell(1, 1)).toBeUndefined();
}

export async function exerciseTableRowPaste(view: Bun.WebView, origin: string) {
  const ui = await fixture(view, origin, [["Product", "Qty", "Price", "Amount"], ["Tea", "2", "5", ""], ["Coffee", "3", "7", ""]], [
    {kind: "table.setColumnFormula", tableId, columnId: "column_4", formula: "=[@Qty]*[@Price]", overridePolicy: "replace"},
    {kind: "filter.set", target: {kind: "table", sheetId, tableId}, criteria: {0: {type: "equals", value: "Tea"}}},
  ]);
  await ui.goTo("A4"); const before = await ui.document(); await ui.paste("Tea\t5\t8\nCake\t6\t9"); await ui.value("Tea"); await nameBox(ui, "A4:C5");
  const result = await read(ui); expect(result.table.range).toEqual({start: {row: 0, col: 0}, end: {row: 4, col: 3}});
  expect(result.table.columns[3].calculatedFormula).toBe("=[@Qty]*[@Price]");
  expect([0, 1, 2, 3].map(col => result.cells[`3:${col}`]?.input)).toEqual(["Tea", "5", "8", "=[@Qty]*[@Price]"]);
  expect(result.cells['4:3']?.input).toBe("=[@Qty]*[@Price]"); expect(result.cells['3:3']?.value).toEqual({kind: "number", value: 40});
  expect(result.cells['4:3']?.value).toEqual({kind: "number", value: 54}); expect(result.filteredRows).toEqual({2: true, 4: true});
  await ui.wait(`!document.querySelector('textarea[aria-label="Cell editor"]')`); await history(view, ui, before, result.document);
}

export async function exerciseTableColumnPaste(view: Bun.WebView, origin: string) {
  const ui = await fixture(view, origin, [["Product", "Amount"], ["Tea", "10"], ["Coffee", "20"]], [
    {kind: "table.setTotalsVisible", tableId, visible: true},
    {kind: "table.setColumnTotal", tableId, columnId: "column_2", total: {kind: "aggregate", function: "sum"}},
  ]);
  await ui.goTo("C1"); const before = await ui.document(); await ui.paste("Tax\n=[@Amount]*0.1"); await ui.value("Tax");
  const result = await read(ui); expect(result.table.range).toEqual({start: {row: 0, col: 0}, end: {row: 3, col: 2}}); expect(result.table.showTotals).toBe(true);
  expect(result.table.columns.map(column => ({name: column.name, formula: column.calculatedFormula ?? null, total: column.total ?? null}))).toEqual([
    {name: "Product", formula: null, total: null}, {name: "Amount", formula: null, total: {function: "sum"}}, {name: "Tax", formula: "=[@Amount]*0.1", total: null},
  ]);
  expect([result.cells['1:2']?.input, result.cells['2:2']?.input, result.cells['3:0']?.input, result.cells['3:1']?.input, result.cells['3:2']?.input ?? null]).toEqual([
    "=[@Amount]*0.1", "=[@Amount]*0.1", "Total", "=SUBTOTAL(109,Table1[Amount])", null,
  ]);
  expect(result.cells['1:2']?.value).toEqual({kind: "number", value: 1}); expect(result.cells['2:2']?.value).toEqual({kind: "number", value: 2});
  expect(result.cells['3:1']?.value).toEqual({kind: "number", value: 30});
  await history(view, ui, before, result.document);
}

export async function exerciseTableReload(view: Bun.WebView, origin: string) {
  const ui = await fixture(view, origin, [["Product", "Qty", "Price", "Amount"], ["Tea", "2", "5", ""], ["Coffee", "3", "7", ""]], [
    {kind: "table.setColumnFormula", tableId, columnId: "column_4", formula: "=[@Qty]*[@Price]", overridePolicy: "replace"},
    {kind: "table.setTotalsVisible", tableId, visible: true},
    {kind: "table.setColumnTotal", tableId, columnId: "column_4", total: {kind: "aggregate", function: "sum"}},
    {kind: "table.setStyle", tableId, options: {bandedRows: false, bandedColumns: true, firstColumn: true, lastColumn: true}},
    {kind: "table.sort", tableId, keys: [{kind: "value", col: 1, order: "desc"}]},
    {kind: "filter.set", target: {kind: "table", sheetId, tableId}, criteria: {0: {type: "equals", value: "Coffee"}}},
  ]);
  const before = await ui.document(); await view.navigate(origin); await ui.value("Product"); const result = await read(ui);
  expect(result.document).toEqual(before); expect(result.table).toMatchObject({name: "Table1", showTotals: true,
    style: {showHeaderRow: true, showFilterButtons: true, bandedRows: false, bandedColumns: true, firstColumn: true, lastColumn: true},
    filter: {criteria: {0: {type: "equals", value: "Coffee"}}, sort: {kind: "value", col: 1, order: "desc"}},
  });
  expect(result.table.columns[3]).toMatchObject({calculatedFormula: "=[@Qty]*[@Price]", total: {function: "sum"}});
  expect([result.cells['1:3']?.input, result.cells['2:3']?.input, result.cells['3:3']?.input]).toEqual(["=[@Qty]*[@Price]", "=[@Qty]*[@Price]", "=SUBTOTAL(109,Table1[Amount])"]);
  expect(result.filteredRows).toEqual({2: true});
  expect(result.cells['3:3']?.value).toEqual({kind: "number", value: 21});
  await waitForMenuCommandEnabled(view, "table-options", true);
  await ui.wait(`!!document.querySelector('[data-testid="workbook-table-filter-0"]')`);
  await ui.wait(`document.querySelector('[data-testid="workbook-table-filter-1"]')?.getAttribute('data-sorted')`, "true");
  await view.click('[data-testid="workbook-table-filter-1"]');
  await ui.wait(`document.querySelector('[data-testid="workbook-table-sort-desc"]')?.getAttribute('aria-pressed')`, "true");
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-table-sort-asc"]').getAttribute('aria-pressed')`)).toBe("false");
  await ui.key("Escape");
}

export const tableScenarios = [
  ["enables a total row and changes its aggregate through the native selector", exerciseTableTotals],
  ["selects table columns, rows and data from their edges", exerciseTableEdgeSelection],
  ["inserts a hidden-header table column through the context menu", exerciseTableContextEdit],
  ["creates a table from the Create Table dialog", exerciseCreateTable],
  ["restores table metadata after a browser reload", exerciseTableReload],
  ["sorts a table with multiple keys from the toolbar controls", exerciseTableCustomSort],
  ["tabs from an edited last table data cell into a new row", exerciseTableTabEntry],
  ["keeps grid keyboard focus after committing and cancelling in-cell edits", exerciseTableEditFocus],
  ["pastes rows below a table through the grid paste path", exerciseTableRowPaste],
  ["pastes a calculated column beside a total-row table", exerciseTableColumnPaste],
] as const;

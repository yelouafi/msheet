import {expect} from "bun:test";
import {createWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {openWorkbookBrowser} from "./workbook-browser";
import {clickButtonOrMenuCommand, runMenuCommand, waitForLazySurfaces} from "./workbook-test-controls";
type Browser = Awaited<ReturnType<typeof openWorkbookBrowser>>;
const tabs = '[data-testid="workbook-sheet-tabs"] [role="tab"]';
const order = `Array.from(document.querySelectorAll('${tabs}')).map(tab => tab.textContent.trim()).join('|')`;
async function button(view: Bun.WebView, label: string, root = "body") {
  // A lazily loaded surface the previous step opened may still be loading.
  await waitForLazySurfaces(view);
  if (await clickButtonOrMenuCommand(view, label, root)) return;
  await view.evaluate(`(() => {const button = Array.from(document.querySelector(${JSON.stringify(root)}).querySelectorAll('button')).find(button => button.textContent.trim() === ${JSON.stringify(label)} || button.getAttribute('aria-label') === ${JSON.stringify(label)});
    if (!button || button.disabled) throw Error('Missing enabled button ' + ${JSON.stringify(label)}); button.click();})()`);
}
async function input(view: Bun.WebView, selector: string, value: string) {
  await view.evaluate(`(() => {const input = document.querySelector(${JSON.stringify(selector)}); Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, ${JSON.stringify(value)}); input.dispatchEvent(new Event('input', {bubbles: true}));})()`);
}
async function sheetMenu(view: Bun.WebView, ui: Browser, name: string) {
  await view.evaluate(`(() => {const tab = Array.from(document.querySelectorAll('${tabs}')).find(tab => tab.textContent.trim() === ${JSON.stringify(name)});
    if (!tab) throw Error('Missing sheet'); const r = tab.getBoundingClientRect(); tab.dispatchEvent(new MouseEvent('contextmenu', {bubbles: true, cancelable: true, clientX: r.left + r.width/2, clientY: r.top + r.height/2}));})()`);
  await ui.wait(`!!document.querySelector('[role="menu"][aria-label="Sheet actions"]')`);
}
async function add(view: Bun.WebView, ui: Browser, count: number) {
  for (let i = 0; i < count; i++) {
    const before = Number(await view.evaluate(`document.querySelectorAll('${tabs}').length`));
    await button(view, "Add sheet"); await ui.wait(`document.querySelectorAll('${tabs}').length`, String(before + 1));
  }
  await ui.saved();
}
async function restore(view: Bun.WebView, ui: Browser, before: Awaited<ReturnType<Browser['document']>>, after: Awaited<ReturnType<Browser['document']>>) {
  await button(view, "Undo", '[data-testid="workbook-command-toolbar"]'); expect(await ui.document()).toEqual(before);
  await button(view, "Redo", '[data-testid="workbook-command-toolbar"]'); expect(await ui.document()).toEqual(after);
}
export async function exerciseNarrowStatusSummary(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin); await ui.paste("10\n20"); await ui.goTo("A1:A2");
  await ui.wait(`document.querySelector('[data-testid="status-primary-summary"]')?.textContent.trim()`, "Sum: 30");
  expect(await view.evaluate(`(() => {const primary = document.querySelector('[data-testid="status-primary-summary"]'), secondary = document.querySelector('[data-status-summary="countNonBlank"]'); return primary.getBoundingClientRect().width > 0 && secondary.getBoundingClientRect().width === 0;})()`)).toBe(true);
  const before = await ui.document(); await view.click('[data-testid="status-primary-summary"]');
  await ui.wait(`document.querySelectorAll('[data-testid="status-calculation-picker"] [role="menuitemradio"]').length`, "6");
  await view.click('[role="menuitemradio"][aria-label="Maximum: 20"]');
  await ui.wait(`document.querySelector('[data-testid="status-primary-summary"]')?.textContent.trim()`, "Maximum: 20");
  expect(await view.evaluate(`JSON.parse(localStorage.getItem('msheet-status-bar-preferences')).primarySummary`)).toBe("maximum");
  expect(await ui.document()).toEqual(before);
  await view.navigate(origin); await ui.wait(`!!document.querySelector('${ui.grid}')`); await ui.goTo("A1:A2");
  await ui.wait(`document.querySelector('[data-testid="status-primary-summary"]')?.textContent.trim()`, "Maximum: 20");
}
export async function exerciseSheetReorder(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin); await add(view, ui, 2); await ui.wait(order, "Sheet1|Sheet2|Sheet3");
  const original = await ui.document(); await sheetMenu(view, ui, "Sheet2"); await button(view, "Move sheet left");
  await ui.wait(order, "Sheet2|Sheet1|Sheet3"); const moved = await ui.document(); await restore(view, ui, original, moved);
  await view.evaluate(`(() => {const buttons = Array.from(document.querySelectorAll('${tabs}')), source = buttons.find(tab => tab.textContent.trim() === 'Sheet1');
    const r = source.getBoundingClientRect(), first = buttons[0].getBoundingClientRect();
    source.dispatchEvent(new PointerEvent('pointerdown', {bubbles: true, cancelable: true, button: 0, buttons: 1, pointerId: 91, pointerType: 'mouse', isPrimary: true, clientX: r.left+r.width/2, clientY: r.top+r.height/2}));
    window.dispatchEvent(new PointerEvent('pointermove', {bubbles: true, buttons: 1, pointerId: 91, pointerType: 'mouse', isPrimary: true, clientX: first.left-8, clientY: first.top+first.height/2}));})()`);
  await ui.wait(`!!document.querySelector('[data-testid="sheet-tab-drop-indicator"]')`);
  await view.evaluate(`(() => {const r = document.querySelector('${tabs}').getBoundingClientRect(); window.dispatchEvent(new PointerEvent('pointerup', {bubbles: true, buttons: 0, pointerId: 91, pointerType: 'mouse', isPrimary: true, clientX: r.left-8, clientY: r.top+r.height/2}));})()`);
  await ui.wait(order, "Sheet1|Sheet2|Sheet3");
  await ui.wait(`document.querySelector('${tabs}[aria-selected="true"]')?.textContent.trim()`, "Sheet3");
  await ui.wait(`document.querySelector('[data-testid="workbook-sheet-feedback"]')?.textContent.includes('Moved Sheet1')`);
  const dragged = await ui.document(); await restore(view, ui, moved, dragged);
  await view.navigate(origin); await ui.wait(order, "Sheet1|Sheet2|Sheet3"); expect(await ui.document()).toEqual(dragged);
}
export async function exerciseSheetCopyMove(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin); await ui.paste("copy me"); await add(view, ui, 1);
  const original = await ui.document(); await sheetMenu(view, ui, "Sheet1"); await button(view, "Duplicate sheet");
  await ui.wait(order, "Sheet1|Sheet1 (2)|Sheet2"); await ui.goTo("A1"); await ui.value("copy me");
  const duplicate = await ui.document(); await restore(view, ui, original, duplicate);
  await sheetMenu(view, ui, "Sheet1"); await button(view, "Move or copy…");
  await ui.wait(`!!document.querySelector('[role="dialog"] select[aria-label="Position"]')`);
  await view.evaluate(`(() => {const input = document.querySelector('[role="dialog"] select'); input.value = ''; input.dispatchEvent(new Event('change', {bubbles: true}));})()`);
  await button(view, "Move", '[role="dialog"]'); await ui.wait(order, "Sheet1 (2)|Sheet2|Sheet1");
  const moved = await ui.document(); await restore(view, ui, duplicate, moved);
  await sheetMenu(view, ui, "Sheet1"); await button(view, "Move or copy…");
  await ui.wait(`!!document.querySelector('[role="dialog"] select')`);
  await view.evaluate(`(() => {const input = document.querySelector('[role="dialog"] select'); input.selectedIndex = 0; input.dispatchEvent(new Event('change', {bubbles: true})); document.querySelector('[role="dialog"] input[type="checkbox"]').click();})()`);
  await button(view, "Copy", '[role="dialog"]'); await ui.wait(order, "Sheet1 (3)|Sheet1 (2)|Sheet2|Sheet1");
  await ui.goTo("A1"); await ui.value("copy me");
  const copied = await ui.document(); await restore(view, ui, moved, copied);
  await view.navigate(origin); await ui.wait(order, "Sheet1 (3)|Sheet1 (2)|Sheet2|Sheet1"); expect(await ui.document()).toEqual(copied);
}
export async function exerciseSheetVisibility(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin); await ui.paste("Retain hidden data"); await add(view, ui, 1);
  const keyboardMenu = async (name: string) => {
    await view.evaluate(`(() => {const tab = Array.from(document.querySelectorAll('${tabs}')).find(tab => tab.textContent.trim() === ${JSON.stringify(name)}); tab.focus(); tab.dispatchEvent(new KeyboardEvent('keydown', {key: 'F10', shiftKey: true, bubbles: true, cancelable: true}));})()`);
    await ui.wait(`document.activeElement?.textContent.trim()`, "Move or copy…");
  };
  await button(view, "Sheet1", '[data-testid="workbook-sheet-tabs"]');
  const before = await ui.document(); await keyboardMenu("Sheet1"); await ui.key("End"); await ui.key("ArrowUp");
  await ui.wait(`document.activeElement?.textContent.trim()`, "Hide sheet"); await ui.key("Enter"); await ui.wait(order, "Sheet2");
  const hidden = await ui.document(); expect(hidden.sheetOrder).toEqual(before.sheetOrder); expect(hidden.sheets[before.sheetOrder[0]!]).toMatchObject({visibility: "hidden"});
  await restore(view, ui, before, hidden);
  await keyboardMenu("Sheet2");
  expect(await view.evaluate(`Array.from(document.querySelectorAll('[role="menuitem"]')).find(button => button.textContent.trim() === 'Hide sheet').disabled`)).toBe(true);
  await ui.key("End"); await ui.wait(`document.activeElement?.textContent.trim()`, "Unhide sheet…"); await ui.key("Enter");
  await ui.wait(`document.activeElement?.getAttribute('data-testid')`, "unhide-sheet-select");
  await view.evaluate(`document.querySelector('[data-testid="unhide-sheet-submit"]').focus()`); await ui.key("Tab");
  await ui.wait(`document.activeElement?.getAttribute('data-testid')`, "unhide-sheet-select");
  await button(view, "Unhide", '[role="dialog"]'); await ui.wait(order, "Sheet1|Sheet2");
  await ui.wait(`document.querySelector('[data-testid="workbook-sheet-feedback"]')?.textContent.includes('Unhidden Sheet1')`);
  const shown = await ui.document(); await restore(view, ui, hidden, shown);
  await view.navigate(origin); await ui.wait(order, "Sheet1|Sheet2"); expect(await ui.document()).toEqual(shown);
  await button(view, "Sheet1", '[data-testid="workbook-sheet-tabs"]'); await ui.goTo("A1"); await ui.value("Retain hidden data");
}
export async function exerciseSheetColors(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin); await ui.paste("Color retained"); const before = await ui.document();
  await sheetMenu(view, ui, "Sheet1"); await button(view, "Tab color…");
  await ui.wait(`!!document.querySelector('[role="dialog"] button[aria-label="Tab color #ffffff"]')`);
  await view.click('[role="dialog"] button[aria-label="Tab color #ffffff"]'); await button(view, "Apply", '[role="dialog"]');
  await ui.wait(`document.querySelector('[data-testid="sheet-tab-color-indicator"]')?.getAttribute('data-color')`, "#ffffff");
  const colored = await ui.document(); expect(colored.sheets[colored.sheetOrder[0]!]).toMatchObject({tabColor: "#ffffff"}); await restore(view, ui, before, colored);
  await add(view, ui, 1); await button(view, "All sheets");
  expect(await view.evaluate(`(() => {const markers = Array.from(document.querySelectorAll('[data-testid="all-sheets-tab-color-marker"]')); return markers.length === 2 && markers[0].getAttribute('data-color') === '#ffffff' && markers[1].getAttribute('data-color') === '' && getComputedStyle(markers[0]).borderTopColor !== getComputedStyle(markers[1]).borderTopColor;})()`)).toBe(true);
  await ui.key("Escape"); await sheetMenu(view, ui, "Sheet1"); await button(view, "Duplicate sheet"); await ui.wait(order, "Sheet1|Sheet1 (2)|Sheet2");
  const copied = await ui.document(); expect(copied.sheetOrder.map(id => copied.sheets[id]!.tabColor ?? "")).toEqual(["#ffffff", "#ffffff", ""]);
  expect(await view.evaluate(`document.querySelectorAll('[data-testid="sheet-tab-color-indicator"]').length`)).toBe(2);
  await view.navigate(origin); await ui.wait(order, "Sheet1|Sheet1 (2)|Sheet2"); expect(await ui.document()).toEqual(copied);
}
export const shellTabScenarios = [
  ["keeps a configurable status summary visible on a narrow viewport", 480, exerciseNarrowStatusSummary],
  ["reorders sheet tabs by command and pointer drag in a real browser", 1440, exerciseSheetReorder],
  ["duplicates and moves or copies sheets in a real browser", 1440, exerciseSheetCopyMove],
  ["hides and recovers worksheets in a real browser", 1440, exerciseSheetVisibility],
  ["sets and preserves worksheet tab colors in a real browser", 1440, exerciseSheetColors],
] as const;

export async function exerciseWorkbookChrome(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin); await ui.paste("Month\tRevenue\nJan\t10");
  await view.click('[data-testid="workbook-name"]'); await input(view, '[data-testid="workbook-name-input"]', "Q3 Planning"); await ui.key("Enter");
  await ui.wait(`document.querySelector('[data-testid="workbook-name"]')?.textContent.trim()`, "Q3 Planning");
  expect((await ui.document()).settings.workbookName).toBe("Q3 Planning");
  await button(view, "Conditional formatting"); await ui.wait(`!!document.querySelector('button[aria-label="Collapse inspector"]')`);
  await button(view, "New rule"); await ui.wait(`!!document.querySelector('input[aria-label="Threshold"]')`);
  await input(view, 'input[aria-label="Threshold"]', "42"); const draftDocument = await ui.document();
  const gridWidth = Number(await view.evaluate(`document.querySelector('[data-testid="workbook-grid-host"]').getBoundingClientRect().width`));
  await view.evaluate(`document.querySelector('[role="separator"][aria-label="Resize inspector"]').focus()`); await ui.key("ArrowLeft");
  await ui.wait(`document.querySelector('[role="separator"][aria-label="Resize inspector"]')?.getAttribute('aria-valuenow')`, "376");
  await ui.wait(`document.querySelector('[data-testid="workbook-grid-host"]').getBoundingClientRect().width`, String(gridWidth - 16));
  expect(await view.evaluate(`localStorage.getItem('msheet-inspector-width')`)).toBe("376");
  await button(view, "Collapse inspector");
  await ui.wait(`!!document.querySelector('button[aria-label="Expand inspector"]')`); await button(view, "Expand inspector");
  await ui.wait(`document.querySelector('input[aria-label="Threshold"]')?.value`, "42");
  expect(await ui.document()).toEqual(draftDocument); await button(view, "Close inspector");
  // The rule draft is Draft + Save: closing waits on it (nothing is dispatched) until it is reverted.
  await ui.wait(`!!document.querySelector('[data-testid="panel-draft-blocked"]')`); await button(view, "Revert");
  await ui.wait(`!document.querySelector('button[aria-label="Collapse inspector"]')`); expect(await ui.document()).toEqual(draftDocument);
  await ui.goTo("A1:B2"); await button(view, "Insert chart");
  await ui.wait(`document.querySelector('[data-inspector-tab="setup"]')?.getAttribute('aria-selected')`, "true");
  await view.click('[data-inspector-tab="customize"]'); await ui.wait(`document.querySelector('[data-inspector-tab="customize"]')?.getAttribute('aria-selected')`, "true");
  expect(await view.evaluate(`document.querySelector('[data-testid="chart-editor-title-toggle"]')?.getBoundingClientRect().height > 0`)).toBe(true);
  await add(view, ui, 1); await ui.wait(`document.querySelector('[data-testid="workbook-sheet-feedback"]')?.textContent.includes('Sheet added')`);
  await add(view, ui, 24);
  await ui.wait(`document.querySelector('button[aria-label="Scroll sheet tabs left"]')?.disabled === false`);
  await button(view, "Scroll sheet tabs left"); await ui.wait(`document.querySelector('button[aria-label="Scroll sheet tabs right"]')?.disabled === false`);
  const after = await ui.document(); expect(after.sheetOrder).toHaveLength(26); expect(Object.keys(after.sheetObjects)).toHaveLength(1);
  await view.navigate(origin); await ui.wait(`document.querySelector('[data-testid="workbook-name"]')?.textContent.trim()`, "Q3 Planning"); expect(await ui.document()).toEqual(after);
}
export async function exerciseFindReplace(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin); await ui.paste("old\told\tkeep"); const before = await ui.document();
  await view.evaluate(`(() => {const grid = document.querySelector('${ui.grid}'); grid.focus(); grid.dispatchEvent(new KeyboardEvent('keydown', {key: 'f', ctrlKey: true, bubbles: true, cancelable: true}));})()`);
  await ui.wait(`!!document.querySelector('[role="dialog"][aria-label="Find"]')`);
  await input(view, '[data-testid="find-query-input"]', "old"); await button(view, "Find all", '[role="dialog"]');
  await ui.wait(`JSON.stringify(Array.from(document.querySelectorAll('[data-testid="find-results"] button')).map(button => button.textContent.trim()))`, '["Sheet1!A1old","Sheet1!B1old"]');
  await view.evaluate(`Array.from(document.querySelectorAll('[data-testid="find-results"] button')).find(button => button.textContent.includes('B1')).click()`);
  await ui.wait(`document.querySelector('[data-testid="active-cell-label"]')?.value`, "B1");
  await button(view, "Replace", '[role="dialog"]'); await input(view, '[data-testid="find-replacement-input"]', "new"); await button(view, "Replace all", '[role="dialog"]');
  await ui.wait(`document.body.textContent.includes('2 replacement(s) made')`);
  const after = await ui.document(); expect(after.sheets[after.sheetOrder[0]!]!.cells.map(cell => cell.data.content?.input)).toEqual(["new", "new", "keep"]);
  await ui.key("Escape"); await ui.wait(`!document.querySelector('[role="dialog"]')`); await ui.wait(`document.activeElement?.getAttribute('data-testid')`, "workbook-grid");
  await restore(view, ui, before, after); await view.navigate(origin); await ui.wait(`!!document.querySelector('${ui.grid}')`); expect(await ui.document()).toEqual(after);
}
async function group(view: Bun.WebView, ui: Browser, reference: string, axis: "row" | "column") {
  await ui.goTo(reference); await view.evaluate(`document.querySelector('${ui.grid}').focus()`); await ui.key("ContextMenu");
  const selector = `[data-testid="workbook-context-${axis}.group"]`;
  await ui.wait(`document.querySelector('${selector}')?.disabled === false`);
  await view.evaluate(`document.querySelector('${selector}').scrollIntoView({block: 'nearest'})`); await view.click(selector);
  await ui.wait(`!document.querySelector('[data-testid="workbook-context-menu"]')`); await ui.saved();
}
export async function exerciseWorksheetOutlines(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin); await ui.paste("Keep\n1\n2\n3\n4"); const before = await ui.document();
  await group(view, ui, "A2:Z4", "row");
  const rowControl = '[data-testid^="workbook-outline-control-row-"]';
  await ui.wait(`document.querySelector('${rowControl}')?.getAttribute('aria-label')`, "Collapse rows 2–4");
  const grouped = await ui.document(); expect(grouped.sheets[grouped.sheetOrder[0]!]!.rowGroups).toMatchObject([{start: 1, end: 3, collapsed: false}]);
  await restore(view, ui, before, grouped);
  await view.click(rowControl); await ui.wait(`document.querySelector('${rowControl}')?.getAttribute('aria-label')`, "Expand rows 2–4");
  await ui.wait(`document.querySelector('[data-testid="active-cell-label"]')?.value`, "A5:Z5");
  const collapsed = await ui.document(); expect(collapsed.sheets[collapsed.sheetOrder[0]!]!.rowGroups).toMatchObject([{collapsed: true}]);
  await restore(view, ui, grouped, collapsed);
  await group(view, ui, "B1:E100", "column"); await group(view, ui, "C1:D100", "column");
  await ui.wait(`document.querySelectorAll('[data-testid^="workbook-outline-control-column-"]').length`, "2");
  expect(await view.evaluate(`(() => {const controls = Array.from(document.querySelectorAll('[data-testid^="workbook-outline-control-column-"]')),
    levels = Array.from(document.querySelectorAll('[data-testid^="workbook-outline-level-column-"]'));
    return {labels: controls.map(control => control.getAttribute('aria-label')), levels: levels.map(control => control.textContent.trim()),
      selectedLevel: levels.find(control => control.getAttribute('aria-pressed') === 'true')?.textContent.trim(),
      separateTracks: Math.abs(controls[0].getBoundingClientRect().top - controls[1].getBoundingClientRect().top) >= 18};})()`))
    .toEqual({labels: ["Collapse columns B–E", "Collapse columns C–D"], levels: ["1", "2", "3"], selectedLevel: "3", separateTracks: true});
  const after = await ui.document(); await view.navigate(origin); await ui.wait(`!!document.querySelector('${rowControl}')`); expect(await ui.document()).toEqual(after);
  await view.click(rowControl); await ui.wait(`document.querySelector('${rowControl}')?.getAttribute('aria-label')`, "Collapse rows 2–4");
  await ui.goTo("A3"); await ui.value("2");
}
export async function exerciseFrozenOutlines(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin); await ui.paste("Frozen\tData\n1\t2\n3\t4"); await ui.goTo("C4");
  await runMenuCommand(view, "view-freeze-panes");
  await ui.saved(); const before = await ui.document(); expect(before.sheets[before.sheetOrder[0]!]).toMatchObject({frozenRows: 3, frozenColumns: 2});
  await group(view, ui, "A1:Z3", "row"); await group(view, ui, "A1:B100", "column");
  const rows = '[data-testid^="workbook-outline-control-row-"]', columns = '[data-testid^="workbook-outline-control-column-"]';
  await view.click(rows); await ui.wait(`document.querySelector('${rows}')?.getAttribute('aria-expanded')`, "false");
  await view.click(columns); await ui.wait(`document.querySelector('${columns}')?.getAttribute('aria-expanded')`, "false");
  for (const [selector, label] of [[rows, "Expand rows 1–3"], [columns, "Expand columns A–B"]]) {
    expect(await view.evaluate(`(() => {const button = document.querySelector('${selector}'), r = button.getBoundingClientRect();
      return {label: button.getAttribute('aria-label'), visible: r.width > 0 && r.height > 0 && r.left >= 0 && r.top >= 0 && r.right <= innerWidth && r.bottom <= innerHeight,
        reachable: document.elementFromPoint(r.left+r.width/2, r.top+r.height/2) === button};})()`)).toEqual({label, visible: true, reachable: true});
  }
  const collapsed = await ui.document(); await view.navigate(origin); await ui.wait(`document.querySelector('${rows}')?.getAttribute('aria-expanded')`, "false"); expect(await ui.document()).toEqual(collapsed);
  await view.click(rows); await ui.wait(`document.querySelector('${rows}')?.getAttribute('aria-expanded')`, "true");
  const halfExpanded = await ui.document();
  await view.click(columns); await ui.wait(`document.querySelector('${columns}')?.getAttribute('aria-expanded')`, "true");
  const expanded = await ui.document(); expect(expanded.sheets[expanded.sheetOrder[0]!]).toMatchObject({frozenRows: 3, frozenColumns: 2, rowGroups: [{collapsed: false}], columnGroups: [{collapsed: false}]});
  await ui.goTo("A1"); await ui.value("Frozen"); await restore(view, ui, halfExpanded, expanded);
}
export async function exercisePointerAutofill(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin), runtime = createWorkbookRuntime({}, error => {throw error;});
  let bytes: Uint8Array;
  try {
    const commands: WorkbookCommand[] = [
      {kind: "workbook.setSettings", settings: {workbookName: "Autofill fixture"}},
      {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=B1"}, {row: 0, col: 1, input: "7"}, {row: 1, col: 1, input: "11"}]},
      {kind: "dataValidation.create", sheetId: "sheet-1", definition: {ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}],
        condition: {kind: "customFormula", formula: "=A1=B1", formulaAnchor: {row: 0, col: 0}}, allowBlank: false, invalidBehavior: "reject"}},
    ];
    for (const command of commands) expect((await runtime.execute(command)).status).toBe("committed");
    bytes = (await new RuntimeMsheetFormatAdapter({}).export(runtime.snapshot().document())).bytes;
  } finally {runtime.dispose();}
  await view.evaluate(`(() => {const files = new DataTransfer(); files.items.add(new File([new Uint8Array(${JSON.stringify([...bytes])})], 'Autofill.msheet'));
    const input = document.querySelector('[data-testid="workbook-open-file"]'); input.files = files.files; input.dispatchEvent(new Event('change', {bubbles: true}));})()`);
  await ui.wait(`document.querySelector('[data-testid="workbook-name"]')?.textContent`, "Autofill fixture"); await ui.goTo("A1"); await ui.value("=B1");
  const before = await ui.document();
  await view.evaluate(`(() => {const grid = document.querySelector('${ui.grid}'), r = grid.getBoundingClientRect();
    const source = {bubbles: true, cancelable: true, button: 0, buttons: 1, pointerId: 7, pointerType: 'mouse', isPrimary: true, clientX: r.left+149, clientY: r.top+47};
    grid.dispatchEvent(new PointerEvent('pointerdown', source));
    for (const type of ['pointermove', 'pointerup', 'pointercancel']) grid.dispatchEvent(new PointerEvent(type, {...source, pointerId: 8, buttons: type === 'pointermove' ? 1 : 0, clientY: r.top+54}));})()`);
  expect(await ui.document()).toEqual(before);
  await view.evaluate(`(() => {const grid = document.querySelector('${ui.grid}'), r = grid.getBoundingClientRect();
    for (const type of ['pointermove', 'pointerup']) grid.dispatchEvent(new PointerEvent(type, {bubbles: true, cancelable: true, button: 0, buttons: type === 'pointermove' ? 1 : 0, pointerId: 7, pointerType: 'mouse', isPrimary: true, clientX: r.left+149, clientY: r.top+54}));})()`);
  await ui.goTo("A2"); await ui.value("=B2"); expect(await ui.cell(1, 0)).toMatchObject({value: {kind: "number", value: 11}});
  const after = await ui.document(), rule = after.sheets[after.sheetOrder[0]!]!.dataValidationRules?.find(rule => rule.ranges.some(range => range.start.row === 1));
  // Filled rules store the projected formula/anchor at destination coverage.
  expect(rule?.condition).toEqual({kind: "customFormula", formula: "=A2=B2", formulaAnchor: {row: 1, col: 0}});
  const sourceRule = after.sheets[after.sheetOrder[0]!]!.dataValidationRules?.find(rule => rule.ranges.some(range => range.start.row === 0));
  expect(sourceRule?.condition).toEqual({kind: "customFormula", formula: "=A1=B1", formulaAnchor: {row: 0, col: 0}});
  await ui.paste("12"); await ui.wait(`!!document.querySelector('[data-testid="workbook-validation-feedback"] span')`);
  expect(await ui.document()).toEqual(after); await ui.value("=B2");
  await restore(view, ui, before, after); await view.navigate(origin); await ui.wait(`!!document.querySelector('${ui.grid}')`); expect(await ui.document()).toEqual(after);
}
export const shellGridScenarios = [
  ["polishes workbook chrome, inspectors, chart hierarchy, and feedback", 1440, exerciseWorkbookChrome],
  ["groups and collapses worksheet rows in a real browser", 1440, exerciseWorksheetOutlines],
  ["keeps collapsed frozen-prefix outline controls accessible in a real browser", 1440, exerciseFrozenOutlines],
  ["autofills a formula through pointer drag events in a real browser", 1440, exercisePointerAutofill],
  ["finds and replaces cells in a real browser", 1440, exerciseFindReplace],
] as const;

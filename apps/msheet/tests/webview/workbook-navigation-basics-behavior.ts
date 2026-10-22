import {cellMenu} from "./workbook-context-menu-behavior";
import {expect} from "bun:test";
import {DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT} from "@msheet/core/spreadsheet-defaults";
import {openWorkbookBrowser} from "./workbook-browser";
import {pageShortcutLabel, pageShortcutTitle} from "./workbook-shortcut-labels";

async function pointerCell(view: Bun.WebView, row: number, col: number) {
  await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'), rect = grid.getBoundingClientRect();
    const clientX = rect.left + 50 + ${(col + .5) * DEFAULT_COL_WIDTH}, clientY = rect.top + 24 + ${(row + .5) * DEFAULT_ROW_HEIGHT};
    const target = document.elementFromPoint(clientX, clientY), init = {bubbles: true, cancelable: true, clientX, clientY, button: 0, pointerId: 1, pointerType: 'mouse', isPrimary: true};
    target.dispatchEvent(new PointerEvent('pointerdown', {...init, buttons: 1})); target.dispatchEvent(new PointerEvent('pointerup', {...init, buttons: 0}));})()`);
}
export async function exerciseBasicWorkbookInteractions(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin);
  await ui.wait(`document.title`, "msheet"); await ui.wait(`document.querySelectorAll('[data-testid="workbook-sheet-tabs"] [role="tab"]').length`, "1");
  await ui.wait(`document.querySelector('[data-testid="active-cell-label"]')?.value`, "A1");
  await view.click('input[aria-label="Name box"]'); await ui.wait(`document.activeElement?.getAttribute('aria-label')`, "Name box");
  await ui.goTo("Sales");
  expect(Object.values((await ui.document()).namedRanges)).toEqual([expect.objectContaining({name: "Sales", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 0, col: 0}})]);
  await pointerCell(view, 2, 2); await ui.wait(`document.querySelector('[data-testid="active-cell-label"]')?.value`, "C3");
  await ui.goTo("Sales"); await view.click(ui.formula); await ui.wait(`document.activeElement?.getAttribute('aria-label')`, "Formula bar");
  await view.type("42"); await ui.value("42"); await ui.key("Enter"); await ui.saved(); await ui.goTo("Sales");
  for (const label of [await pageShortcutTitle(view, "Underline", "format-underline"), "Strikethrough"]) await view.click(`button[aria-label="${label}"]`);
  if (await view.evaluate(`document.querySelector('[data-testid="workbook-formatting-toolbar"]').dataset.layoutMode !== 'full'`)) await view.click('[data-testid="workbook-formatting-toolbar"] button[aria-label="More tools"]');
  await view.click('button[aria-label="Increase font size"]');
  await ui.wait(`document.querySelector('input[aria-label="Font size"]')?.value`, "14");
  expect(await view.evaluate(`Array.from(document.querySelector('select[aria-label="Font family"]').options).find(option => option.textContent === 'Georgia')?.value`)).toBe("Georgia, serif");
  await view.evaluate(`(() => {const select = document.querySelector('select[aria-label="Font family"]'); select.value = 'Georgia, serif'; select.dispatchEvent(new Event('change', {bubbles: true}));})()`);
  await ui.wait(`document.activeElement?.getAttribute("data-testid")`, "workbook-grid");
  expect(await ui.cell(0, 0)).toMatchObject({input: "42", value: {kind: "number", value: 42}, format: {underline: true, strikethrough: true, fontFamily: "Georgia, serif", fontSize: 14}});
  await Bun.write(new URL("../../../../.tmp/font-controls-preview.png", import.meta.url), await view.screenshot({format: "png"}));
  await view.click('button[aria-label="Add sheet"]'); await ui.wait(`document.querySelectorAll('[data-testid="workbook-sheet-tabs"] [role="tab"]').length`, "2");
  await ui.wait(`document.querySelector('[data-testid="workbook-sheet-tabs"] [role="tab"][aria-selected="true"]')?.textContent.trim()`, "Sheet2");
  const after = await ui.document(); await view.navigate(origin); await ui.wait(`!!document.querySelector('${ui.grid}')`); expect(await ui.document()).toEqual(after);
}

export async function exerciseShiftArrowVisibility(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin); await ui.paste("Selection anchor"); const before = await ui.document();
  await view.evaluate(`(async () => {const grid = document.querySelector('${ui.grid}'); grid.focus();
    for (let index = 0; index < 30; index++) {const init = {key: 'ArrowDown', code: 'ArrowDown', shiftKey: true, repeat: index > 0, bubbles: true, cancelable: true};
      grid.dispatchEvent(new KeyboardEvent('keydown', init)); grid.dispatchEvent(new KeyboardEvent('keyup', init)); await new Promise(requestAnimationFrame);}
    await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)));})()`);
  await ui.wait(`document.querySelector('[data-testid="active-cell-label"]')?.value`, "A1:A31"); await ui.value("Selection anchor");
  await Bun.write(new URL("../../../../.tmp/shift-arrow-selection-preview.png", import.meta.url), await view.screenshot({format: "png"}));
  await pointerCell(view, 0, 0);
  await ui.wait(`(() => {const label = document.querySelector('[data-testid="active-cell-label"]')?.value; return /^A[0-9]+$/.test(label) && Number(label.slice(1)) > 1;})()`);
  expect(await ui.document()).toEqual(before);
}

export async function exerciseAutoSumSuggestions(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin);
  await ui.paste("10\n20"); await ui.goTo("A3"); const before = await ui.document();
  if (await view.evaluate(`document.querySelector('[data-testid="workbook-formatting-toolbar"]').dataset.layoutMode !== 'full'`)) await view.click('[data-testid="workbook-formatting-toolbar"] button[aria-label="More tools"]');
  await view.click('button[aria-label="AutoSum options"]');
  await ui.wait(`document.activeElement?.textContent.trim()`, `AutoSum${await pageShortcutLabel(view, "formula-suggestion-sum")}`);
  await ui.wait(`(() => {const rect = document.querySelector('[data-testid="toolbar-formula-suggestion-menu"]').getBoundingClientRect(); return rect.left >= 8 && rect.right <= innerWidth - 8;})()`);
  await Bun.write(new URL("../../../../.tmp/autosum-picker-preview.png", import.meta.url), await view.screenshot({format: "png"}));
  await ui.key("End"); await ui.wait(`document.activeElement?.textContent.trim()`, "Max");
  await ui.key("Escape"); await ui.wait(`!document.querySelector('[data-testid="toolbar-formula-suggestion-menu"]') && document.activeElement?.getAttribute('aria-label') === 'AutoSum options'`);
  await view.click('[data-command-id="formula-suggestion-sum"]'); await ui.value("=SUM(A1:A2)");
  await ui.wait(`document.activeElement?.getAttribute('aria-label')`, "Cell editor");
  await ui.wait(`document.querySelector('button[aria-label="AutoSum options"]').disabled`);
  expect(await ui.document()).toEqual(before);
  await view.evaluate(`(() => {const input = document.querySelector('${ui.formula}'); input.focus();
    Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype, 'value').set.call(input, '=AVERAGE(A1:A2)');
    input.dispatchEvent(new Event('input', {bubbles: true}));})()`);
  await ui.value("=AVERAGE(A1:A2)"); await ui.key("Enter");
  expect(await ui.cell(2, 0)).toMatchObject({input: "=AVERAGE(A1:A2)", value: {kind: "number", value: 15}});
  const after = await ui.document();
  const historyKey = async (shift: boolean) => {await view.evaluate(`(() => {const grid = document.querySelector('${ui.grid}'); grid.focus(); grid.dispatchEvent(new KeyboardEvent('keydown', {key: 'z', ctrlKey: true, shiftKey: ${shift}, bubbles: true, cancelable: true}));})()`); await ui.saved();};
  await historyKey(false); expect(await ui.document()).toEqual(before);
  await historyKey(true); expect(await ui.document()).toEqual(after);
  await view.navigate(origin); await ui.wait(`!!document.querySelector('${ui.grid}')`); expect(await ui.document()).toEqual(after);
  await ui.settings({Locale: "fr-FR", "Function language": "fr"}); await ui.goTo("A4");
  const localized = await ui.document();
  await view.evaluate(`(() => {const grid = document.querySelector('${ui.grid}'); grid.focus(); grid.dispatchEvent(new KeyboardEvent('keydown', {key: '≠', code: 'Equal', altKey: true, bubbles: true, cancelable: true}));})()`);
  await ui.value("=SOMME(A1:A3)"); await ui.wait(`document.activeElement?.getAttribute('aria-label')`, "Cell editor");
  await ui.key("Escape"); expect(await ui.document()).toEqual(localized);
}

export async function exerciseCellShiftHistory(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin);
  await ui.paste("10\n20"); await ui.goTo("C1"); await ui.paste("=A1"); await ui.goTo("A1");
  const before = await ui.document();
  const insertDialog = async () => {
    await view.evaluate(`Array.from(document.querySelectorAll('[role="menubar"] button')).find(button => button.textContent.trim() === 'Insert').click()`);
    await view.click('[data-testid="app-menu-submenu-insert-cells"]'); await view.click('[data-command-id="insert-cells"]');
    await ui.wait(`document.querySelector('[role="dialog"] h2')?.textContent.trim()`, "Insert cells");
    await ui.wait(`!document.querySelector('[role="dialog"] input[value="down"]').disabled`);
    expect(await view.evaluate(`Array.from(document.querySelectorAll('[role="dialog"] input[type="radio"]')).map(input => input.closest('label').textContent.trim())`))
      .toEqual(["Shift cells right", "Shift cells down", "Entire row", "Entire column"]);
  };
  const submit = async (option: string) => {
    await view.click(`[role="dialog"] input[value="${option}"]`); await view.click('[role="dialog"] button[type="submit"]');
    await ui.wait(`!document.querySelector('[role="dialog"]')`); await ui.saved();
  };
  const history = async (redo = false) => {
    await view.evaluate(`(() => {const grid = document.querySelector('${ui.grid}'); grid.focus(); grid.dispatchEvent(new KeyboardEvent('keydown', {key: 'z', ctrlKey: true, shiftKey: ${redo}, bubbles: true, cancelable: true}));})()`); await ui.saved();
  };
  await insertDialog(); await submit("down");
  expect(await ui.cell(0, 0)).toBeUndefined();
  expect(await ui.cell(1, 0)).toMatchObject({input: "10"}); expect(await ui.cell(2, 0)).toMatchObject({input: "20"});
  expect(await ui.cell(0, 2)).toMatchObject({input: "=A2", value: {kind: "number", value: 10}});
  const shifted = await ui.document();
  await cellMenu(view, 0, 0);
  await ui.wait(`!!document.querySelector('[data-testid="workbook-context-cellShift.delete.row"]:not(:disabled)')`);
  await view.evaluate(`document.querySelector('[data-testid="workbook-context-cellShift.delete.row"]').scrollIntoView({block: 'nearest'})`);
  await Bun.write(new URL("../../../../.tmp/cell-shift-context-preview.png", import.meta.url), await view.screenshot({format: "png"}));
  await view.click('[data-testid="workbook-context-cellShift.delete.row"]');
  await ui.wait(`!document.querySelector('[data-testid="workbook-context-menu"]')`);
  expect(await ui.cell(0, 0)).toMatchObject({input: "10"}); expect(await ui.cell(1, 0)).toMatchObject({input: "20"});
  expect(await ui.cell(0, 2)).toMatchObject({input: "=A1", value: {kind: "number", value: 10}});
  const deleted = await ui.document();
  await history(); expect(await ui.document()).toEqual(shifted);
  await history(); expect(await ui.document()).toEqual(before);
  await history(true); expect(await ui.document()).toEqual(shifted);
  await history(true); expect(await ui.document()).toEqual(deleted);
  await history(); await history(); expect(await ui.document()).toEqual(before);
  await ui.goTo("A1:A2"); await insertDialog(); await submit("entireRow");
  await ui.wait(`document.querySelector('[data-testid="active-cell-label"]')?.value`, "A1:A2");
  for (const row of [0, 1]) expect(await ui.cell(row, 0)).toBeUndefined();
  expect(await ui.cell(2, 0)).toMatchObject({input: "10"}); expect(await ui.cell(3, 0)).toMatchObject({input: "20"});
  expect(await ui.cell(2, 2)).toMatchObject({input: "=A3", value: {kind: "number", value: 10}});
  const rowsInserted = await ui.document();
  await history(); expect(await ui.document()).toEqual(before);
  await history(true); expect(await ui.document()).toEqual(rowsInserted);
  await view.navigate(origin); await ui.wait(`!!document.querySelector('${ui.grid}')`); expect(await ui.document()).toEqual(rowsInserted);
}

export async function exerciseHeldArrowUpdates(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin); await ui.paste("Anchor"); await ui.goTo("A1"); const before = await ui.document();
  const result = await view.evaluate(`(async () => {
    const grid = document.querySelector('${ui.grid}'), label = document.querySelector('[data-testid="active-cell-label"]');
    grid.focus(); const observed = new Set([label.value]); let monitoring = true;
    const monitor = () => {observed.add(label.value); if (monitoring) requestAnimationFrame(monitor);}; requestAnimationFrame(monitor);
    for (let index = 0; index < 12; index++) {
      const init = {key: 'ArrowDown', code: 'ArrowDown', repeat: index > 0, bubbles: true, cancelable: true};
      grid.dispatchEvent(new KeyboardEvent('keydown', init)); grid.dispatchEvent(new KeyboardEvent('keyup', init));
      await new Promise(resolve => setTimeout(resolve, 30));
    }
    await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)));
    monitoring = false; observed.add(label.value); return {distinctLabels: observed.size, finalLabel: label.value};
  })()`);
  expect(result).toMatchObject({finalLabel: "A13"}); expect(result.distinctLabels).toBeGreaterThanOrEqual(6);
  expect(await ui.document()).toEqual(before);
}

export async function exerciseGlobalNavigation(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin); await ui.paste("Anchor"); const before = await ui.document();
  await view.click('[data-testid="workbook-command-toolbar"] button[aria-label^="Search commands"]');
  await ui.wait(`document.activeElement?.getAttribute('data-testid')`, "command-finder-input"); await view.type("zoom in");
  await ui.wait(`document.querySelector('[role="option"]')?.textContent.includes('Zoom in')`); await ui.key("Enter");
  await ui.wait(`document.querySelector('button[aria-label="Reset zoom to 100%"]')?.textContent.trim()`, "110%");
  // At 110%, the header ends at 26.4px: straddle that boundary with real hit tests.
  for (const [y, label] of [[25.5, "B1:B100"], [27, "B1"]] as const) {
    await view.evaluate(`(() => {const grid = document.querySelector('${ui.grid}'), rect = grid.getBoundingClientRect();
      const clientX = rect.left + ${(50 + 1.5 * DEFAULT_COL_WIDTH) * 1.1}, clientY = rect.top + ${y};
      const target = document.elementFromPoint(clientX, clientY), init = {bubbles: true, cancelable: true, clientX, clientY, button: 0, pointerId: 1, pointerType: 'mouse', isPrimary: true};
      target.dispatchEvent(new PointerEvent('pointerdown', {...init, buttons: 1})); target.dispatchEvent(new PointerEvent('pointerup', {...init, buttons: 0}));})()`);
    await ui.wait(`document.querySelector('[data-testid="active-cell-label"]')?.value`, label);
  }
  await view.click('button[aria-label="Expand formula bar"]');
  await ui.wait(`document.querySelector('[data-testid="workbook-formula-bar"]')?.getBoundingClientRect().height`, "96");
  // The real hit target must follow the scaled column/row header and cell sizes.
  await view.evaluate(`(() => {const grid = document.querySelector('${ui.grid}'); grid.focus(); grid.dispatchEvent(new KeyboardEvent('keydown', {key: 'f', ctrlKey: true, bubbles: true, cancelable: true}));})()`);
  await ui.wait(`document.querySelector('[role="dialog"]')?.getAttribute('aria-modal')`, "false");
  await view.evaluate(`(() => {const grid = document.querySelector('${ui.grid}'), rect = grid.getBoundingClientRect();
    const clientX = rect.left + ${(50 + 1.5 * DEFAULT_COL_WIDTH) * 1.1}, clientY = rect.top + ${(24 + 1.5 * DEFAULT_ROW_HEIGHT) * 1.1};
    const target = document.elementFromPoint(clientX, clientY), init = {bubbles: true, cancelable: true, clientX, clientY, button: 0, pointerId: 1, pointerType: 'mouse', isPrimary: true};
    target.dispatchEvent(new PointerEvent('pointerdown', {...init, buttons: 1})); target.dispatchEvent(new PointerEvent('pointerup', {...init, buttons: 0}));})()`);
  await ui.wait(`document.querySelector('[data-testid="active-cell-label"]')?.value`, "B2");
  await ui.wait(`document.querySelector('[role="dialog"]')?.getAttribute('aria-modal')`, "false");
  await Bun.write(new URL("../../../../.tmp/global-navigation-preview.png", import.meta.url), await view.screenshot({format: "png"}));
  expect(await ui.document()).toEqual(before);
}

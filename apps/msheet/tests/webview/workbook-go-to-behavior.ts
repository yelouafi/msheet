import {expect} from "bun:test";
import {createWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {openWorkbookBrowser} from "./workbook-browser";
import {currentWorkbookId, runMenuCommand, settleOpenedWorkbook} from "./workbook-test-controls";

type Browser = Awaited<ReturnType<typeof openWorkbookBrowser>>;
const goTo = 'form[aria-label="Go to"]', special = 'form[aria-label="Go to special"]';
const nameBox = '[data-testid="active-cell-label"]';
const sheetId = "sheet-1";
const writes = (entries: readonly (readonly [number, number, string])[]): WorkbookCommand => ({kind: "cells.write", sheetId,
  writes: entries.map(([row, col, input]) => ({row, col, input}))});
async function fixture(view: Bun.WebView, origin: string, commands: readonly WorkbookCommand[] = []) {
  const ui = await openWorkbookBrowser(view, origin), options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
  const runtime = createWorkbookRuntime({...options, rows: 40, cols: 12}, error => {throw error;});
  let bytes: Uint8Array;
  try {
    await runtime.execute({kind: "workbook.setSettings", settings: {workbookName: "Go to fixture"}});
    for (const command of commands) expect((await runtime.execute(command)).status).not.toBe("rejected");
    bytes = (await new RuntimeMsheetFormatAdapter(options).export(runtime.snapshot().document())).bytes;
  } finally {runtime.dispose();}
  const previous = await currentWorkbookId(view);
  await view.evaluate(`(() => {const data = new DataTransfer(); data.items.add(new File([new Uint8Array(${JSON.stringify([...bytes])})], 'GoTo.msheet'));
    const input = document.querySelector('[data-testid="workbook-open-file"]'); input.files = data.files; input.dispatchEvent(new Event('change', {bubbles: true}));})()`);
  await settleOpenedWorkbook(view, previous);
  await ui.wait(`document.querySelector('[data-testid="workbook-name"]')?.textContent`, "Go to fixture");
  await ui.saved(); return ui;
}
async function clickText(view: Bun.WebView, text: string, root = "document") {
  await view.evaluate(`(() => {const button = Array.from((${root}).querySelectorAll('button')).find(button => button.textContent.trim() === ${JSON.stringify(text)});
    if (!button) throw Error('Missing button: ' + ${JSON.stringify(text)}); button.click();})()`);
}
async function openGoTo(view: Bun.WebView, ui: Browser) {
  if (!await view.evaluate(`!!document.querySelector('${goTo}')`)) await runMenuCommand(view, "go-to");
  await ui.wait(`!!document.querySelector('${goTo} input')`);
}
async function submitTarget(view: Bun.WebView, ui: Browser, target: string) {
  await openGoTo(view, ui);
  await view.evaluate(`(() => {const input = document.querySelector('${goTo} input'); Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, ${JSON.stringify(target)});
    input.dispatchEvent(new Event('input', {bubbles: true}));})()`);
  await view.evaluate(`document.querySelector('${goTo}').requestSubmit()`);
}
async function openSpecial(view: Bun.WebView, ui: Browser) {
  await openGoTo(view, ui); await clickText(view, "Special...", `document.querySelector('${goTo}')`);
  await ui.wait(`!!document.querySelector('${special}')`);
}
async function submitSpecial(view: Bun.WebView, ui: Browser, kind: string, valueTypes?: readonly string[]) {
  await openSpecial(view, ui); await view.click(`#go-to-special-${kind}`);
  if (valueTypes) for (const type of ["numbers", "text", "logicals", "errors"]) {
    const selector = `#go-to-special-${kind}-${type}`;
    if (await view.evaluate(`document.querySelector('${selector}').checked`) !== valueTypes.includes(type)) await view.click(selector);
  }
  await view.evaluate(`document.querySelector('${special}').requestSubmit()`);
}
async function selected(view: Bun.WebView, ui: Browser, label: string, ranges: string, input?: string) {
  await ui.wait(`!document.querySelector('${goTo}') && !document.querySelector('${special}')`);
  await ui.wait(`document.querySelector('${nameBox}')?.value`, label);
  await ui.wait(`document.activeElement?.getAttribute('data-testid')`, "workbook-grid");
  if (input !== undefined) await ui.value(input);
  // This existing form displays selection.ranges verbatim, preserving area boundaries.
  await view.evaluate(`document.querySelector('[data-testid="workbook-conditional-format-open"]').click()`);
  await ui.wait(`!!document.querySelector('[role="complementary"][aria-label="Conditional formatting"]')`);
  await clickText(view, "New rule", `document.querySelector('[role="complementary"][aria-label="Conditional formatting"]')`);
  await ui.wait(`document.querySelector('input[aria-label="Apply to range"]')?.value`, ranges);
  await view.click('[role="complementary"][aria-label="Conditional formatting"] button[aria-label="Close inspector"]');
  await ui.wait(`!document.querySelector('[role="complementary"][aria-label="Conditional formatting"]')`);
}
async function error(view: Bun.WebView, ui: Browser, message: string, invalid = false) {
  await ui.wait(`document.querySelector('${goTo}')?.textContent.includes(${JSON.stringify(message)}) ?? false`);
  if (invalid) expect(await view.evaluate(`document.querySelector('${goTo} input').getAttribute('aria-invalid')`)).toBe("true");
  expect(await view.evaluate(`document.querySelector('${nameBox}').value`)).toBe("B2:C3");
  await ui.value("Anchor");
}

export async function exerciseGoToReferences(view: Bun.WebView, origin: string) {
  const ui = await fixture(view, origin, [writes([[1, 1, "Anchor"], [2, 2, "Tail"]]),
    {kind: "name.setRange", name: "Block", sheetId, start: {row: 1, col: 1}, end: {row: 2, col: 2}},
  ]), before = await ui.document();
  await submitTarget(view, ui, "D5"); await selected(view, ui, "D5", "D5", "");
  await submitTarget(view, ui, "block"); await selected(view, ui, "Block", "B2:C3", "Anchor");
  expect(await ui.document()).toEqual(before);
}
export async function exerciseGoToErrors(view: Bun.WebView, origin: string) {
  const ui = await fixture(view, origin, [writes([[0, 0, "10"], [1, 1, "Anchor"], [2, 2, "Other"]])]), before = await ui.document();
  await ui.goTo("B2:C3");
  await submitTarget(view, ui, "A999999"); await error(view, ui, "That reference is not valid for this workbook.", true);
  await submitTarget(view, ui, "MissingName"); await error(view, ui, "No matching reference or named range.", true);
  await submitSpecial(view, ui, "formulas"); await error(view, ui, "No matching cells found.");
  await view.press("Escape"); await selected(view, ui, "B2:C3", "B2:C3", "Anchor");
  expect(await ui.document()).toEqual(before);
}
export async function exerciseGoToAvailability(view: Bun.WebView, origin: string) {
  const ui = await fixture(view, origin), before = await ui.document(); await openSpecial(view, ui);
  for (const kind of ["comments", "precedents", "dependents", "objects", "currentArray", "conditionalFormats", "rowDifferences", "columnDifferences"])
    expect(await view.evaluate(`document.querySelector('#go-to-special-${kind}').disabled`)).toBe(true);
  for (const kind of ["constants", "formulas", "lastCell", "blanks", "visibleCellsOnly", "currentRegion", "dataValidation"])
    expect(await view.evaluate(`document.querySelector('#go-to-special-${kind}').disabled`)).toBe(false);
  await clickText(view, "Cancel", `document.querySelector('${special}')`); await view.press("Escape");
  expect(await ui.document()).toEqual(before);
}
export async function exerciseGoToRegion(view: Bun.WebView, origin: string) {
  const ui = await fixture(view, origin, [writes([[0, 0, "Region"], [0, 1, "Value"], [1, 0, "North"], [1, 1, "10"], [6, 3, "Tail"]])]), before = await ui.document();
  await ui.goTo("B2"); await submitSpecial(view, ui, "currentRegion"); await selected(view, ui, "A1:B2", "A1:B2", "Region");
  await submitSpecial(view, ui, "lastCell"); await selected(view, ui, "D7", "D7", "Tail");
  expect(await ui.document()).toEqual(before);
}
export async function exerciseGoToPredicates(view: Bun.WebView, origin: string) {
  const ui = await fixture(view, origin, [writes([[0, 0, "10"], [0, 1, "=A1+5"], [0, 2, "=UNKNOWN()"], [1, 1, "text"]])]), before = await ui.document();
  for (const [kind, label, ranges, input] of [["blanks", "A2", "A2, C2", ""], ["constants", "A1", "A1, B2", "10"], ["formulas", "B1:C1", "B1:C1", "=A1+5"]]) {
    await ui.goTo("A1:C2"); await submitSpecial(view, ui, kind); await selected(view, ui, label, ranges, input);
  }
  expect(await ui.document()).toEqual(before);
}
export async function exerciseGoToValidation(view: Bun.WebView, origin: string) {
  const ui = await fixture(view, origin, [
    {kind: "dataValidation.create", sheetId, definition: {ranges: [{start: {row: 1, col: 1}, end: {row: 2, col: 1}}, {start: {row: 1, col: 2}, end: {row: 2, col: 2}}], allowBlank: true, invalidBehavior: "reject", condition: {kind: "list", source: {kind: "literal", values: ["North", "South"]}}}},
    {kind: "dataValidation.create", sheetId, definition: {ranges: [{start: {row: 1, col: 4}, end: {row: 2, col: 4}}], allowBlank: true, invalidBehavior: "reject", condition: {kind: "boolean"}}},
  ]), before = await ui.document();
  await submitSpecial(view, ui, "dataValidation"); await selected(view, ui, "B2", "B2:C3, E2:E3", "");
  expect(await ui.document()).toEqual(before);
}
export async function exerciseGoToValueTypes(view: Bun.WebView, origin: string) {
  const ui = await fixture(view, origin, [writes([[0, 0, "10"], [0, 1, "text"], [0, 2, "TRUE"], [0, 3, "=A1+5"], [0, 4, "=UNKNOWN()"]])]), before = await ui.document();
  await ui.goTo("A1:E1"); await submitSpecial(view, ui, "constants", ["text"]); await selected(view, ui, "B1", "B1", "text");
  await ui.goTo("A1:E1"); await submitSpecial(view, ui, "formulas", ["errors"]); await selected(view, ui, "E1", "E1", "=UNKNOWN()");
  expect(await ui.document()).toEqual(before);
}
export async function exerciseGoToVisible(view: Bun.WebView, origin: string) {
  const ui = await fixture(view, origin, [writes([[0, 6, "Status"], [1, 6, "keep"], [2, 6, "keep"], [3, 6, "skip"], [4, 6, "keep"]]),
    {kind: "sheet.setAxisRangeVisibility", sheetId, axis: "column", ranges: [{start: 2, end: 2}], hidden: true},
    {kind: "sheet.setAxisRangeVisibility", sheetId, axis: "row", ranges: [{start: 1, end: 1}], hidden: true},
    {kind: "filter.set", target: {kind: "range", sheetId}, range: {start: {row: 0, col: 6}, end: {row: 4, col: 6}}, hasHeaders: true, criteria: {6: {type: "equals", value: "keep"}}},
  ]), before = await ui.document();
  await ui.goTo("A1:D5"); await submitSpecial(view, ui, "visibleCellsOnly");
  expect(await view.evaluate(`document.querySelectorAll('[data-selection-range-index]').length`)).toBe(0);
  await selected(view, ui, "A1", "A1:B1, D1, A3:B3, D3, A5:B5, D5", "");
  expect(await ui.document()).toEqual(before);
}

export const goToScenarios = [
  ["navigates references and named ranges from Go to", exerciseGoToReferences],
  ["shows Go to errors without moving the current selection", exerciseGoToErrors],
  ["keeps unsupported Go to special entries disabled", exerciseGoToAvailability],
  ["selects current region and last cell from Go to special", exerciseGoToRegion],
  ["selects blanks, constants, and formulas from Go to special", exerciseGoToPredicates],
  ["selects coalesced data-validation ranges from Go to special", exerciseGoToValidation],
  ["filters Go to special constants and formulas by value type", exerciseGoToValueTypes],
  ["selects visible cells only from Go to special", exerciseGoToVisible],
] as const;

import {expect} from "bun:test";
import {openWorkbookBrowser} from "./workbook-browser";
import {runMenuCommand} from "./workbook-test-controls";

export async function exerciseScopedNamedRange(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin);
  const click = async (id: string) => {await view.evaluate(`document.querySelector('[data-testid="${id}"]').click()`);};
  const reference = (value: string) => ui.wait(`document.querySelector('[data-testid="named-range-reference"]')?.value`, value);
  const picking = (value: boolean) => ui.wait(`document.querySelector('[data-testid="named-range-reference"]')?.getAttribute('data-picking')`, String(value));
  const fill = async (id: string, value: string) => {await view.evaluate(`(() => {const input = document.querySelector('[data-testid="${id}"]');
    Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, ${JSON.stringify(value)}); input.dispatchEvent(new Event('input', {bubbles: true}));})()`);};
  const sheet = async (index: number) => {await view.evaluate(`document.querySelectorAll('[data-testid="workbook-sheet-tabs"] [role="tab"]')[${index}].click()`);
    await ui.wait(`document.querySelectorAll('[data-testid="workbook-sheet-tabs"] [role="tab"]')[${index}]?.getAttribute('aria-selected')`, "true");};
  const save = async () => {await click("named-range-save"); await ui.wait(`document.querySelector('[data-testid="named-range-save"]')?.closest('fieldset')?.disabled`, "false"); await ui.saved();};
  await view.click('button[aria-label="Add sheet"]'); await ui.wait(`document.querySelectorAll('[data-testid="workbook-sheet-tabs"] [role="tab"]').length`, "2");
  await sheet(0); await ui.goTo("B2"); await ui.paste("Picker origin");
  await ui.goTo("F6"); await ui.paste("Named destination"); await ui.goTo("B2:C3");
  await view.click('[aria-controls="app-menu-data"]'); await ui.wait(`!!document.querySelector('[data-command-id="named-range-manager"]')`);
  await view.click('[data-command-id="named-range-manager"]'); await ui.wait(`!!document.querySelector('[data-testid="named-range-manager-layer"]')`);
  await reference("='Sheet1'!$B$2:$C$3"); await click("named-range-reference-pick"); await picking(true);
  await sheet(1); await ui.goTo("D4:E5"); await reference("='Sheet2'!$D$4:$E$5");
  await view.evaluate(`document.body.dispatchEvent(new MouseEvent('mouseup', {bubbles: true}))`); await picking(true);
  await click("named-range-reference-done"); await picking(false); await reference("='Sheet2'!$D$4:$E$5");
  await ui.wait(`document.querySelector('[data-testid="workbook-sheet-tabs"] [role="tab"][aria-selected="true"]')?.textContent.trim()`, "Sheet1");
  await ui.wait(`document.querySelector('[data-testid="active-cell-label"]')?.value`, "B2:C3");
  await ui.value("Picker origin");
  await fill("named-range-name", "BrowserBlock");
  await view.evaluate(`(() => {const select = document.querySelector('[data-testid="named-range-scope"]'); select.value = 'worksheet:sheet-1'; select.dispatchEvent(new Event('change', {bubbles: true}));})()`);
  await save(); await ui.wait(`document.querySelectorAll('[data-testid="named-range-row"]').length`, "1");
  expect(Object.values((await ui.document()).namedRanges)).toEqual([expect.objectContaining({name: "BrowserBlock", scope: {kind: "worksheet", sheetId: "sheet-1"}, sheetId: "sheet-2", start: {row: 3, col: 3}, end: {row: 4, col: 4}})]);
  await fill("named-range-reference", "='Sheet1'!$F$6:$G$7"); await save();
  const after = await ui.document();
  expect(Object.values(after.namedRanges)).toEqual([expect.objectContaining({name: "BrowserBlock", scope: {kind: "worksheet", sheetId: "sheet-1"}, sheetId: "sheet-1", start: {row: 5, col: 5}, end: {row: 6, col: 6}})]);
  await click("named-range-navigate"); await ui.wait(`!document.querySelector('[data-testid="named-range-manager-layer"]')`);
  await ui.wait(`document.querySelector('[data-testid="active-cell-label"]')?.value`, "BrowserBlock");
  await ui.value("Named destination");
  // The inspector exposes exact selection areas even when the name box shows a name.
  await view.evaluate(`document.querySelector('[data-testid="workbook-conditional-format-open"]').click()`);
  await ui.wait(`!!document.querySelector('[role="complementary"][aria-label="Conditional formatting"]')`);
  await view.evaluate(`Array.from(document.querySelector('[role="complementary"]').querySelectorAll('button')).find(button => button.textContent.trim() === 'New rule').click()`);
  await ui.wait(`document.querySelector('input[aria-label="Apply to range"]')?.value`, "F6:G7");
  await view.click('[role="complementary"] button[aria-label="Close inspector"]'); expect(await ui.document()).toEqual(after);
  await view.navigate(origin); await ui.wait(`!!document.querySelector('${ui.grid}')`); expect(await ui.document()).toEqual(after);
  await runMenuCommand(view, "named-range-manager"); await reference("='Sheet1'!$F$6:$G$7");
  await ui.wait(`document.querySelector('[data-testid="named-range-scope"]')?.value`, "worksheet:sheet-1");
}

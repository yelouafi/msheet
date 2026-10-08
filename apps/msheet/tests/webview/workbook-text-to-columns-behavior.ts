import {expect} from "bun:test";
import {serializeDelimitedText} from "@msheet/core/delimited-text";
import {openWorkbookBrowser} from "./workbook-browser";
export async function exerciseTextToColumnsDestination(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin);
  const source = ['Tea,"Rabat, Morocco",12', 'Coffee,Casablanca,8'];
  await ui.paste(serializeDelimitedText(source.map(value => [value]), {delimiter: "\t"})); await ui.value(source[0]!);
  await ui.goTo("E3"); await ui.paste("keep"); await ui.value("keep"); await ui.goTo("A1:A2");
  const before = await ui.document();
  await view.click('[role="menuitem"][aria-controls="app-menu-data"]');
  await ui.wait(`!!document.querySelector('[data-menu-category="data"] [data-command-id="text-to-columns"]')`);
  await view.click('[data-menu-category="data"] [data-command-id="text-to-columns"]');
  await ui.wait(`document.querySelector('[data-testid="text-to-columns-dialog"] h2')?.textContent.trim()`, "Text to Columns");
  await ui.wait(`document.querySelector('[data-testid="text-to-columns-preview"]')?.textContent.includes('Rabat, Morocco')`);
  await view.evaluate(`(() => {const input = document.querySelector('[data-testid="text-to-columns-destination-anchor"]');
    Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, 'D3'); input.dispatchEvent(new Event('input', {bubbles: true}));})()`);
  await ui.wait(`document.querySelector('[data-testid="text-to-columns-output-range"]')?.textContent.trim()`, "Sheet1!D3:F4");
  await ui.wait(`document.querySelector('[data-testid="text-to-columns-apply"]')?.disabled`);
  expect(await ui.document()).toEqual(before);
  await view.click('[data-testid="text-to-columns-allow-overwrite"]');
  await ui.wait(`document.querySelector('[data-testid="text-to-columns-apply"]')?.disabled`, "false");
  await view.click('[data-testid="text-to-columns-apply"]'); await ui.wait(`!document.querySelector('[data-testid="text-to-columns-dialog"]')`);
  await ui.wait(`document.querySelector('[data-testid="active-cell-label"]')?.value`, "D3:F4"); await ui.value("Tea");
  await ui.wait(`document.activeElement?.getAttribute('data-testid')`, "workbook-grid");
  for (const [row, values] of [[2, ["Tea", "Rabat, Morocco", "12"]], [3, ["Coffee", "Casablanca", "8"]]] as const)
    for (const [index, input] of values.entries()) expect(await ui.cell(row, index + 3)).toMatchObject({input});
  for (const [row, input] of source.entries()) expect(await ui.cell(row, 0)).toMatchObject({input});
  expect(await ui.cell(2, 5)).toMatchObject({value: {kind: "number", value: 12}});
  const after = await ui.document();
  await view.click('[data-testid="workbook-command-toolbar"] button[aria-label="Undo"]');
  await ui.goTo("E3"); await ui.value("keep"); expect(await ui.document()).toEqual(before);
  await view.click('[data-testid="workbook-command-toolbar"] button[aria-label="Redo"]');
  await ui.goTo("E3"); await ui.value("Rabat, Morocco"); expect(await ui.document()).toEqual(after);
  await view.navigate(origin); await ui.wait(`!!document.querySelector('${ui.grid}')`); expect(await ui.document()).toEqual(after);
  await ui.goTo("D3:F4"); await ui.value("Tea");
  const copied = await view.evaluate(`(() => {const data = new DataTransfer(); document.querySelector('${ui.grid}').dispatchEvent(new ClipboardEvent('copy', {bubbles: true, cancelable: true, clipboardData: data})); return data.getData('text/plain');})()`);
  expect(String(copied)).toBe("Tea\tRabat, Morocco\t12\nCoffee\tCasablanca\t8");
}

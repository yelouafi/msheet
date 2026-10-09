import {expect} from "bun:test";
import {openWorkbookBrowser} from "./workbook-browser";
async function wait(view: Bun.WebView, expression: string, expected: string) {
  const deadline = Date.now() + 6000;
  let actual = "";
  do {actual = String(await view.evaluate(expression)); if (actual === expected) return; await Bun.sleep(50);} while (Date.now() < deadline);
  expect(actual).toBe(expected);
}
async function libraryButton(view: Bun.WebView) {
  await view.click('[data-testid="app-menu-bar"] button[aria-controls="app-menu-file"]');
  await view.click('[data-command-id="file-workbooks"]');
  await wait(view, `!!document.querySelector('[data-testid="workbook-library"]') && !Array.from(document.querySelector('[data-testid="workbook-library"]').querySelectorAll('button')).find(button => button.textContent.trim() === 'New workbook').disabled`, "true");
}
async function rowButton(view: Bun.WebView, id: string, text: string) {
  await wait(view, `!!document.querySelector('[data-workbook-id="${id}"][data-testid="library-entry"]')`, "true");
  await view.evaluate(`Array.from(document.querySelector('[data-workbook-id="${id}"][data-testid="library-entry"]').querySelectorAll('button')).find(button => button.textContent.trim() === ${JSON.stringify(text)}).click()`);
}
const activeId = (view: Bun.WebView) => view.evaluate(`document.querySelector('[data-testid="workbook-workspace"]').dataset.workbookId`) as Promise<string>;

export async function exerciseWorkbookLibrary(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin), first = await activeId(view);
  await ui.goTo("A1"); await ui.paste("42\t=A1+1");
  await libraryButton(view); await ui.wait(`!!document.querySelector('[data-testid="workbook-library"]')`);
  await rowButton(view, first, "Rename");
  await view.evaluate(`(() => {const input = document.querySelector('[data-testid="workbook-library"] input'); Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, 'Budget'); input.dispatchEvent(new Event('input', {bubbles: true}));})()`);
  await view.evaluate(`document.querySelector('[data-testid="workbook-library"] form').dispatchEvent(new Event('submit', {bubbles: true, cancelable: true}))`);
  await ui.wait(`document.querySelector('[data-testid="workbook-name"]')?.textContent`, "Budget");
  await ui.wait(`!document.querySelector('[data-testid="workbook-library"] input')`);
  await rowButton(view, first, "Duplicate");
  await ui.wait(`document.querySelector('[data-testid="workbook-name"]')?.textContent`, "Budget (copy)");
  const copy = await activeId(view); expect(copy).not.toBe(first);
  await ui.goTo("A1"); await ui.paste("100");
  await libraryButton(view); await ui.wait(`document.querySelectorAll('[data-testid="library-entry"]').length`, "2");
  await rowButton(view, first, "Open"); await ui.wait(`!document.querySelector('[data-testid="workbook-library"]')`);
  await ui.goTo("A1"); await ui.value("42"); await ui.goTo("B1"); await ui.value("=A1+1");
  expect((await ui.cell(0, 1))?.value).toEqual({kind: "number", value: 43});
  await libraryButton(view); await rowButton(view, copy, "Delete");
  await ui.wait(`document.querySelector('[data-workbook-id="${copy}"][data-testid="library-entry"]').textContent.includes('Delete “')`);
  await rowButton(view, copy, "Delete"); await ui.wait(`document.querySelectorAll('[data-testid="library-entry"]').length`, "1");
  await view.evaluate(`Array.from(document.querySelector('[data-testid="workbook-library"]').querySelectorAll('button')).find(button => button.textContent.trim() === 'Close').click()`);
  const reopened = await openWorkbookBrowser(view, origin); expect(await activeId(view)).toBe(first);
  await reopened.goTo("A1"); await reopened.value("42");
  await libraryButton(view);
  await view.evaluate(`Array.from(document.querySelector('[data-testid="workbook-library"]').querySelectorAll('button')).find(button => button.textContent.trim() === 'New workbook').click()`);
  await ui.wait(`document.querySelector('[data-testid="workbook-workspace"]').dataset.workbookId !== '${first}'`);
  await ui.goTo("A1"); await ui.value(""); await libraryButton(view);
  await ui.wait(`document.querySelectorAll('[data-testid="library-entry"]').length`, "2");
  await Bun.write(new URL('../../../../.tmp/workbook-library.png', import.meta.url), await view.screenshot({format: "png"}));
}

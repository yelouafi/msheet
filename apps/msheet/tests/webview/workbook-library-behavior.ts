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
  const pristine = await activeId(view);
  // New from the library also closes the view when it reuses the current pristine blank.
  for (let repeat = 0; repeat < 2; repeat++) {
    await view.evaluate(`Array.from(document.querySelector('[data-testid="workbook-library"]').querySelectorAll('button')).find(button => button.textContent.trim() === 'New workbook').click()`);
    await ui.wait(`!document.querySelector('[role="dialog"]')`);
    expect(await activeId(view)).toBe(pristine);
    await ui.wait(`document.activeElement === document.querySelector('[data-testid="workbook-grid"]')`);
    await libraryButton(view); await ui.wait(`document.querySelectorAll('[data-testid="library-entry"]').length`, "2");
  }
  await Bun.write(new URL('../../../../.tmp/workbook-library.png', import.meta.url), await view.screenshot({format: "png"}));
}


export async function exerciseWorkbookFileReopen(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin);
  await view.evaluate(`window.__reopenFile = (async () => {
    const db = await new Promise(resolve => {const request = indexedDB.open('msheet-workbook-library', 1); request.onsuccess = () => resolve(request.result);});
    try {
      const bytes = await new Promise(resolve => {const tx = db.transaction('documents'); const request = tx.objectStore('documents').getAll(); tx.oncomplete = () => resolve(request.result[0]);});
      return new File([bytes], 'Plan.msheet', {lastModified: 1234});
    } finally {db.close();}
  })()`);
  const count = () => view.evaluate(`(async () => {
    const db = await new Promise(resolve => {const request = indexedDB.open('msheet-workbook-library', 1); request.onsuccess = () => resolve(request.result);});
    try {return await new Promise(resolve => {const tx = db.transaction('metadata'); const request = tx.objectStore('metadata').count(); tx.oncomplete = () => resolve(request.result);});}
    finally {db.close();}
  })()`);
  const open = async (differentSize = false) => {
    await view.evaluate(`(async () => {
      const original = await window.__reopenFile;
      const file = ${differentSize} ? new File([original, ' '], original.name, {lastModified: 1234}) : original;
      const input = document.querySelector('[data-testid="workbook-open-file"]'), data = new DataTransfer(); data.items.add(file);
      input.files = data.files; input.dispatchEvent(new Event('change', {bubbles: true}));
    })()`);
  };
  const choose = async (label: string) => {
    await view.evaluate(`Array.from(document.querySelector('[data-testid="workbook-reopen-dialog"]').querySelectorAll('button')).find(button => button.textContent === ${JSON.stringify(label)}).click()`);
    await ui.wait(`!document.querySelector('[role="dialog"]')`);
  };
  await open(); await ui.wait(`!!document.querySelector('[data-testid="workbook-file-opened"]')`);
  const imported = await activeId(view); expect(await count()).toBe(2);
  await open(); await ui.wait(`document.activeElement?.textContent`, "Open saved copy");
  await Bun.write(new URL("../../../../.tmp/workbook-reopen.png", import.meta.url), await view.screenshot({format: "png"}));
  await choose("Open saved copy"); expect(await activeId(view)).toBe(imported); expect(await count()).toBe(2);
  // A byte-size difference is enough for a name-only match. Cancel avoids parsing the changed file.
  await open(true); await ui.wait(`document.activeElement?.textContent`, "Keep both");
  await choose("Cancel"); expect(await count()).toBe(2); expect(await activeId(view)).toBe(imported);
  await open(); await ui.wait(`document.activeElement?.textContent`, "Open saved copy"); await choose("Keep both");
  await ui.wait(`document.querySelector('[data-testid="workbook-workspace"]').dataset.workbookId !== '${imported}'`);
  expect(await count()).toBe(3);
  await open(); await ui.wait(`document.activeElement?.textContent`, "Open saved copy"); const previous = await activeId(view);
  await choose("Replace saved copy");
  await ui.wait(`document.querySelector('[data-testid="workbook-workspace"]').dataset.workbookId !== '${previous}'`);
  expect(await count()).toBe(3);
  await ui.wait(`!!document.querySelector('[data-testid="workbook-file-opened"]')`);
}

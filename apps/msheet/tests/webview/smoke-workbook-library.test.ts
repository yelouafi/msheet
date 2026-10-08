import {expect, test} from "bun:test";
import {origin, captureFailure, ensureWebviewTmpDir, waitForExpression, ROOT_DIR} from "./harness";
import {openWorkbookBrowser} from "./workbook-browser";

async function libraryButton(view: Bun.WebView) {
  await view.click('[data-testid="app-menu-bar"] button[aria-controls="app-menu-file"]');
  await view.click('[data-command-id="file-workbooks"]');
  await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-library"]') && !Array.from(document.querySelector('[data-testid="workbook-library"]').querySelectorAll('button')).find(button => button.textContent.trim() === 'New workbook').disabled`, "true");
}
async function rowButton(view: Bun.WebView, id: string, text: string) {
  await waitForExpression(view, `!!document.querySelector('[data-workbook-id="${id}"][data-testid="library-entry"]')`, "true");
  await view.evaluate(`Array.from(document.querySelector('[data-workbook-id="${id}"][data-testid="library-entry"]').querySelectorAll('button')).find(button => button.textContent.trim() === ${JSON.stringify(text)}).click()`);
}
const activeId = (view: Bun.WebView) => view.evaluate(`document.querySelector('[data-testid="workbook-workspace"]').dataset.workbookId`) as Promise<string>;

test("browser library creates, renames, duplicates, opens and deletes separate workbooks and restores the active one", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  try {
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
    await Bun.write(`${ROOT_DIR}/.tmp/workbook-library.png`, await view.screenshot({format: "png"}));
  } catch (error) {await captureFailure(view, "workbook-library-failure"); throw error;}
}, 30_000);

test("IndexedDB transactions keep documents and metadata atomic and reject stale updates", async () => {
  await using view = new Bun.WebView({width: 800, height: 600, dataStore: "ephemeral"});
  await openWorkbookBrowser(view, origin);
  const result = await view.evaluate(`(async () => {
    const {IndexedDbWorkbookLibrary} = await import('/src/browser-persistence/workbook-library.ts');
    const repository = new IndexedDbWorkbookLibrary(indexedDB), other = new IndexedDbWorkbookLibrary(indexedDB);
    const record = await repository.create('native document', 'One');
    const outcomes = await Promise.allSettled([repository.save(record.entry.id, 1, 'winner one', 'First'), other.save(record.entry.id, 1, 'winner two', 'Second')]);
    const winner = await repository.get(record.entry.id);
    const put = IDBObjectStore.prototype.put;
    try {
      IDBObjectStore.prototype.put = function(...args) {if (this.name === 'documents') throw new DOMException('Simulated quota failure', 'QuotaExceededError'); return put.apply(this, args);};
      try {await repository.save(record.entry.id, winner.entry.version, 'failed document', 'Failed name');} catch {}
    } finally {IDBObjectStore.prototype.put = put;}
    const rollbackUnchanged = JSON.stringify(await repository.get(record.entry.id)) === JSON.stringify(winner);
    const successful = outcomes.filter(result => result.status === 'fulfilled').length;
    const rejected = outcomes.filter(result => result.status === 'rejected').length;
    await repository.remove(record.entry.id, winner.entry.version);
    let resurrected = false; try {await other.save(record.entry.id, winner.entry.version, 'resurrected', 'Oops'); resurrected = true;} catch {}
    return {successful, rejected, version: winner.entry.version, consistent: winner.document === (winner.entry.name === 'First' ? 'winner one' : 'winner two'), rollbackUnchanged, resurrected};
  })()`);
  expect(result).toEqual({successful: 1, rejected: 1, version: 2, consistent: true, rollbackUnchanged: true, resurrected: false});
}, 30_000);

import {exerciseWorkbookLibrary} from "./workbook-library-behavior";
import {expect, test} from "bun:test";
import {origin, captureFailure, ensureWebviewTmpDir} from "./harness";
import {openWorkbookBrowser} from "./workbook-browser";

test("browser library creates, renames, duplicates, opens and deletes separate workbooks and restores the active one", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  try {await exerciseWorkbookLibrary(view, origin);}
  catch (error) {await captureFailure(view, "workbook-library-failure"); throw error;}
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

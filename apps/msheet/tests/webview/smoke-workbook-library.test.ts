import {exerciseWorkbookLibrary, exerciseWorkbookFileReopen, exerciseWorkbookLibraryTable, captureWorkbookLibraryTable, captureOpenRecent, openRecentWithKeyboard} from "./workbook-library-behavior";
import {expect, test} from "bun:test";
import {origin, captureFailure, ensureWebviewTmpDir} from "./harness";
import {openWorkbookBrowser} from "./workbook-browser";

test("browser library creates, renames, duplicates, opens and deletes separate workbooks and restores the active one", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  try {await exerciseWorkbookLibrary(view, origin);}
  catch (error) {await captureFailure(view, "workbook-library-failure"); throw error;}
}, 30_000);

test("library table fits 800x600, scrolls its body under the header, searches, sorts and clears search on Escape", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 800, height: 600, dataStore: "ephemeral"});
  try {await exerciseWorkbookLibraryTable(view, origin);}
  catch (error) {await captureFailure(view, "workbook-library-table-failure"); throw error;}
}, 30_000);

test("library table grows with its rows in a large window and keeps French headers on one line at 800x600", async () => {
  await ensureWebviewTmpDir();
  {
    await using view = new Bun.WebView({width: 1280, height: 800, dataStore: "ephemeral"});
    try {
      const layout = await captureWorkbookLibraryTable(view, origin, {language: "en", rows: 13, screenshot: "workbook-library-table-1280.png"});
      expect(layout).toMatchObject({fits: true, emptyUnderRows: 0, headersWrap: false, headerStays: true});
      expect(layout.gapToFooter as number).toBeLessThanOrEqual(20);
    } catch (error) {await captureFailure(view, "workbook-library-table-1280-failure"); throw error;}
  }
  await using view = new Bun.WebView({width: 800, height: 600, dataStore: "ephemeral"});
  try {
    const layout = await captureWorkbookLibraryTable(view, origin, {language: "fr", rows: 13, screenshot: "workbook-library-table-fr-800.png"});
    expect(layout).toMatchObject({fits: true, scrolls: true, headersWrap: false, headerStays: true});
  } catch (error) {await captureFailure(view, "workbook-library-table-fr-failure"); throw error;}
}, 30_000);

test("File > Open recent lists other workbooks newest first in English and French, opens the newest from the keyboard, and shows an empty state", async () => {
  await ensureWebviewTmpDir();
  const long = "Consolidated quarterly budget forecast for the northern region";
  const names = ["Travel", "Budget", long, "Quarterly report", "Invoices", "Budget"];
  // Last saved, without the year in the current year: "Dec 14, 9:13 AM" (WebKit may join date and time with " at ").
  const saved = / · \w{3} \d{1,2}(, 2\d{3})?(,| at) \d{1,2}:\d{2}\s[AP]M$/;
  {
    await using view = new Bun.WebView({width: 1280, height: 800, dataStore: "ephemeral"});
    try {
      const {rows, fits, opensRight, contained, ids} = await captureOpenRecent(view, origin, {language: "en", names, screenshot: "open-recent-en.png"});
      expect(rows.map(row => row.split(" · ")[0])).toEqual(["Budget", "Invoices", "Quarterly report", long, "Budget", "Travel"]);
      expect(rows.filter(row => !saved.test(row))).toEqual([]);
      expect([fits, opensRight, contained]).toEqual([true, true, true]);
      await openRecentWithKeyboard(view, ids[ids.length - 1]!);
    } catch (error) {await captureFailure(view, "open-recent-en-failure"); throw error;}
  }
  {
    await using view = new Bun.WebView({width: 1280, height: 800, dataStore: "ephemeral"});
    try {
      const {rows, fits, contained} = await captureOpenRecent(view, origin, {language: "fr", names, screenshot: "open-recent-fr.png"});
      expect(rows.map(row => row.split(" · ")[0])).toEqual(["Budget", "Invoices", "Quarterly report", long, "Budget", "Travel"]);
      expect(await view.evaluate(`document.querySelector('[data-testid="app-menu-submenu-file-open-recent"]').textContent`)).toBe("Classeurs récents");
      expect([fits, contained]).toEqual([true, true]);
    } catch (error) {await captureFailure(view, "open-recent-fr-failure"); throw error;}
  }
  await using view = new Bun.WebView({width: 1280, height: 800, dataStore: "ephemeral"});
  try {
    const {rows} = await captureOpenRecent(view, origin, {language: "en", names: [], screenshot: "open-recent-empty-en.png"});
    expect(rows).toEqual(["No other workbooks (disabled)"]);
  } catch (error) {await captureFailure(view, "open-recent-empty-failure"); throw error;}
}, 60_000);

test("IndexedDB transactions keep documents and metadata atomic and reject stale updates", async () => {
  await using view = new Bun.WebView({width: 800, height: 600, dataStore: "ephemeral"});
  await openWorkbookBrowser(view, origin);
  const result = await view.evaluate(`(async () => {
    const {IndexedDbWorkbookLibrary} = await import('/src/browser-persistence/workbook-library.ts');
    const repository = new IndexedDbWorkbookLibrary(indexedDB), other = new IndexedDbWorkbookLibrary(indexedDB);
    const record = await repository.create(new Uint8Array([1, 2, 3]), 'One');
    const outcomes = await Promise.allSettled([repository.save(record.entry.id, 1, new Uint8Array([0x1f, 0x8b, 0xff, 0x00]), 'First'), other.save(record.entry.id, 1, new Uint8Array([4, 5, 6]), 'Second')]);
    const winner = await repository.get(record.entry.id);
    const put = IDBObjectStore.prototype.put;
    try {
      IDBObjectStore.prototype.put = function(...args) {if (this.name === 'documents') throw new DOMException('Simulated quota failure', 'QuotaExceededError'); return put.apply(this, args);};
      try {await repository.save(record.entry.id, winner.entry.version, new Uint8Array([7, 8]), 'Failed name');} catch {}
    } finally {IDBObjectStore.prototype.put = put;}
    const rollbackUnchanged = JSON.stringify(await repository.get(record.entry.id)) === JSON.stringify(winner);
    const successful = outcomes.filter(result => result.status === 'fulfilled').length;
    const rejected = outcomes.filter(result => result.status === 'rejected').length;
    await repository.remove(record.entry.id, winner.entry.version);
    let resurrected = false; try {await other.save(record.entry.id, winner.entry.version, new Uint8Array([9]), 'Oops'); resurrected = true;} catch {}
    return {successful, rejected, version: winner.entry.version, consistent: JSON.stringify(Array.from(winner.document)) === JSON.stringify(winner.entry.name === 'First' ? [0x1f, 0x8b, 0xff, 0x00] : [4, 5, 6]), rollbackUnchanged, resurrected};
  })()`);
  expect(result).toEqual({successful: 1, rejected: 1, version: 2, consistent: true, rollbackUnchanged: true, resurrected: false});
}, 30_000);


test("reopening a disk file offers saved, keep-both, replace and cancel choices", async () => {
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  try {await exerciseWorkbookFileReopen(view, origin);}
  catch (error) {await captureFailure(view, "workbook-reopen-failure"); throw error;}
}, 30_000);

import {expect, test} from "bun:test";
import {SpreadsheetEngine} from "@msheet/workbook";
import {origin, waitForExpression, captureFailure, ensureWebviewTmpDir} from "./harness";
test("startup migrates authoritative legacy recovery once and preserves both originals", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1200, height: 800, dataStore: "ephemeral"});
  try {
    await view.navigate(origin + "/?workbookRuntime=1");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
    const engine = new SpreadsheetEngine({persistence: null}), id = engine.getState().sheetOrder[0]!;
    engine.setCellInput(id, 0, 0, "Old primary");
    const primary = JSON.stringify(engine.createPersistedState());
    engine.setCellInput(id, 0, 0, "Recovered latest");
    const recovery = JSON.stringify({...engine.createPersistedState(), activeSheetId: id});
    await view.evaluate(`(async () => {
      const {IndexedDbPersistenceBackend} = await import('/src/browser-persistence/backend.ts');
      await new IndexedDbPersistenceBackend(indexedDB).save(${JSON.stringify(primary)});
      localStorage.setItem('msheet-data', ${JSON.stringify(recovery)});
      localStorage.setItem('msheet-data-recovery-authoritative', '1');
    })()`);
    await view.navigate(origin + "/?workbookRuntime=1");
    await waitForExpression(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === 'Recovered latest' && document.querySelector('[role="status"]')?.textContent === 'Saved locally'`, "true");
    expect(await view.evaluate(`!!document.querySelector('[role="note"]')`)).toBe(true);
    expect(await view.evaluate(`(async () => {
      const {IndexedDbPersistenceBackend} = await import('/src/browser-persistence/backend.ts');
      return (await new IndexedDbPersistenceBackend(indexedDB).load()).includes('Old primary') && localStorage.getItem('msheet-data').includes('Recovered latest') && localStorage.getItem('msheet-data-recovery-authoritative') === '1';
    })()`)).toBe(true);
    await Bun.write(new URL('../../../../.tmp/workbook-save-migration-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    await view.evaluate(`localStorage.setItem('msheet-data', '{broken')`);
    await view.navigate(origin + "/?workbookRuntime=1");
    await waitForExpression(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === 'Recovered latest'`, "true");
    expect(await view.evaluate(`performance.getEntriesByType('resource').filter(entry => entry.name.includes('/store/spreadsheet-store')).map(entry => entry.name)`)).toEqual([]);
    expect(await view.evaluate(`!!document.querySelector('[role="note"]')`)).toBe(false);
  } catch (error) {await captureFailure(view, "workbook-save-migration"); throw error;}
}, 60_000);

test("a non-text native record blocks startup without overwriting saved data", async () => {
  await using view = new Bun.WebView({width: 800, height: 600, dataStore: "ephemeral"});
  await view.navigate(origin + "/?workbookRuntime=1");
  await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
  await view.evaluate(`(async () => {
    const database = await new Promise((resolve, reject) => {const request = indexedDB.open('msheet-persistence', 1); request.onsuccess = () => resolve(request.result); request.onerror = () => reject(request.error);});
    await new Promise((resolve, reject) => {const tx = database.transaction('workbooks', 'readwrite'); tx.objectStore('workbooks').put({unexpected: true}, 'workbook-runtime-v2-autosave'); tx.oncomplete = resolve; tx.onerror = reject;}); database.close();
  })()`);
  await view.navigate(origin + "/?workbookRuntime=1");
  await waitForExpression(view, `document.querySelector('[role="alert"]')?.textContent.includes('Unable to load spreadsheet')`, "true");
  expect(await view.evaluate(`!!document.querySelector('[data-testid="workbook-grid"]')`)).toBe(false);
  expect(await view.evaluate(`(async () => {
    const database = await new Promise(resolve => {const request = indexedDB.open('msheet-persistence', 1); request.onsuccess = () => resolve(request.result);});
    const value = await new Promise(resolve => {const request = database.transaction('workbooks').objectStore('workbooks').get('workbook-runtime-v2-autosave'); request.onsuccess = () => resolve(request.result);}); database.close(); return value.unexpected;
  })()`)).toBe(true);
}, 30_000);

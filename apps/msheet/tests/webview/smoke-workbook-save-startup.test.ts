import {expect, test} from "bun:test";
import {origin, waitForExpression} from "./harness";

test("startup ignores obsolete saves without changing their stored records", async () => {
  await using view = new Bun.WebView({width: 1200, height: 800, dataStore: "ephemeral"});
  await view.navigate(origin + "/");
  await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
  const primary = '{"obsolete":"Old primary"}', recovery = '{"obsolete":"Recovered latest"}';
  await view.evaluate(`(async () => {
    const {IndexedDbPersistenceBackend} = await import('/src/browser-persistence/backend.ts');
    await new IndexedDbPersistenceBackend(indexedDB).save(${JSON.stringify(primary)});
    localStorage.setItem('msheet-data', ${JSON.stringify(recovery)});
    localStorage.setItem('msheet-data-recovery-authoritative', '1');
  })()`);
  await view.navigate(origin + "/");
  await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
  expect(await view.evaluate(`document.querySelector('textarea[aria-label="Formula bar"]')?.value`)).toBe("");
  expect(await view.evaluate(`!!document.querySelector('[role="alert"]')`)).toBe(false);
  expect(await view.evaluate(`(async () => {
    const {IndexedDbPersistenceBackend} = await import('/src/browser-persistence/backend.ts');
    return {primary: await new IndexedDbPersistenceBackend(indexedDB).load(),
      current: await new IndexedDbPersistenceBackend(indexedDB, 'workbook-runtime-v2-autosave').load(),
      recovery: localStorage.getItem('msheet-data'), flag: localStorage.getItem('msheet-data-recovery-authoritative')};
  })()`)).toEqual({primary, current: null, recovery, flag: "1"});
}, 30_000);

test("a non-text native record blocks startup without overwriting saved data", async () => {
  await using view = new Bun.WebView({width: 800, height: 600, dataStore: "ephemeral"});
  await view.navigate(origin + "/");
  await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
  await view.evaluate(`(async () => {
    const database = await new Promise((resolve, reject) => {const request = indexedDB.open('msheet-persistence', 1); request.onsuccess = () => resolve(request.result); request.onerror = () => reject(request.error);});
    await new Promise((resolve, reject) => {const tx = database.transaction('workbooks', 'readwrite'); tx.objectStore('workbooks').put({unexpected: true}, 'workbook-runtime-v2-autosave'); tx.oncomplete = resolve; tx.onerror = reject;}); database.close();
  })()`);
  await view.navigate(origin + "/");
  await waitForExpression(view, `document.querySelector('[role="alert"]')?.textContent.includes('Unable to load spreadsheet')`, "true");
  expect(await view.evaluate(`!!document.querySelector('[data-testid="workbook-grid"]')`)).toBe(false);
  expect(await view.evaluate(`(async () => {
    const database = await new Promise(resolve => {const request = indexedDB.open('msheet-persistence', 1); request.onsuccess = () => resolve(request.result);});
    const value = await new Promise(resolve => {const request = database.transaction('workbooks').objectStore('workbooks').get('workbook-runtime-v2-autosave'); request.onsuccess = () => resolve(request.result);}); database.close(); return value.unexpected;
  })()`)).toBe(true);
}, 30_000);

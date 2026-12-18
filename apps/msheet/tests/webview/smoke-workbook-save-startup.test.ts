import {writeActiveLibraryDocument} from "./workbook-library-storage";
import {expect, test} from "bun:test";
import {origin, waitForExpression} from "./harness";
import {LIBRARY_DATABASE_VERSION} from "../../src/browser-persistence/workbook-library";

// Deliberately seed obsolete storage to prove startup ignores it and preserves its records.
test("startup ignores obsolete saves without changing their stored records", async () => {
  await using view = new Bun.WebView({width: 1200, height: 800, dataStore: "ephemeral"});
  await view.navigate(origin + "/");
  await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
  const primary = '{"obsolete":"Old primary"}', recovery = '{"obsolete":"Recovered latest"}';
  await view.evaluate(`(async () => {
    await new Promise((resolve, reject) => {
      const open = indexedDB.open('msheet-persistence', 1);
      open.onupgradeneeded = () => open.result.createObjectStore('workbooks');
      open.onerror = () => reject(open.error);
      open.onsuccess = () => {const db = open.result, tx = db.transaction('workbooks', 'readwrite');
        tx.objectStore('workbooks').put(new TextEncoder().encode(${JSON.stringify(primary)}), 'autosave');
        tx.oncomplete = () => {db.close(); resolve();}; tx.onabort = () => reject(tx.error);};
    });
    localStorage.setItem('msheet-data', ${JSON.stringify(recovery)});
    localStorage.setItem('msheet-data-recovery-authoritative', '1');
  })()`);
  await view.navigate(origin + "/");
  await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
  expect(await view.evaluate(`document.querySelector('textarea[aria-label="Formula bar"]')?.value`)).toBe("");
  expect(await view.evaluate(`!!document.querySelector('[role="alert"]')`)).toBe(false);
  expect(await view.evaluate(`(async () => {
    return await new Promise((resolve, reject) => {
      const open = indexedDB.open('msheet-persistence', 1);
      open.onerror = () => reject(open.error);
      open.onsuccess = () => {const db = open.result, tx = db.transaction('workbooks');
        const primary = tx.objectStore('workbooks').get('autosave'), current = tx.objectStore('workbooks').get('workbook-runtime-v2-autosave');
        tx.oncomplete = () => {db.close(); resolve({primary: new TextDecoder().decode(primary.result), current: current.result ?? null,
          recovery: localStorage.getItem('msheet-data'), flag: localStorage.getItem('msheet-data-recovery-authoritative')});};
        tx.onabort = () => reject(tx.error);};
    });
  })()`)).toEqual({primary, current: null, recovery, flag: "1"});
}, 30_000);

test("a non-byte native record starts a blank workbook without overwriting saved data", async () => {
  await using view = new Bun.WebView({width: 800, height: 600, dataStore: "ephemeral"});
  await view.navigate(origin + "/");
  await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
  await view.evaluate(writeActiveLibraryDocument({unexpected: true}));
  await view.navigate(origin + "/");
  await waitForExpression(view, `document.querySelector('[data-testid="unopenable-workbook-notice"]')?.textContent.includes('could not be opened')`, "true");
  expect(await view.evaluate(`!!document.querySelector('[data-testid="workbook-grid"]')`)).toBe(true);
  expect(await view.evaluate(`new Promise(resolve => {
    const open = indexedDB.open('msheet-workbook-library', ${LIBRARY_DATABASE_VERSION});
    open.onsuccess = () => {const db = open.result, request = db.transaction('documents').objectStore('documents').getAll();
      request.onsuccess = () => {db.close(); resolve(request.result.filter(value => value?.unexpected === true));};};
  })`)).toEqual([{unexpected: true}]);
}, 30_000);

test("an unopenable stored workbook starts a new one with a notice and keeps the stored copy", async () => {
  await using view = new Bun.WebView({width: 1200, height: 800, dataStore: "ephemeral"});
  await view.navigate(origin + "/");
  await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
  await view.evaluate(writeActiveLibraryDocument("not a workbook", false));
  await view.navigate(origin + "/");
  await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
  expect(await view.evaluate(`document.querySelector('[data-testid="unopenable-workbook-notice"]')?.textContent.includes('could not be opened')`)).toBe(true);
  expect(await view.evaluate(`(async () => {
    const open = indexedDB.open('msheet-workbook-library', ${LIBRARY_DATABASE_VERSION});
    const db = await new Promise(resolve => {open.onsuccess = () => resolve(open.result);});
    const values = await new Promise(resolve => {const request = db.transaction('documents').objectStore('documents').getAll(); request.onsuccess = () => resolve(request.result);});
    db.close(); return values.includes('not a workbook') && values.length;
  })()`)).toBe(2);
}, 30_000);

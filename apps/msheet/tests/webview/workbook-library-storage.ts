/** JSON-text fixture helpers for this uncompressed native slice; decode only in tests. */
export const readActiveLibraryRecord = `new Promise((resolve, reject) => {
  const open = indexedDB.open('msheet-workbook-library', 1);
  open.onerror = () => reject(open.error);
  open.onsuccess = () => {
    const db = open.result, tx = db.transaction(['preferences', 'metadata', 'documents'], 'readonly');
    let record = null;
    const active = tx.objectStore('preferences').get('activeId');
    active.onsuccess = () => {
      if (!active.result) return;
      const metadata = tx.objectStore('metadata').get(active.result), document = tx.objectStore('documents').get(active.result);
      document.onsuccess = () => {if (metadata.result) record = {entry: metadata.result, document: document.result instanceof Uint8Array ? new TextDecoder().decode(document.result) : document.result};};
    };
    tx.oncomplete = () => {db.close(); resolve(record);};
    tx.onabort = tx.onerror = () => {db.close(); reject(tx.error);};
  };
})`;
export const readActiveLibraryDocument = `(${readActiveLibraryRecord}).then(record => record?.document ?? null)`;
export const readActiveSplitPreferences = `localStorage.getItem('msheet-split-pane-preferences:' + document.querySelector('[data-testid="workbook-workspace"]').dataset.workbookId)`;
export function writeActiveLibraryDocument(raw: unknown, asBytes = true): string {
  return `new Promise((resolve, reject) => {
    const open = indexedDB.open('msheet-workbook-library', 1);
    open.onupgradeneeded = () => {for (const name of ['metadata', 'documents', 'preferences']) open.result.createObjectStore(name);};
    open.onerror = () => reject(open.error);
    open.onsuccess = () => {
      const db = open.result, tx = db.transaction(['preferences', 'metadata', 'documents'], 'readwrite');
      const active = tx.objectStore('preferences').get('activeId');
      active.onsuccess = () => {
        const id = active.result ?? crypto.randomUUID(), metadata = tx.objectStore('metadata').get(id);
        metadata.onsuccess = () => {
          const raw = ${JSON.stringify(raw)}, previous = metadata.result, now = Date.now(); let name = null;
          try {name = JSON.parse(raw).document?.settings?.workbookName ?? null;} catch {}
          tx.objectStore('metadata').put({id, name, fileName: null, createdAt: previous?.createdAt ?? now, updatedAt: now, version: (previous?.version ?? 0) + 1}, id);
          tx.objectStore('documents').put(typeof raw === 'string' && ${asBytes} ? new TextEncoder().encode(raw) : raw, id); tx.objectStore('preferences').put(id, 'activeId');
        };
      };
      tx.oncomplete = () => {db.close(); resolve(true);}; tx.onabort = tx.onerror = () => {db.close(); reject(tx.error);};
    };
  })`;
}

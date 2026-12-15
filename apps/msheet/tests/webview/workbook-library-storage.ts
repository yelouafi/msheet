import {LIBRARY_DATABASE_VERSION} from "../../src/browser-persistence/workbook-library";

/** Preserve stored file bytes; decode JSON separately for fixture assertions. */
const transformNativeTestBytes = `async (bytes, stream) => {
  const writer = stream.writable.getWriter(), reader = stream.readable.getReader();
  const reading = (async () => {const chunks = []; let length = 0;
    while (true) {const {done, value} = await reader.read(); if (done) break; chunks.push(value); length += value.length;}
    const result = new Uint8Array(length); let offset = 0;
    for (const chunk of chunks) {result.set(chunk, offset); offset += chunk.length;} return result;
  })();
  const writing = (async () => {await writer.write(bytes); await writer.close();})();
  const [result] = await Promise.all([reading, writing]); return result;
}`;
export const readActiveLibraryRecord = `new Promise((resolve, reject) => {
  const open = indexedDB.open('msheet-workbook-library', ${LIBRARY_DATABASE_VERSION});
  open.onerror = () => reject(open.error);
  open.onsuccess = () => {
    const db = open.result, tx = db.transaction(['preferences', 'metadata', 'documents'], 'readonly');
    let record = null;
    const active = tx.objectStore('preferences').get('activeId');
    active.onsuccess = () => {
      if (!active.result) return;
      const metadata = tx.objectStore('metadata').get(active.result), document = tx.objectStore('documents').get(active.result);
      document.onsuccess = () => {if (metadata.result) record = {entry: metadata.result, document: document.result};};
    };
    tx.oncomplete = () => {db.close(); resolve(record);};
    tx.onabort = tx.onerror = () => {db.close(); reject(tx.error);};
  };
})`;
/** Number arrays cross the WebView evaluation boundary without changing bytes. */
export const readActiveLibraryBytes = `(${readActiveLibraryRecord}).then(record => record?.document instanceof Uint8Array ? Array.from(record.document) : null)`;
export const readActiveLibraryDocument = `(${readActiveLibraryRecord}).then(async record => {
  const document = record?.document ?? null;
  return document instanceof Uint8Array
    ? new TextDecoder().decode(await (${transformNativeTestBytes})(document, new DecompressionStream('gzip'))) : document;
})`;
export const readActiveSplitPreferences = `localStorage.getItem('msheet-split-pane-preferences:' + document.querySelector('[data-testid="workbook-workspace"]').dataset.workbookId)`;
export function writeActiveLibraryDocument(raw: unknown, asBytes = true): string {
  return `(async () => {
    const raw = ${JSON.stringify(raw)};
    const payload = typeof raw === 'string' && ${asBytes}
      ? await (${transformNativeTestBytes})(new TextEncoder().encode(raw), new CompressionStream('gzip')) : raw;
    return new Promise((resolve, reject) => {
    const open = indexedDB.open('msheet-workbook-library', ${LIBRARY_DATABASE_VERSION});
    open.onupgradeneeded = () => {for (const name of ['metadata', 'documents', 'preferences', 'fileLinks', 'versions', 'versionBytes']) open.result.createObjectStore(name);};
    open.onerror = () => reject(open.error);
    open.onsuccess = () => {
      const db = open.result, tx = db.transaction(['preferences', 'metadata', 'documents'], 'readwrite');
      const active = tx.objectStore('preferences').get('activeId');
      active.onsuccess = () => {
        const id = active.result ?? crypto.randomUUID(), metadata = tx.objectStore('metadata').get(id);
        metadata.onsuccess = () => {
          const previous = metadata.result, now = Date.now(); let name = null;
          try {name = JSON.parse(raw).document?.settings?.workbookName ?? null;} catch {}
          tx.objectStore('metadata').put({id, name, fileName: null, createdAt: previous?.createdAt ?? now, updatedAt: now, version: (previous?.version ?? 0) + 1}, id);
          tx.objectStore('documents').put(payload, id); tx.objectStore('preferences').put(id, 'activeId');
        };
      };
      tx.oncomplete = () => {db.close(); resolve(true);}; tx.onabort = tx.onerror = () => {db.close(); reject(tx.error);};
    };
  });
  })()`;
}

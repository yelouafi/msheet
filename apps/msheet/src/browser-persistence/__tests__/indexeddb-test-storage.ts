import {IDBFactory} from "fake-indexeddb";
import {vi} from "vitest";
import {LIBRARY_DATABASE_NAME, LIBRARY_DATABASE_VERSION} from "../workbook-library";

export function installIndexedDb() {
  const factory = new IDBFactory();
  vi.stubGlobal("indexedDB", factory);
  // jsdom uses the host's structuredClone; browser IDB returns bytes in the
  // receiving realm. Keep that property in the fake, too.
  const clone = structuredClone;
  vi.stubGlobal("structuredClone", (value: unknown) => {
    const copied = clone(value);
    return ArrayBuffer.isView(copied) && copied.constructor.name === "Uint8Array"
      ? new Uint8Array(copied as Uint8Array) : copied;
  });
  return factory;
}

export async function storedDocument(factory: IDBFactory, id: string, replacement?: unknown) {
  const db = await new Promise<IDBDatabase>((resolve, reject) => {
    const request = factory.open(LIBRARY_DATABASE_NAME, LIBRARY_DATABASE_VERSION);
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });
  try {
    return await new Promise<unknown>((resolve, reject) => {
      const tx = db.transaction("documents", replacement === undefined ? "readonly" : "readwrite");
      const store = tx.objectStore("documents");
      if (replacement !== undefined) store.put(replacement, id);
      const request = store.get(id);
      tx.oncomplete = () => resolve(request.result);
      tx.onabort = tx.onerror = () => reject(tx.error);
    });
  } finally {db.close();}
}

/** Inspect raw stores even when catalog validation rejects a metadata record. */
export async function storedLibraryContents(factory: IDBFactory, metadata?: {id: string}) {
  const db = await new Promise<IDBDatabase>((resolve, reject) => {
    const request = factory.open(LIBRARY_DATABASE_NAME, LIBRARY_DATABASE_VERSION);
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });
  try {
    return await new Promise<{metadata: unknown[]; documents: unknown[]; preferences: unknown[]}>((resolve, reject) => {
      const tx = db.transaction(["metadata", "documents", "preferences"], metadata ? "readwrite" : "readonly");
      if (metadata) tx.objectStore("metadata").put(metadata, metadata.id);
      const entries = tx.objectStore("metadata").getAll(), documents = tx.objectStore("documents").getAll(), preferences = tx.objectStore("preferences").getAll();
      tx.oncomplete = () => resolve({metadata: entries.result, documents: documents.result, preferences: preferences.result});
      tx.onabort = tx.onerror = () => reject(tx.error);
    });
  } finally {db.close();}
}

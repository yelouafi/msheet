import type {BrowserPersistenceBackend} from "./backend";

export interface WorkbookLibraryEntry {
  id: string;
  name: string | null;
  fileName: string | null;
  createdAt: number;
  updatedAt: number;
  version: number;
}
export interface StoredWorkbook {entry: WorkbookLibraryEntry; document: string}
export class WorkbookLibraryConflict extends Error {
  constructor() {super("This workbook was changed or deleted in another tab. Download your copy before reopening it.");}
}
export interface WorkbookLibraryRepository {
  list(): Promise<WorkbookLibraryEntry[]>;
  get(id: string): Promise<StoredWorkbook>;
  create(document: string, name?: string | null, fileName?: string | null): Promise<StoredWorkbook>;
  save(id: string, version: number, document: string, name?: string): Promise<WorkbookLibraryEntry>;
  remove(id: string, version: number): Promise<void>;
  active(): Promise<string | null>;
  setActive(id: string): Promise<void>;
}

export const LIBRARY_STORAGE_KEY = "msheet-workbook-library";
export const LIBRARY_DATABASE_NAME = "msheet-workbook-library";
const sorted = (entries: WorkbookLibraryEntry[]) => entries.sort((a, b) => b.updatedAt - a.updatedAt || a.id.localeCompare(b.id));
function newWorkbook(document: string, name: string | null = null, fileName: string | null = null): StoredWorkbook {
  const now = Date.now();
  return {entry: {id: crypto.randomUUID(), name, fileName, createdAt: now, updatedAt: now, version: 1}, document};
}
function checkedEntry(value: unknown): WorkbookLibraryEntry {
  const entry = value as WorkbookLibraryEntry | undefined;
  if (!entry || typeof entry.id !== "string" || !entry.id || !(entry.name === null || typeof entry.name === "string")
    || !(entry.fileName === null || typeof entry.fileName === "string") || !Number.isFinite(entry.createdAt)
    || !Number.isFinite(entry.updatedAt) || !Number.isSafeInteger(entry.version) || entry.version < 1)
    throw new Error("Invalid workbook library metadata.");
  return entry;
}
function checkedWorkbook(value: unknown): StoredWorkbook {
  const record = value as StoredWorkbook | undefined;
  if (!record || typeof record.document !== "string") throw new Error("The saved workbook is missing or invalid.");
  checkedEntry(record.entry);
  return record;
}
function updated(record: StoredWorkbook, version: number, document: string, name?: string): StoredWorkbook {
  if (record.entry.version !== version) throw new WorkbookLibraryConflict();
  return {document, entry: {...record.entry, name: name ?? null, updatedAt: Date.now(), version: version + 1}};
}

/** The fallback stores one atomic envelope; never recover malformed storage by overwriting it. */
export class LocalStorageWorkbookLibrary implements WorkbookLibraryRepository {
  constructor(private readonly storage: Storage) {}
  private read(): {activeId: string | null; workbooks: StoredWorkbook[]} {
    const raw = this.storage.getItem(LIBRARY_STORAGE_KEY);
    if (raw === null) return {activeId: null, workbooks: []};
    const data = JSON.parse(raw);
    if (!data || !(data.activeId === null || typeof data.activeId === "string") || !Array.isArray(data.workbooks))
      throw new Error("Invalid workbook library.");
    data.workbooks.forEach(checkedWorkbook);
    if (new Set(data.workbooks.map((record: StoredWorkbook) => record.entry.id)).size !== data.workbooks.length)
      throw new Error("Duplicate workbook library IDs.");
    return data;
  }
  private async mutate<T>(change: (data: ReturnType<LocalStorageWorkbookLibrary["read"]>) => T): Promise<T> {
    const write = () => {const data = this.read(), result = change(data); this.storage.setItem(LIBRARY_STORAGE_KEY, JSON.stringify(data)); return result;};
    // Web Locks also serialize read/modify/write operations between fallback tabs.
    return typeof navigator !== "undefined" && navigator.locks ? navigator.locks.request(LIBRARY_STORAGE_KEY, async () => write()) : write();
  }
  async list() {return sorted(this.read().workbooks.map(record => record.entry));}
  async get(id: string) {const record = this.read().workbooks.find(record => record.entry.id === id); if (!record) throw new WorkbookLibraryConflict(); return record;}
  async create(document: string, name?: string | null, fileName?: string | null) {
    return this.mutate(data => {const record = newWorkbook(document, name, fileName); data.workbooks.push(record); return record;});
  }
  async save(id: string, version: number, document: string, name?: string) {
    return this.mutate(data => {
      const index = data.workbooks.findIndex(record => record.entry.id === id);
      if (index < 0) throw new WorkbookLibraryConflict();
      const record = updated(data.workbooks[index], version, document, name);
      data.workbooks[index] = record; return record.entry;
    });
  }
  async remove(id: string, version: number) {
    await this.mutate(data => {
      const record = data.workbooks.find(record => record.entry.id === id);
      if (!record || record.entry.version !== version) throw new WorkbookLibraryConflict();
      data.workbooks = data.workbooks.filter(record => record.entry.id !== id);
      if (data.activeId === id) data.activeId = null;
    });
  }
  async active() {return this.read().activeId;}
  async setActive(id: string) {
    await this.mutate(data => {if (!data.workbooks.some(record => record.entry.id === id)) throw new WorkbookLibraryConflict(); data.activeId = id;});
  }
}

/** Metadata and native documents commit in one transaction; list reads metadata only. */
export class IndexedDbWorkbookLibrary implements WorkbookLibraryRepository {
  private databasePromise: Promise<IDBDatabase> | null = null;
  constructor(private readonly factory: IDBFactory) {}
  private database() {
    if (this.databasePromise) return this.databasePromise;
    const opening = new Promise<IDBDatabase>((resolve, reject) => {
      const request = this.factory.open(LIBRARY_DATABASE_NAME, 1);
      request.onupgradeneeded = () => {
        for (const name of ["metadata", "documents", "preferences"]) request.result.createObjectStore(name);
      };
      request.onerror = () => reject(request.error);
      request.onsuccess = () => {
        const db = request.result;
        const forget = () => {if (this.databasePromise === opening) this.databasePromise = null;};
        db.onversionchange = () => {forget(); db.close();}; db.onclose = forget;
        resolve(db);
      };
    });
    this.databasePromise = opening;
    void opening.catch(() => {if (this.databasePromise === opening) this.databasePromise = null;});
    return opening;
  }
  private async transaction<T>(stores: string[], mode: IDBTransactionMode, run: (tx: IDBTransaction, result: (value: T) => void, fail: (error: unknown) => void) => void): Promise<T> {
    const db = await this.database();
    return new Promise<T>((resolve, reject) => {
      const tx = db.transaction(stores, mode); let value: T, failure: unknown;
      tx.oncomplete = () => resolve(value);
      tx.onabort = tx.onerror = () => reject(failure ?? tx.error ?? new Error("Workbook storage failed."));
      const fail = (error: unknown) => {failure = error; tx.abort();};
      try {run(tx, next => {value = next;}, fail);} catch (error) {fail(error);}
    });
  }
  async list() {
    return this.transaction<WorkbookLibraryEntry[]>(["metadata"], "readonly", (tx, result, fail) => {
      const request = tx.objectStore("metadata").getAll();
      request.onsuccess = () => {try {result(sorted(request.result.map(checkedEntry)));} catch (error) {fail(error);}};
    });
  }
  async get(id: string) {
    return this.transaction<StoredWorkbook>(["metadata", "documents"], "readonly", (tx, result, fail) => {
      const metadata = tx.objectStore("metadata").get(id), document = tx.objectStore("documents").get(id);
      document.onsuccess = () => {try {result(checkedWorkbook({entry: metadata.result, document: document.result}));} catch (error) {fail(error);}};
    });
  }
  async create(document: string, name?: string | null, fileName?: string | null) {
    const record = newWorkbook(document, name, fileName);
    return this.transaction<StoredWorkbook>(["metadata", "documents"], "readwrite", (tx, result) => {
      tx.objectStore("metadata").add(record.entry, record.entry.id);
      tx.objectStore("documents").add(record.document, record.entry.id); result(record);
    });
  }
  async save(id: string, version: number, document: string, name?: string) {
    return this.transaction<WorkbookLibraryEntry>(["metadata", "documents"], "readwrite", (tx, result, fail) => {
      const store = tx.objectStore("metadata"), request = store.get(id);
      request.onsuccess = () => {try {
        if (!request.result) throw new WorkbookLibraryConflict();
        const record = updated({entry: checkedEntry(request.result), document}, version, document, name);
        store.put(record.entry, id); tx.objectStore("documents").put(document, id); result(record.entry);
      } catch (error) {fail(error);}};
    });
  }
  async remove(id: string, version: number) {
    await this.transaction<void>(["metadata", "documents", "preferences"], "readwrite", (tx, result, fail) => {
      const store = tx.objectStore("metadata"), request = store.get(id);
      request.onsuccess = () => {try {
        if (!request.result || checkedEntry(request.result).version !== version) throw new WorkbookLibraryConflict();
        store.delete(id); tx.objectStore("documents").delete(id);
        const preference = tx.objectStore("preferences"), active = preference.get("activeId");
        active.onsuccess = () => {if (active.result === id) preference.delete("activeId");};
        result();
      } catch (error) {fail(error);}};
    });
  }
  async active() {
    return this.transaction<string | null>(["preferences"], "readonly", (tx, result, fail) => {
      const request = tx.objectStore("preferences").get("activeId");
      request.onsuccess = () => {if (request.result !== undefined && typeof request.result !== "string") fail(new Error("Invalid active workbook ID.")); else result(request.result ?? null);};
    });
  }
  async setActive(id: string) {
    await this.transaction<void>(["metadata", "preferences"], "readwrite", (tx, result, fail) => {
      const request = tx.objectStore("metadata").get(id);
      request.onsuccess = () => {if (!request.result) {fail(new WorkbookLibraryConflict()); return;} tx.objectStore("preferences").put(id, "activeId"); result();};
    });
  }
}

/** This binding never changes IDs, including while serialization or a write is pending. */
export function createLibraryPersistenceBackend(repository: WorkbookLibraryRepository, record: StoredWorkbook,
  onSaved: (entry: WorkbookLibraryEntry) => void): BrowserPersistenceBackend {
  let version = record.entry.version;
  return {
    async load() {return record.document;},
    async save(document, name) {const entry = await repository.save(record.entry.id, version, document, name); version = entry.version; onSaved(entry);},
  };
}

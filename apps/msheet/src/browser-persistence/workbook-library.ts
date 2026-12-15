import type {BrowserPersistenceBackend} from "./backend";

export interface WorkbookLibrarySource {name: string; size: number; lastModified: number}
export interface WorkbookLibraryEntry {
  id: string;
  name: string | null;
  fileName: string | null;
  source: WorkbookLibrarySource | null;
  /** The stored document's byte length, set by the repository on create and save; null only when a record lacks the field. */
  size: number | null;
  createdAt: number;
  updatedAt: number;
  version: number;
}
export interface StoredWorkbook {entry: WorkbookLibraryEntry; document: Uint8Array}
export class WorkbookLibraryConflict extends Error {
  constructor() {super("This workbook was changed or deleted in another tab. Download your copy before reopening it.");}
}
export interface WorkbookLibraryRepository {
  list(): Promise<WorkbookLibraryEntry[]>;
  get(id: string): Promise<StoredWorkbook>;
  create(document: Uint8Array, name?: string | null, fileName?: string | null, source?: File): Promise<StoredWorkbook>;
  save(id: string, version: number, document: Uint8Array, name?: string): Promise<WorkbookLibraryEntry>;
  remove(id: string, version: number): Promise<void>;
  active(): Promise<string | null>;
  setActive(id: string): Promise<void>;
}

export const LIBRARY_DATABASE_NAME = "msheet-workbook-library";
const sorted = (entries: WorkbookLibraryEntry[]) => entries.sort((a, b) => b.updatedAt - a.updatedAt || a.id.localeCompare(b.id));
const validSize = (size: unknown): size is number => Number.isSafeInteger(size) && (size as number) >= 0;
const validSource = (source: Partial<Record<keyof WorkbookLibrarySource, unknown>>): source is WorkbookLibrarySource =>
  typeof source.name === "string" && validSize(source.size) && Number.isFinite(source.lastModified);
/** A File-like without a usable fingerprint (non-browser or synthetic files) is stored without one. */
function fileSource(file: File | undefined): WorkbookLibrarySource | null {
  if (!file) return null;
  const source = {name: file.name, size: file.size, lastModified: file.lastModified};
  return validSource(source) ? source : null;
}
function newWorkbook(document: Uint8Array, name: string | null = null, fileName: string | null = null, file?: File): StoredWorkbook {
  const now = Date.now();
  return {entry: {id: crypto.randomUUID(), name, fileName, source: fileSource(file), size: document.byteLength, createdAt: now, updatedAt: now, version: 1}, document: new Uint8Array(document)};
}
function checkedEntry(value: unknown): WorkbookLibraryEntry {
  const entry = value as WorkbookLibraryEntry | undefined;
  if (!entry || typeof entry.id !== "string" || !entry.id || !(entry.name === null || typeof entry.name === "string")
    || !(entry.fileName === null || typeof entry.fileName === "string") || !Number.isFinite(entry.createdAt)
    || !Number.isFinite(entry.updatedAt) || !Number.isSafeInteger(entry.version) || entry.version < 1)
    throw new Error("Invalid workbook library metadata.");
  const source = entry.source;
  if ("source" in entry && source !== null && (typeof source !== "object" || !source || !validSource(source)))
    throw new Error("Invalid workbook library metadata.");
  if ("size" in entry && !validSize(entry.size)) throw new Error("Invalid workbook library metadata.");
  return {...entry, source: source ?? null, size: entry.size ?? null};
}
function checkedWorkbook(value: unknown): StoredWorkbook {
  const record = value as StoredWorkbook | undefined;
  if (!record || !(record.document instanceof Uint8Array)) throw new Error("The saved workbook is missing or invalid.");
  return {...record, entry: checkedEntry(record.entry)};
}
function updated(record: StoredWorkbook, version: number, document: Uint8Array, name?: string): StoredWorkbook {
  if (record.entry.version !== version) throw new WorkbookLibraryConflict();
  return {document, entry: {...record.entry, name: name ?? null, size: document.byteLength, updatedAt: Date.now(), version: version + 1}};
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
      document.onsuccess = () => {try {
        if (metadata.result === undefined) throw new WorkbookLibraryConflict();
        result(checkedWorkbook({entry: metadata.result, document: document.result}));
      } catch (error) {fail(error);}};
    });
  }
  async create(document: Uint8Array, name?: string | null, fileName?: string | null, source?: File) {
    if (!(document instanceof Uint8Array)) throw new Error("Workbook document must be a Uint8Array.");
    const record = newWorkbook(document, name, fileName, source);
    return this.transaction<StoredWorkbook>(["metadata", "documents"], "readwrite", (tx, result) => {
      tx.objectStore("metadata").add(record.entry, record.entry.id);
      tx.objectStore("documents").add(record.document, record.entry.id); result(record);
    });
  }
  async save(id: string, version: number, document: Uint8Array, name?: string) {
    if (!(document instanceof Uint8Array)) throw new Error("Workbook document must be a Uint8Array.");
    document = new Uint8Array(document);
    return this.transaction<WorkbookLibraryEntry>(["metadata", "documents"], "readwrite", (tx, result, fail) => {
      const store = tx.objectStore("metadata"), request = store.get(id);
      request.onsuccess = () => {try {
        if (!request.result) throw new WorkbookLibraryConflict();
        const record = updated({entry: checkedEntry(request.result), document}, version, document, name);
        store.put(record.entry, id); tx.objectStore("documents").put(record.document, id); result(record.entry);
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

import type {BrowserPersistenceBackend} from "./backend";
import {fileFingerprint, type WorkbookFileFingerprint, type WorkbookFileHandle} from "./workbook-file-access";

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
/**
 * The disk file a workbook is linked to. `version` is the entry version whose bytes the file holds (null: not yet
 * written by this workbook); `fingerprint` is the file after msheet last read or wrote it (null: unknown, so the next
 * write asks before overwriting).
 */
export interface WorkbookFileLink {
  /**
   * The link's identity: new whenever the workbook is linked or re-pointed to a file (open, relink, Save as), kept by
   * version and fingerprint updates. A tab acts only on the link it loaded, so it never writes a file another tab
   * linked meanwhile.
   */
  readonly linkId: string;
  readonly handle: WorkbookFileHandle;
  readonly name: string;
  readonly version: number | null;
  readonly fingerprint: WorkbookFileFingerprint | null;
}
/** Why a version-history snapshot was taken: Save, autosave (at most every 10 minutes) or before a restore. */
export type WorkbookVersionKind = "auto" | "manual" | "before-restore";
/** A snapshot's key in the `versions` and `versionBytes` stores: ordered by workbook, then time. */
export type WorkbookVersionKey = readonly [workbookId: string, savedAt: number, id: string];
/** A version-history snapshot's metadata (its bytes are read separately). `version` is the entry version it holds. */
export interface WorkbookVersionRecord {
  readonly key: WorkbookVersionKey;
  readonly savedAt: number;
  readonly version: number;
  readonly size: number;
  readonly kind: WorkbookVersionKind;
}
/** Per workbook: the newest 20 snapshots, at most 50 MB in all (oldest dropped first; the newest is always kept). */
export const VERSION_HISTORY_LIMITS = Object.freeze({count: 20, bytes: 50 * 1024 * 1024});
export class WorkbookLibraryConflict extends Error {
  constructor() {super("This workbook was changed or deleted in another tab. Download your copy before reopening it.");}
}
export interface WorkbookLibraryRepository {
  list(): Promise<WorkbookLibraryEntry[]>;
  get(id: string): Promise<StoredWorkbook>;
  /** With `link`, the new entry is linked to that file in the same transaction; the link's version is the entry's. */
  create(document: Uint8Array, name?: string | null, fileName?: string | null, source?: File, link?: Omit<WorkbookFileLink, "version" | "linkId">): Promise<StoredWorkbook>;
  save(id: string, version: number, document: Uint8Array, name?: string): Promise<WorkbookLibraryEntry>;
  remove(id: string, version: number): Promise<void>;
  active(): Promise<string | null>;
  setActive(id: string): Promise<void>;
  /** The entry's file link, or null (also for a malformed stored link). */
  link(id: string): Promise<WorkbookFileLink | null>;
  /** Links the entry (null unlinks); rejects with a conflict when the entry is gone. */
  setLink(id: string, link: WorkbookFileLink | null): Promise<void>;
  /**
   * Replaces the entry's link only if it is still the link `link.linkId` names, in one transaction; resolves whether it
   * did. A link removed or re-pointed meanwhile (in another tab) stays as it is.
   */
  updateLink(id: string, link: WorkbookFileLink): Promise<boolean>;
  /** Links the entry only if its stored version is still `link.version`, in one transaction; resolves whether it did. */
  linkIfCurrent(id: string, link: WorkbookFileLink): Promise<boolean>;
  /** Removes the entry's link only if it is still the link `linkId` names; resolves whether it did. */
  unlink(id: string, linkId: string): Promise<boolean>;
  /** IDs of the entries that have a file link. */
  linkedIds(): Promise<string[]>;
  /**
   * Snapshots the stored document as a new version, in one transaction with the retention pruning. Skipped (null) when
   * the entry is gone or no longer at `expectedVersion`, when the newest snapshot already holds that version, or, with
   * `minAgeMs`, unless the newest is at least that old at `now` (a clock behind it counts as too young). `evictOldest`
   * first drops the oldest snapshot, only when this one is written (quota recovery).
   */
  snapshot(id: string, expectedVersion: number, kind: WorkbookVersionKind, options: WorkbookSnapshotOptions): Promise<WorkbookVersionRecord | null>;
  /**
   * Saves `document` as the entry's next version (named `name`; null clears it), in one transaction with a
   * "before-restore" snapshot of the stored document (skipped when the newest snapshot already holds that version) and
   * its pruning: both are stored or neither. Rejects with a conflict when the entry is gone or not at `expectedVersion`.
   */
  restore(id: string, expectedVersion: number, document: Uint8Array, name: string | null, now: number): Promise<WorkbookLibraryEntry>;
  /** The workbook's snapshots, newest first, without their bytes. */
  listVersions(id: string): Promise<WorkbookVersionRecord[]>;
  versionBytes(id: string, key: WorkbookVersionKey): Promise<Uint8Array>;
  deleteVersion(id: string, key: WorkbookVersionKey): Promise<void>;
}

export interface WorkbookSnapshotOptions {now: number; minAgeMs?: number; evictOldest?: boolean}

export const LIBRARY_DATABASE_NAME = "msheet-workbook-library";
/** Version 2 adds the `fileLinks` store; version 3 the version-history stores `versions` and `versionBytes`. */
export const LIBRARY_DATABASE_VERSION = 3;
const LIBRARY_STORES = ["metadata", "documents", "preferences", "fileLinks", "versions", "versionBytes"] as const;
/** Every key of one workbook's snapshots (arrays sort after numbers and strings). */
const versionRange = (id: string) => IDBKeyRange.bound([id], [id, []]);
const VERSION_KINDS: readonly unknown[] = ["auto", "manual", "before-restore"];
/** Version records come from storage: a malformed one is left out of the history. */
function checkedVersion(key: unknown, value: unknown): WorkbookVersionRecord | null {
  const record = value as Partial<Record<keyof WorkbookVersionRecord, unknown>> | undefined;
  if (!Array.isArray(key) || key.length !== 3 || typeof key[0] !== "string" || !Number.isFinite(key[1]) || typeof key[2] !== "string" || !record || !Number.isSafeInteger(record.version) || !validSize(record.size)
    || !VERSION_KINDS.includes(record.kind)) return null;
  return {key: key as unknown as WorkbookVersionKey, savedAt: key[1], version: record.version as number, size: record.size as number, kind: record.kind as WorkbookVersionKind};
}
/** A new link identity (`WorkbookFileLink.linkId`). */
export const newFileLinkId = () => crypto.randomUUID();
const storedLink = (link: WorkbookFileLink) => ({linkId: link.linkId, handle: link.handle, name: link.name, version: link.version, fingerprint: link.fingerprint});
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
/** Links come from storage: a malformed one reads as no link rather than making the workbook unopenable. */
function checkedLink(value: unknown): WorkbookFileLink | null {
  const link = value as Partial<Record<keyof WorkbookFileLink, unknown>> | undefined;
  if (!link || typeof link !== "object" || typeof link.name !== "string" || !link.handle || typeof link.handle !== "object"
    || typeof link.linkId !== "string" || !link.linkId) return null;
  if (!(link.version === null || Number.isSafeInteger(link.version) && (link.version as number) >= 1)) return null;
  const fingerprint = link.fingerprint as WorkbookFileFingerprint | null | undefined;
  if (fingerprint !== null && (typeof fingerprint !== "object" || !fingerprint || fileFingerprint(fingerprint) === null)) return null;
  return link as unknown as WorkbookFileLink;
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
      const request = this.factory.open(LIBRARY_DATABASE_NAME, LIBRARY_DATABASE_VERSION);
      // Creates only the stores a database of an earlier version lacks; existing stores and records stay as they are.
      request.onupgradeneeded = () => {
        for (const name of LIBRARY_STORES) if (!request.result.objectStoreNames.contains(name)) request.result.createObjectStore(name);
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
      // Settled on abort, not on the error event: a failed request's error (a full quota, say) is `tx.error` only by then.
      tx.onabort = () => reject(failure ?? tx.error ?? new Error("Workbook storage failed."));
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
  async create(document: Uint8Array, name?: string | null, fileName?: string | null, source?: File, link?: Omit<WorkbookFileLink, "version" | "linkId">) {
    if (!(document instanceof Uint8Array)) throw new Error("Workbook document must be a Uint8Array.");
    const record = newWorkbook(document, name, fileName, source);
    return this.transaction<StoredWorkbook>(["metadata", "documents", "fileLinks"], "readwrite", (tx, result) => {
      tx.objectStore("metadata").add(record.entry, record.entry.id);
      tx.objectStore("documents").add(record.document, record.entry.id);
      if (link) tx.objectStore("fileLinks").add(storedLink({...link, linkId: newFileLinkId(), version: record.entry.version}), record.entry.id);
      result(record);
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
    await this.transaction<void>(["metadata", "documents", "preferences", "fileLinks", "versions", "versionBytes"], "readwrite", (tx, result, fail) => {
      const store = tx.objectStore("metadata"), request = store.get(id);
      request.onsuccess = () => {try {
        if (!request.result || checkedEntry(request.result).version !== version) throw new WorkbookLibraryConflict();
        store.delete(id); tx.objectStore("documents").delete(id); tx.objectStore("fileLinks").delete(id);
        tx.objectStore("versions").delete(versionRange(id)); tx.objectStore("versionBytes").delete(versionRange(id));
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
  async link(id: string) {
    return this.transaction<WorkbookFileLink | null>(["fileLinks"], "readonly", (tx, result) => {
      const request = tx.objectStore("fileLinks").get(id);
      request.onsuccess = () => result(checkedLink(request.result));
    });
  }
  async setLink(id: string, link: WorkbookFileLink | null) {
    if (link && !checkedLink(link)) throw new Error("Invalid workbook file link.");
    await this.transaction<void>(["metadata", "fileLinks"], "readwrite", (tx, result, fail) => {
      const request = tx.objectStore("metadata").get(id);
      request.onsuccess = () => {
        if (!request.result) {fail(new WorkbookLibraryConflict()); return;}
        const links = tx.objectStore("fileLinks");
        if (link) links.put(storedLink(link), id); else links.delete(id);
        result();
      };
    });
  }
  async updateLink(id: string, link: WorkbookFileLink) {
    if (!checkedLink(link)) throw new Error("Invalid workbook file link.");
    return this.transaction<boolean>(["fileLinks"], "readwrite", (tx, result) => {
      const links = tx.objectStore("fileLinks"), request = links.get(id);
      request.onsuccess = () => {
        const same = checkedLink(request.result)?.linkId === link.linkId;
        if (same) links.put(storedLink(link), id);
        result(same);
      };
    });
  }
  async linkIfCurrent(id: string, link: WorkbookFileLink) {
    if (!checkedLink(link)) throw new Error("Invalid workbook file link.");
    return this.transaction<boolean>(["metadata", "fileLinks"], "readwrite", (tx, result) => {
      const request = tx.objectStore("metadata").get(id);
      request.onsuccess = () => {
        const current = request.result !== undefined && request.result.version === link.version;
        if (current) tx.objectStore("fileLinks").put(storedLink(link), id);
        result(current);
      };
    });
  }
  async unlink(id: string, linkId: string) {
    return this.transaction<boolean>(["fileLinks"], "readwrite", (tx, result) => {
      const links = tx.objectStore("fileLinks"), request = links.get(id);
      request.onsuccess = () => {
        const same = checkedLink(request.result)?.linkId === linkId;
        if (same) links.delete(id);
        result(same);
      };
    });
  }
  async linkedIds() {
    return this.transaction<string[]>(["fileLinks"], "readonly", (tx, result) => {
      const request = tx.objectStore("fileLinks").getAllKeys();
      request.onsuccess = () => result(request.result.filter((key): key is string => typeof key === "string").sort());
    });
  }
  async snapshot(id: string, expectedVersion: number, kind: WorkbookVersionKind, options: WorkbookSnapshotOptions) {
    return this.transaction<WorkbookVersionRecord | null>(["metadata", "documents", "versions", "versionBytes"], "readwrite", (tx, result, fail) => {
      result(null);
      const entry = tx.objectStore("metadata").get(id);
      entry.onsuccess = () => {if (entry.result && entry.result.version === expectedVersion) this.snapshotIn(tx, id, expectedVersion, kind, options, result, fail);};
    });
  }
  async restore(id: string, expectedVersion: number, document: Uint8Array, name: string | null, now: number) {
    if (!(document instanceof Uint8Array)) throw new Error("Workbook document must be a Uint8Array.");
    document = new Uint8Array(document);
    return this.transaction<WorkbookLibraryEntry>(["metadata", "documents", "versions", "versionBytes"], "readwrite", (tx, result, fail) => {
      const store = tx.objectStore("metadata"), request = store.get(id);
      request.onsuccess = () => {try {
        if (!request.result || checkedEntry(request.result).version !== expectedVersion) throw new WorkbookLibraryConflict();
        const record = updated({entry: checkedEntry(request.result), document}, expectedVersion, document, name ?? undefined);
        this.snapshotIn(tx, id, expectedVersion, "before-restore", {now}, () => {
          store.put(record.entry, id); tx.objectStore("documents").put(record.document, id); result(record.entry);
        }, fail);
      } catch (error) {fail(error);}};
    });
  }
  /**
   * Within `tx`, snapshots the stored document of `id` (at `version`) and prunes, then calls `done` with the new record,
   * or with null when the newest snapshot already holds that version or, with `minAgeMs`, is too young.
   */
  private snapshotIn(tx: IDBTransaction, id: string, version: number, kind: WorkbookVersionKind, {now, minAgeMs, evictOldest}: WorkbookSnapshotOptions,
    done: (record: WorkbookVersionRecord | null) => void, fail: (error: unknown) => void) {
    const versions = tx.objectStore("versions"), keys = versions.getAllKeys(versionRange(id)), values = versions.getAll(versionRange(id));
    values.onsuccess = () => {
      // Oldest first (key order). "Changed" compares entry versions, never bytes.
      const existing = values.result.map((value, index) => checkedVersion(keys.result[index], value)).filter(record => record !== null);
      const last = existing.at(-1);
      if (last && (last.version === version || minAgeMs !== undefined && !(now - last.savedAt >= minAgeMs))) {done(null); return;}
      // The document is read only once a snapshot will be written.
      const document = tx.objectStore("documents").get(id);
      document.onsuccess = () => {try {
        const bytes = document.result;
        if (!(bytes instanceof Uint8Array)) throw new Error("The saved workbook is missing or invalid.");
        // Strictly after the newest snapshot, so the new one is always the newest in key order.
        const savedAt = last ? Math.max(now, last.savedAt + 1) : now;
        if (evictOldest && existing.length) this.deleteVersionIn(tx, existing.shift()!.key);
        const record: WorkbookVersionRecord = {key: [id, savedAt, crypto.randomUUID()], savedAt, version, size: bytes.byteLength, kind};
        versions.add({version: record.version, size: record.size, kind}, record.key as unknown as IDBValidKey);
        tx.objectStore("versionBytes").add(bytes, record.key as unknown as IDBValidKey);
        // Keep the newest that fit the limits; once one does not, it and every older one go. The new one always stays.
        let count = 1, bytesKept = record.size, full = false;
        for (const old of existing.reverse()) {
          full ||= count + 1 > VERSION_HISTORY_LIMITS.count || bytesKept + old.size > VERSION_HISTORY_LIMITS.bytes;
          if (full) this.deleteVersionIn(tx, old.key); else {count++; bytesKept += old.size;}
        }
        done(record);
      } catch (error) {fail(error);}};
    };
  }
  async listVersions(id: string) {
    return this.transaction<WorkbookVersionRecord[]>(["versions"], "readonly", (tx, result) => {
      const versions = tx.objectStore("versions"), keys = versions.getAllKeys(versionRange(id)), values = versions.getAll(versionRange(id));
      values.onsuccess = () => result(values.result.map((value, index) => checkedVersion(keys.result[index], value)).filter(record => record !== null).reverse());
    });
  }
  async versionBytes(id: string, key: WorkbookVersionKey) {
    return this.transaction<Uint8Array>(["versionBytes"], "readonly", (tx, result, fail) => {
      if (key[0] !== id) throw new Error("This version belongs to another workbook.");
      const request = tx.objectStore("versionBytes").get(key as unknown as IDBValidKey);
      request.onsuccess = () => {if (request.result instanceof Uint8Array) result(request.result); else fail(new Error("This version is missing."));};
    });
  }
  async deleteVersion(id: string, key: WorkbookVersionKey) {
    await this.transaction<void>(["versions", "versionBytes"], "readwrite", (tx, result) => {
      if (key[0] !== id) throw new Error("This version belongs to another workbook.");
      this.deleteVersionIn(tx, key); result();
    });
  }
  private deleteVersionIn(tx: IDBTransaction, key: WorkbookVersionKey) {
    tx.objectStore("versions").delete(key as unknown as IDBValidKey); tx.objectStore("versionBytes").delete(key as unknown as IDBValidKey);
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

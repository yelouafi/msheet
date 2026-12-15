// Version-history snapshots: the repository's storage and retention rules (fake IndexedDB), and when the library host
// takes them (autosave, Save) with an injected clock.
import {IDBFactory, IDBObjectStore as FakeObjectStore, IDBTransaction as FakeTransaction} from "fake-indexeddb";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {IndexedDbWorkbookLibrary, LIBRARY_DATABASE_NAME, LIBRARY_DATABASE_VERSION, VERSION_HISTORY_LIMITS, type WorkbookVersionKind} from "../workbook-library";
import {openWorkbookLibraryHost, type WorkbookFileChangedChoice, type WorkbookLibraryHost} from "../workbook-library-host";
import {createWorkbookSave} from "../../workbook-save";
import {FakeFileSystemAccess} from "../../__tests__/fake-file-system-access";

const hosts: WorkbookLibraryHost[] = [];
afterEach(async () => {for (const host of hosts.splice(0)) {host.dispose(); await host.flush();} vi.restoreAllMocks();});
const adapter = new RuntimeMsheetFormatAdapter({});
const MINUTE = 60_000, MiB = 1024 * 1024;

async function openDatabase(factory: IDBFactory, version = LIBRARY_DATABASE_VERSION) {
  return new Promise<IDBDatabase>((resolve, reject) => {
    const request = factory.open(LIBRARY_DATABASE_NAME, version);
    request.onsuccess = () => resolve(request.result); request.onerror = () => reject(request.error);
  });
}
/** The raw `versions` and `versionBytes` stores: keys and values as stored. */
async function rawHistory(factory: IDBFactory) {
  const db = await openDatabase(factory);
  try {
    return await new Promise<{versions: {key: IDBValidKey; value: unknown}[]; byteKeys: IDBValidKey[]}>((resolve, reject) => {
      const tx = db.transaction(["versions", "versionBytes"], "readonly");
      const keys = tx.objectStore("versions").getAllKeys(), values = tx.objectStore("versions").getAll(), byteKeys = tx.objectStore("versionBytes").getAllKeys();
      tx.oncomplete = () => resolve({versions: keys.result.map((key, index) => ({key, value: values.result[index]})), byteKeys: byteKeys.result});
      tx.onabort = tx.onerror = () => reject(tx.error);
    });
  } finally {db.close();}
}
const library = () => {const factory = new IDBFactory(); return {factory, repository: new IndexedDbWorkbookLibrary(factory)};};
/** Saves `count` more versions of the entry, each with `bytes` (a new array each time). */
async function saveVersions(repository: IndexedDbWorkbookLibrary, id: string, count: number, bytes = () => new Uint8Array([7])) {
  let version = (await repository.get(id)).entry.version;
  for (let index = 0; index < count; index++) version = (await repository.save(id, version, bytes())).version;
  return version;
}
const summary = (records: {version: number; kind: WorkbookVersionKind; size: number}[]) => records.map(({version, kind, size}) => [version, kind, size]);

it("upgrades a version 2 library, keeping its entries and links, with an empty history", async () => {
  const factory = new IDBFactory();
  const legacy = await new Promise<IDBDatabase>((resolve, reject) => {
    const request = factory.open(LIBRARY_DATABASE_NAME, 2);
    request.onupgradeneeded = () => {for (const name of ["metadata", "documents", "preferences", "fileLinks"]) request.result.createObjectStore(name);};
    request.onsuccess = () => resolve(request.result); request.onerror = () => reject(request.error);
  });
  const link = {linkId: "link-1", handle: {name: "Kept.msheet", token: "t"}, name: "Kept.msheet", version: 4, fingerprint: null};
  await new Promise<void>((resolve, reject) => {
    const tx = legacy.transaction(["metadata", "documents", "preferences", "fileLinks"], "readwrite");
    tx.objectStore("metadata").put({id: "kept", name: "Kept", fileName: null, source: null, size: 3, createdAt: 1, updatedAt: 2, version: 4}, "kept");
    tx.objectStore("documents").put(new Uint8Array([1, 2, 3]), "kept");
    tx.objectStore("preferences").put("kept", "activeId");
    tx.objectStore("fileLinks").put(link, "kept");
    tx.oncomplete = () => resolve(); tx.onerror = () => reject(tx.error);
  });
  legacy.close();
  const repository = new IndexedDbWorkbookLibrary(factory);
  expect(LIBRARY_DATABASE_VERSION).toBe(3);
  expect((await repository.list()).map(entry => [entry.id, entry.name, entry.version])).toEqual([["kept", "Kept", 4]]);
  expect((await repository.get("kept")).document).toEqual(new Uint8Array([1, 2, 3]));
  expect(await repository.active()).toBe("kept");
  expect(await repository.link("kept")).toEqual(link);
  expect(await repository.listVersions("kept")).toEqual([]);
  expect(await repository.snapshot("kept", 4, "manual", {now: 100})).toMatchObject({version: 4, size: 3, kind: "manual", savedAt: 100});
  expect(await repository.versionBytes("kept", (await repository.listVersions("kept"))[0].key)).toEqual(new Uint8Array([1, 2, 3]));
});

it("takes a manual snapshot of the stored document only when the entry version changed since the newest snapshot", async () => {
  const {repository} = library();
  const {entry} = await repository.create(new Uint8Array([1, 2]));
  expect(await repository.snapshot(entry.id, 1, "manual", {now: 1_000})).toMatchObject({version: 1, kind: "manual", size: 2, savedAt: 1_000});
  expect(await repository.snapshot(entry.id, 1, "manual", {now: 2_000})).toBeNull();
  await repository.save(entry.id, 1, new Uint8Array([9]));
  await repository.save(entry.id, 2, new Uint8Array([3, 4, 5]));
  // A tab still at version 2 (another tab saved version 3) snapshots nothing.
  expect(await repository.snapshot(entry.id, 2, "manual", {now: 3_000})).toBeNull();
  expect(await repository.snapshot(entry.id, 3, "manual", {now: 4_000})).toMatchObject({version: 3, size: 3, savedAt: 4_000});
  expect(await repository.snapshot("missing", 1, "manual", {now: 5_000})).toBeNull();
  const versions = await repository.listVersions(entry.id);
  expect(summary(versions)).toEqual([[3, "manual", 3], [1, "manual", 2]]);
  expect(await repository.versionBytes(entry.id, versions[0].key)).toEqual(new Uint8Array([3, 4, 5]));
  expect(await repository.versionBytes(entry.id, versions[1].key)).toEqual(new Uint8Array([1, 2]));
});

it("takes an automatic snapshot only when the newest one is at least the minimum age and holds another version", async () => {
  const {repository} = library();
  const {entry} = await repository.create(new Uint8Array([1]));
  const auto = (version: number, now: number) => repository.snapshot(entry.id, version, "auto", {now, minAgeMs: 10 * MINUTE});
  expect(await auto(1, 0)).toMatchObject({version: 1, kind: "auto", savedAt: 0});
  expect(await auto(1, 30 * MINUTE)).toBeNull();
  await saveVersions(repository, entry.id, 1);
  expect(await auto(2, 10 * MINUTE - 1)).toBeNull();
  expect(await auto(2, 10 * MINUTE)).toMatchObject({version: 2, kind: "auto", savedAt: 10 * MINUTE});
  expect(summary(await repository.listVersions(entry.id))).toEqual([[2, "auto", 1], [1, "auto", 1]]);
});

it("keeps the newest 20 snapshots per workbook: the 21st drops the oldest", async () => {
  const {factory, repository} = library(), indexedDB = factory;
  const {entry} = await repository.create(new Uint8Array([1]));
  const other = (await repository.create(new Uint8Array([9]))).entry;
  expect(await repository.snapshot(other.id, 1, "manual", {now: 1})).not.toBeNull();
  expect(VERSION_HISTORY_LIMITS).toEqual({count: 20, bytes: 52_428_800});
  for (let version = 1; version <= 21; version++) {
    if (version > 1) await saveVersions(repository, entry.id, 1);
    expect(await repository.snapshot(entry.id, version, "manual", {now: version * 1_000})).toMatchObject({version});
  }
  const versions = await repository.listVersions(entry.id);
  expect(versions).toHaveLength(20);
  expect(versions.map(record => record.version)).toEqual([21, 20, 19, 18, 17, 16, 15, 14, 13, 12, 11, 10, 9, 8, 7, 6, 5, 4, 3, 2]);
  expect(versions.map(record => record.savedAt)).toEqual([21_000, 20_000, 19_000, 18_000, 17_000, 16_000, 15_000, 14_000, 13_000, 12_000, 11_000, 10_000, 9_000, 8_000, 7_000, 6_000, 5_000, 4_000, 3_000, 2_000]);
  // The other workbook's history is its own.
  expect(summary(await repository.listVersions(other.id))).toEqual([[1, "manual", 1]]);
  // Both stores hold exactly snapshots 2-21 and the other workbook's one: no orphaned bytes or metadata.
  const raw = await rawHistory(factory), expectedKeys = [...[...versions].reverse().map(record => record.key), [other.id, 1, (await repository.listVersions(other.id))[0].key[2]]]
    .sort((a, b) => indexedDB.cmp(a as unknown as IDBValidKey, b as unknown as IDBValidKey));
  expect(raw.versions.map(version => version.key)).toEqual(expectedKeys);
  expect(raw.byteKeys).toEqual(expectedKeys);
  expect(raw.byteKeys).toHaveLength(21);
});

it("keeps at most 50 MB of snapshots per workbook, dropping the oldest first and never the new one", async () => {
  const {factory, repository} = library();
  const {entry} = await repository.create(new Uint8Array(1 * MiB));
  expect(await repository.snapshot(entry.id, 1, "manual", {now: 1})).toMatchObject({size: 1_048_576});
  await saveVersions(repository, entry.id, 1, () => new Uint8Array(20 * MiB));
  expect(await repository.snapshot(entry.id, 2, "manual", {now: 2})).toMatchObject({size: 20_971_520});
  await saveVersions(repository, entry.id, 1, () => new Uint8Array(2 * MiB));
  expect(await repository.snapshot(entry.id, 3, "manual", {now: 3})).toMatchObject({size: 2_097_152});
  // 1 + 20 + 2 MiB fit. A 28 MiB snapshot makes 51 MiB: the oldest (1 MiB) goes; 28 + 2 + 20 MiB is exactly the cap.
  await saveVersions(repository, entry.id, 1, () => new Uint8Array(28 * MiB));
  expect(await repository.snapshot(entry.id, 4, "manual", {now: 4})).toMatchObject({size: 29_360_128});
  expect(summary(await repository.listVersions(entry.id))).toEqual([[4, "manual", 29_360_128], [3, "manual", 2_097_152], [2, "manual", 20_971_520]]);
  // A snapshot bigger than the cap is kept on its own.
  await saveVersions(repository, entry.id, 1, () => new Uint8Array(51 * MiB));
  expect(await repository.snapshot(entry.id, 5, "manual", {now: 5})).toMatchObject({size: 53_477_376});
  expect(summary(await repository.listVersions(entry.id))).toEqual([[5, "manual", 53_477_376]]);
  expect((await rawHistory(factory)).byteKeys).toHaveLength(1);
  // Oldest first: once one snapshot does not fit, every older one goes too, even one small enough to fit.
  for (const [version, size] of [[6, 1], [7, 30], [8, 2], [9, 20]]) {
    await saveVersions(repository, entry.id, 1, () => new Uint8Array(size * MiB));
    expect(await repository.snapshot(entry.id, version, "manual", {now: version})).toMatchObject({version});
  }
  expect(summary(await repository.listVersions(entry.id))).toEqual([[9, "manual", 20_971_520], [8, "manual", 2_097_152]]);
  expect((await rawHistory(factory)).byteKeys).toHaveLength(2);
});

it("lists versions from metadata records that hold no bytes; bytes live only in the bytes store", async () => {
  const {factory, repository} = library();
  const {entry} = await repository.create(new Uint8Array([4, 5, 6]));
  const record = await repository.snapshot(entry.id, 1, "before-restore", {now: 42});
  const raw = await rawHistory(factory);
  expect(raw.versions).toEqual([{key: [entry.id, 42, record!.key[2]], value: {version: 1, size: 3, kind: "before-restore"}}]);
  expect(raw.byteKeys).toEqual([[entry.id, 42, record!.key[2]]]);
  // Listing never touches the bytes store.
  const objectStore = FakeTransaction.prototype.objectStore;
  vi.spyOn(FakeTransaction.prototype, "objectStore").mockImplementation(function (this: IDBTransaction, name: string) {
    if (name === "versionBytes") throw new Error("Listing read the bytes store.");
    return objectStore.call(this, name);
  });
  expect(await repository.listVersions(entry.id)).toEqual([{key: [entry.id, 42, record!.key[2]], savedAt: 42, version: 1, size: 3, kind: "before-restore"}]);
});

it("takes manual snapshots at equal and earlier clock times; each exists and the newest survives pruning", async () => {
  const {repository} = library();
  const {entry} = await repository.create(new Uint8Array([1]));
  for (let version = 1; version <= 20; version++) {
    if (version > 1) await saveVersions(repository, entry.id, 1);
    expect(await repository.snapshot(entry.id, version, "manual", {now: 10_000 + version})).toMatchObject({version});
  }
  // The clock repeats a tick, then goes back.
  for (const [version, now] of [[21, 10_020], [22, 10_020], [23, 5]]) {
    await saveVersions(repository, entry.id, 1);
    expect(await repository.snapshot(entry.id, version, "manual", {now})).toMatchObject({version, kind: "manual"});
  }
  const versions = await repository.listVersions(entry.id);
  expect(versions).toHaveLength(20);
  expect(versions.slice(0, 4).map(record => record.version)).toEqual([23, 22, 21, 20]);
  // An automatic snapshot with the clock behind the newest snapshot waits.
  await saveVersions(repository, entry.id, 1);
  expect(await repository.snapshot(entry.id, 24, "auto", {now: 6, minAgeMs: 10 * MINUTE})).toBeNull();
});

it("decides a too-young automatic snapshot without reading the stored document", async () => {
  const {repository} = library();
  const {entry} = await repository.create(new Uint8Array([1]));
  expect(await repository.snapshot(entry.id, 1, "auto", {now: 0, minAgeMs: 10 * MINUTE})).not.toBeNull();
  await saveVersions(repository, entry.id, 1);
  const get = FakeObjectStore.prototype.get;
  vi.spyOn(FakeObjectStore.prototype, "get").mockImplementation(function (this: IDBObjectStore, key: IDBValidKey | IDBKeyRange) {
    if (this.name === "documents") throw new Error("A skipped snapshot read the document.");
    return get.call(this, key);
  });
  expect(await repository.snapshot(entry.id, 2, "auto", {now: MINUTE, minAgeMs: 10 * MINUTE})).toBeNull();
  vi.restoreAllMocks();
  expect(summary(await repository.listVersions(entry.id))).toEqual([[1, "auto", 1]]);
});

it("deletes one version, and refuses a key of another workbook", async () => {
  const {factory, repository} = library();
  const {entry} = await repository.create(new Uint8Array([1]));
  const other = (await repository.create(new Uint8Array([2]))).entry;
  const first = (await repository.snapshot(entry.id, 1, "manual", {now: 1}))!;
  await saveVersions(repository, entry.id, 1);
  const second = (await repository.snapshot(entry.id, 2, "manual", {now: 2}))!;
  await expect(repository.deleteVersion(other.id, first.key)).rejects.toThrow("This version belongs to another workbook.");
  await expect(repository.versionBytes(other.id, first.key)).rejects.toThrow("This version belongs to another workbook.");
  await repository.deleteVersion(entry.id, first.key);
  expect((await repository.listVersions(entry.id)).map(record => record.key)).toEqual([second.key]);
  expect((await rawHistory(factory)).byteKeys).toEqual([second.key]);
  await expect(repository.versionBytes(entry.id, first.key)).rejects.toThrow("This version is missing.");
});

it.each(["snapshot first", "remove first"])("deletes the workbook's snapshots with it, including one written concurrently (%s)", async order => {
  const {factory, repository} = library();
  const {entry} = await repository.create(new Uint8Array([1]));
  const kept = (await repository.create(new Uint8Array([2]))).entry;
  const keptVersion = (await repository.snapshot(kept.id, 1, "manual", {now: 1}))!;
  expect(await repository.snapshot(entry.id, 1, "manual", {now: 1})).not.toBeNull();
  await saveVersions(repository, entry.id, 1);
  const snapshot = () => repository.snapshot(entry.id, 2, "manual", {now: 2}), remove = () => repository.remove(entry.id, 2);
  const [first, second] = order === "snapshot first" ? await Promise.all([snapshot(), remove()]) : (await Promise.all([remove(), snapshot()])).reverse();
  expect(second).toBeUndefined();
  if (order === "remove first") expect(first).toBeNull(); else expect(first).toMatchObject({version: 2});
  const raw = await rawHistory(factory);
  expect(raw.versions.map(version => version.key)).toEqual([keptVersion.key]);
  expect(raw.byteKeys).toEqual([keptVersion.key]);
  expect(await repository.listVersions(entry.id)).toEqual([]);
});

// Host: when snapshots are taken.

async function fixture(repository: IndexedDbWorkbookLibrary, clock: {now: number}) {
  const errors = vi.fn();
  const host = await openWorkbookLibraryHost(repository, {runtime: {rows: 20, cols: 10}, onError: errors, now: () => clock.now});
  hosts.push(host); return host;
}
const paste = async (host: WorkbookLibraryHost, text: string) => {expect((await host.session.pasteText(text)).status).toBe("committed"); await host.flush();};

it("snapshots on autosave at most every 10 minutes, never once per autosave", async () => {
  const {repository} = library(), clock = {now: 1_000_000};
  const host = await fixture(repository, clock);
  expect(await host.listVersions()).toEqual([]);
  await paste(host, "One");
  expect(summary(await host.listVersions())).toEqual([[2, "auto", (await repository.get(host.entry.id)).document.byteLength]]);
  clock.now += 4 * MINUTE; await paste(host, "Two");
  clock.now += 5 * MINUTE; await paste(host, "Three");
  expect(host.entry.version).toBe(4);
  expect((await host.listVersions()).map(record => [record.version, record.savedAt])).toEqual([[2, 1_000_000]]);
  clock.now += 1 * MINUTE; await paste(host, "Four");
  expect((await host.listVersions()).map(record => [record.version, record.kind, record.savedAt])).toEqual([[5, "auto", 1_600_000], [2, "auto", 1_000_000]]);
  // The snapshot holds the stored bytes of that version.
  const [newest] = await host.listVersions();
  expect(await repository.versionBytes(host.entry.id, newest.key)).toEqual((await repository.get(host.entry.id)).document);
  expect(host.historyWarning).toBeNull();
});

it("snapshots on Save only when the saved version differs from the newest snapshot", async () => {
  const {repository} = library(), clock = {now: 5_000};
  const host = await fixture(repository, clock), {save} = createWorkbookSave(host, () => undefined);
  expect(await save()).toBe(true);
  expect(summary(await host.listVersions())).toEqual([[1, "manual", (await repository.get(host.entry.id)).document.byteLength]]);
  expect(await save()).toBe(true);
  expect(await host.listVersions()).toHaveLength(1);
  // The edit's autosave snapshot is skipped (the newest is younger than 10 minutes); Save then adds one.
  clock.now += MINUTE; await paste(host, "Edited");
  expect(await host.listVersions()).toHaveLength(1);
  expect(await save()).toBe(true);
  expect((await host.listVersions()).map(record => [record.version, record.kind, record.savedAt])).toEqual([[2, "manual", 65_000], [1, "manual", 5_000]]);
  expect(await save()).toBe(true);
  expect(await host.listVersions()).toHaveLength(2);
});

it("takes no Save snapshot while the browser save failed", async () => {
  const {repository} = library(), clock = {now: 0};
  const host = await fixture(repository, clock), {save} = createWorkbookSave(host, () => undefined);
  vi.spyOn(repository, "save").mockRejectedValue(new Error("Storage failed."));
  await paste(host, "Unsaved");
  expect(host.state).toBe("error");
  expect(await save()).toBe(false);
  expect(await host.listVersions()).toEqual([]);
});

/** A repository whose snapshot writes fail with a full quota the first `failures` times. */
class QuotaLibrary extends IndexedDbWorkbookLibrary {
  failures = 0;
  override async snapshot(...args: Parameters<IndexedDbWorkbookLibrary["snapshot"]>) {
    if (this.failures > 0) {this.failures--; throw new DOMException("Quota exceeded.", "QuotaExceededError");}
    return super.snapshot(...args);
  }
}

it("retries once on a full quota, dropping the oldest snapshot; a second failure keeps the history and only posts a warning", async () => {
  const repository = new QuotaLibrary(new IDBFactory()), clock = {now: 0};
  const host = await fixture(repository, clock), {save} = createWorkbookSave(host, () => undefined);
  /** An edit (its autosave snapshot written or skipped), then Save with the next `failures` snapshot writes failing. */
  const edit = async (text: string, failures = 0) => {
    clock.now += MINUTE; await paste(host, text); await host.listVersions();
    repository.failures = failures; expect(await save()).toBe(true); await host.listVersions();
  };
  // The first edit's autosave snapshots version 2; Save adds the next two.
  for (let index = 1; index <= 3; index++) await edit(`Edit ${index}`);
  expect((await host.listVersions()).map(record => [record.version, record.kind])).toEqual([[4, "manual"], [3, "manual"], [2, "auto"]]);
  await edit("Edit 4", 1);
  expect((await host.listVersions()).map(record => record.version)).toEqual([5, 4, 3]);
  expect(host.historyWarning).toBeNull();
  const published = vi.fn(); host.subscribe(published);
  await edit("Edit 5", 2);
  expect(published).toHaveBeenCalled();
  expect(host.historyWarning).toEqual({id: 1});
  expect(host.state).toBe("saved");
  // The eviction belongs to the failed retry's transaction: nothing is lost.
  expect((await host.listVersions()).map(record => record.version)).toEqual([5, 4, 3]);
  expect((await adapter.import((await repository.get(host.entry.id)).document)).document.sheets["sheet-1"].cells
    .find(cell => cell.row === 0 && cell.col === 0)?.data.content).toMatchObject({input: "Edit 5"});
  // Another failure while the warning shows keeps the same warning; after a dismissal it is posted again.
  await edit("Edit 6", 2);
  expect(host.historyWarning).toEqual({id: 1});
  host.dismissHistoryWarning();
  expect(host.historyWarning).toBeNull();
  await edit("Edit 7", 2);
  expect(host.historyWarning).toEqual({id: 2});
});

it("posts the warning for a snapshot failure other than the quota, without retrying, while the save stays saved", async () => {
  const repository = new IndexedDbWorkbookLibrary(new IDBFactory()), clock = {now: 0};
  const host = await fixture(repository, clock), {save} = createWorkbookSave(host, () => undefined);
  await paste(host, "First"); await host.listVersions();
  vi.spyOn(repository, "snapshot").mockRejectedValue(new Error("Storage failed."));
  clock.now += MINUTE; await paste(host, "Second");
  expect(await save()).toBe(true);
  await host.listVersions();
  expect(host.historyWarning).toEqual({id: 1});
  expect(host.state).toBe("saved");
  expect((await host.listVersions()).map(record => record.version)).toEqual([2]);
});

async function nativeBytes(input: string) {
  const session = createWorkbookSession({rows: 3, cols: 3}, () => {});
  try {
    expect((await session.pasteText(input)).status).toBe("committed");
    return (await adapter.export(session.snapshot().workbook.document())).bytes;
  } finally {session.dispose();}
}

it("copies no snapshots into a duplicate, and a replacing open starts with no history and deletes the old one's", async () => {
  const {factory, repository} = library(), clock = {now: 0};
  const host = await fixture(repository, clock), {save} = createWorkbookSave(host, () => undefined);
  await host.import(new File([new Uint8Array(await nativeBytes("Opened"))], "Plan.msheet", {lastModified: 1234}));
  const opened = host.entry.id;
  await paste(host, "Edited"); expect(await save()).toBe(true);
  expect((await host.listVersions()).map(record => record.version)).toEqual([2]);
  await host.duplicate(opened, "Copy");
  expect(host.entry.id).not.toBe(opened);
  expect(await host.listVersions()).toEqual([]);
  expect((await repository.listVersions(opened)).map(record => record.version)).toEqual([2]);
  await host.open(opened);
  const old = host.entry;
  await host.importReplacing(new File([new Uint8Array(await nativeBytes("Reopened"))], "Plan.msheet", {lastModified: 5678}), old.id, old.version);
  expect(host.entry.id).not.toBe(old.id);
  expect(await host.listVersions()).toEqual([]);
  expect(await repository.listVersions(old.id)).toEqual([]);
  expect((await rawHistory(factory)).byteKeys).toEqual([]);
});

/** Makes the next `add` request on `storeName` fail with a full quota, as a request error inside the transaction. */
function failNextAdd(storeName: string) {
  const add = FakeObjectStore.prototype.add;
  const spy = vi.spyOn(FakeObjectStore.prototype, "add").mockImplementation(function (this: IDBObjectStore, value: unknown, key?: IDBValidKey) {
    if (this.name !== storeName) return add.call(this, value, key);
    spy.mockRestore();
    const raw = (this as unknown as {_rawObjectStore: {storeRecord?: unknown}})._rawObjectStore;
    raw.storeRecord = () => {throw new DOMException("Quota exceeded.", "QuotaExceededError");};
    try {return add.call(this, value, key);} finally {delete raw.storeRecord;}
  });
}

it("recovers from a full quota raised by a request inside the snapshot transaction: evicts the oldest and retries", async () => {
  const {factory, repository} = library(), clock = {now: 0};
  const host = await fixture(repository, clock), {save} = createWorkbookSave(host, () => undefined);
  for (let index = 1; index <= 3; index++) {
    clock.now += MINUTE; await paste(host, `Edit ${index}`); await host.listVersions();
    expect(await save()).toBe(true); await host.listVersions();
  }
  expect((await host.listVersions()).map(record => record.version)).toEqual([4, 3, 2]);
  clock.now += MINUTE; await paste(host, "Edit 4"); await host.listVersions();
  failNextAdd("versionBytes");
  expect(await save()).toBe(true);
  const versions = await host.listVersions();
  expect(versions.map(record => record.version)).toEqual([5, 4, 3]);
  const raw = await rawHistory(factory);
  expect(raw.versions.map(version => version.key)).toEqual([...versions].reverse().map(record => record.key));
  expect(raw.byteKeys).toEqual([...versions].reverse().map(record => record.key));
  expect(host.historyWarning).toBeNull();
  expect(host.state).toBe("saved");
});

it("keeps the history when quota recovery finds the snapshot no longer needed (another tab saved meanwhile)", async () => {
  const factory = new IDBFactory();
  let release!: () => void, recovering!: () => void;
  const gate = new Promise<void>(resolve => {release = resolve;}), started = new Promise<void>(resolve => {recovering = resolve;});
  class GatedRecovery extends IndexedDbWorkbookLibrary {
    failures = 0;
    override async snapshot(...args: Parameters<IndexedDbWorkbookLibrary["snapshot"]>) {
      if (this.failures > 0) {this.failures--; throw new DOMException("Quota exceeded.", "QuotaExceededError");}
      if (args[3].evictOldest) {recovering(); await gate;}
      return super.snapshot(...args);
    }
  }
  const repository = new GatedRecovery(factory), clock = {now: 0};
  const host = await fixture(repository, clock), {save} = createWorkbookSave(host, () => undefined);
  clock.now += MINUTE; await paste(host, "Edit 1"); await host.listVersions();
  clock.now += MINUTE; await paste(host, "Edit 2"); await host.listVersions();
  expect(await save()).toBe(true);
  const before = await rawHistory(factory);
  expect(before.byteKeys).toHaveLength(2);
  clock.now += MINUTE; await paste(host, "Edit 3"); await host.listVersions();
  repository.failures = 1;
  expect(await save()).toBe(true);
  await started;
  // Another tab saves a newer version while this tab's recovery waits.
  const other = new IndexedDbWorkbookLibrary(factory);
  await other.save(host.entry.id, host.entry.version, (await other.get(host.entry.id)).document);
  release();
  await host.listVersions();
  expect(await rawHistory(factory)).toEqual(before);
  expect(host.historyWarning).toBeNull();
});

it("publishes the warning to a subscriber when only Save's snapshot fails", async () => {
  const {repository} = library(), clock = {now: 0};
  const host = await fixture(repository, clock), {save} = createWorkbookSave(host, () => undefined);
  clock.now += MINUTE; await paste(host, "Edit 1"); await host.listVersions();
  clock.now += MINUTE; await paste(host, "Edit 2"); await host.listVersions();
  const snapshot = repository.snapshot.bind(repository);
  vi.spyOn(repository, "snapshot").mockImplementation((...args) => args[2] === "manual" ? Promise.reject(new Error("Storage failed.")) : snapshot(...args));
  const seen: unknown[] = [];
  host.subscribe(() => seen.push(host.historyWarning));
  expect(await save()).toBe(true);
  await host.listVersions();
  expect(seen).toEqual([{id: 1}]);
  expect(host.state).toBe("saved");
});

/** A linked .msheet file (A1 "On disk") opened through the picker, with the clock injected. */
async function openLinkedFile(clock: {now: number}) {
  const fake = new FakeFileSystemAccess(), repository = new IndexedDbWorkbookLibrary(new IDBFactory());
  const handle = fake.addFile("Plan.msheet", await nativeBytes("On disk"));
  const host = await openWorkbookLibraryHost(repository, {runtime: {rows: 20, cols: 10}, onError: vi.fn(), fileAccess: fake, now: () => clock.now});
  hosts.push(host);
  await host.import(await fake.read(handle), {handle});
  const {save, startFilePermission} = createWorkbookSave(host, () => undefined);
  const gestureSave = () => {fake.gesture(() => startFilePermission()); return save(async (): Promise<WorkbookFileChangedChoice> => "overwrite");};
  return {fake, handle, host, repository, gestureSave};
}

it("snapshots on a linked Save: the version written to the file, and the opened version when the file is up to date", async () => {
  const clock = {now: 0}, {fake, handle, host, repository, gestureSave} = await openLinkedFile(clock);
  expect(await gestureSave()).toMatchObject({status: "upToDate"});
  expect((await host.listVersions()).map(record => [record.version, record.kind])).toEqual([[1, "manual"]]);
  clock.now += MINUTE; await paste(host, "Edited");
  expect(await gestureSave()).toMatchObject({status: "saved"});
  const versions = await host.listVersions();
  expect(versions.map(record => [record.version, record.kind])).toEqual([[2, "manual"], [1, "manual"]]);
  expect(await repository.versionBytes(host.entry.id, versions[0].key)).toEqual(fake.bytes(handle));
});

it("snapshots the version Save wrote, never an edit autosaved while the file write is pending", async () => {
  const clock = {now: 0}, {fake, host, gestureSave} = await openLinkedFile(clock);
  clock.now += MINUTE; await paste(host, "Autosaved"); await host.listVersions();
  clock.now += MINUTE; await paste(host, "Saved by Save");
  expect((await host.listVersions()).map(record => [record.version, record.kind])).toEqual([[2, "auto"]]);
  const held = fake.holdWrites();
  const saving = gestureSave();
  await held.staged;
  expect(host.entry.version).toBe(3);
  clock.now += MINUTE; await paste(host, "After Save started");
  expect(host.entry.version).toBe(4);
  held.release();
  expect(await saving).toMatchObject({status: "saved"});
  await host.listVersions();
  // Save wrote version 3; it is no longer the stored version, so Save's snapshot is skipped rather than given version 4.
  expect((await host.listVersions()).map(record => [record.version, record.kind])).toEqual([[2, "auto"]]);
});

it("gives another workbook no snapshot from a Save whose permission was pending when the user switched", async () => {
  const clock = {now: 0}, {fake, host, repository, gestureSave} = await openLinkedFile(clock);
  const linked = host.entry.id;
  await host.create(); const other = host.entry.id;
  await host.open(linked);
  clock.now += MINUTE; await paste(host, "Edited"); await host.listVersions();
  let answer!: (granted: boolean) => void;
  vi.spyOn(fake, "permission").mockImplementation(() => new Promise<boolean>(resolve => {answer = resolve;}));
  const saving = gestureSave();
  await host.open(other);
  answer(false);
  await saving;
  await host.listVersions();
  expect(await repository.listVersions(other)).toEqual([]);
});

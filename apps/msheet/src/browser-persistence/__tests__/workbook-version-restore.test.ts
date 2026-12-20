// Version history through the library host: restoring a snapshot (keeping the workbook's id, name and link), opening a
// snapshot as a new workbook, and deleting one. Fake IndexedDB, injected clock.
import {IDBFactory, IDBObjectStore} from "fake-indexeddb";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {IndexedDbWorkbookLibrary, LIBRARY_DATABASE_NAME, LIBRARY_DATABASE_VERSION, WorkbookLibraryConflict, type WorkbookVersionKey} from "../workbook-library";
import {openWorkbookLibraryHost, WorkbookLibrarySaveError, WorkbookRestoreError, type WorkbookLibraryHost} from "../workbook-library-host";
import {createWorkbookSave} from "../../workbook-save";
import {FakeFileSystemAccess} from "../../__tests__/fake-file-system-access";

const hosts: WorkbookLibraryHost[] = [];
afterEach(async () => {for (const host of hosts.splice(0)) {host.dispose(); await host.flush();} vi.restoreAllMocks();});
const adapter = new RuntimeMsheetFormatAdapter({});
const MINUTE = 60_000;

async function fixture(repository: IndexedDbWorkbookLibrary, clock: {now: number}, extra = {}) {
  const host = await openWorkbookLibraryHost(repository, {runtime: {rows: 20, cols: 10}, onError: vi.fn(), now: () => clock.now, ...extra});
  hosts.push(host); return host;
}
const paste = async (host: WorkbookLibraryHost, text: string) => {expect((await host.session.pasteText(text)).status).toBe("committed"); await host.flush();};
const a1 = (host: WorkbookLibraryHost) => host.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input;
const storedA1 = async (repository: IndexedDbWorkbookLibrary, id: string) => {
  const content = (await adapter.import((await repository.get(id)).document)).document.sheets["sheet-1"].cells.find(cell => cell.row === 0 && cell.col === 0)?.data.content;
  return content?.kind === "literal" ? content.input : undefined;
};
const rename = async (host: WorkbookLibraryHost, name: string) => {
  expect((await host.session.execute({kind: "workbook.setSettings", settings: {workbookName: name}})).status).toBe("committed"); await host.flush();
};
const kinds = async (host: WorkbookLibraryHost) => (await host.listVersions()).map(record => [record.version, record.kind]);

/** A workbook with a saved version "Old" (version 2), then renamed "Budget" and edited to "New" (version 4). */
const factories = new WeakMap<IndexedDbWorkbookLibrary, IDBFactory>();
const factoryOf = (repository: IndexedDbWorkbookLibrary) => factories.get(repository)!;
async function edited() {
  const factory = new IDBFactory(), repository = new IndexedDbWorkbookLibrary(factory), clock = {now: 0};
  factories.set(repository, factory);
  const host = await fixture(repository, clock), {save} = createWorkbookSave(host, () => undefined);
  await paste(host, "Old"); expect(await save()).toBe(true);
  clock.now += MINUTE; await rename(host, "Budget");
  clock.now += MINUTE; await paste(host, "New");
  expect(host.entry.version).toBe(4);
  const old = (await host.listVersions()).find(record => record.version === 2)!;
  expect(old).toMatchObject({kind: "auto"});
  return {repository, clock, host, save, old};
}

it("restores a snapshot's content under the current name and id, keeping the current content as a version", async () => {
  const {repository, clock, host, old} = await edited(), id = host.entry.id;
  clock.now += MINUTE;
  await host.restoreVersion(old.key);
  expect(host.entry.id).toBe(id);
  expect(a1(host)).toBe("Old");
  expect(host.session.snapshot().workbook.settings.workbookName).toBe("Budget");
  expect(host.session.snapshot().history.undoDepth).toBe(0);
  expect(host.entry).toMatchObject({version: 5, name: "Budget"});
  expect(await storedA1(repository, id)).toBe("Old");
  expect(await kinds(host)).toEqual([[4, "before-restore"], [2, "auto"]]);
  expect(await storedA1Of(repository, id, (await host.listVersions())[0].key)).toBe("New");
  expect(host.state).toBe("saved");
});
const storedA1Of = async (repository: IndexedDbWorkbookLibrary, id: string, key: WorkbookVersionKey) => {
  const content = (await adapter.import(await repository.versionBytes(id, key))).document.sheets["sheet-1"].cells.find(cell => cell.row === 0 && cell.col === 0)?.data.content;
  return content?.kind === "literal" ? content.input : undefined;
};

it("refuses a snapshot that does not open before writing anything", async () => {
  const factory = new IDBFactory(), repository = new IndexedDbWorkbookLibrary(factory), clock = {now: 0};
  const host = await fixture(repository, clock), {save} = createWorkbookSave(host, () => undefined);
  await paste(host, "Old"); expect(await save()).toBe(true);
  const [old] = await host.listVersions();
  clock.now += MINUTE; await paste(host, "New");
  const db = await new Promise<IDBDatabase>(resolve => {const request = factory.open(LIBRARY_DATABASE_NAME, LIBRARY_DATABASE_VERSION); request.onsuccess = () => resolve(request.result);});
  await new Promise<void>(resolve => {const tx = db.transaction("versionBytes", "readwrite"); tx.objectStore("versionBytes").put(new Uint8Array([1, 2, 3]), old.key as unknown as IDBValidKey); tx.oncomplete = () => resolve();});
  db.close();
  await expect(host.restoreVersion(old.key)).rejects.toBeInstanceOf(WorkbookRestoreError);
  await expect(host.restoreVersion(old.key)).rejects.toMatchObject({reason: "unopenable"});
  expect(a1(host)).toBe("New");
  expect(host.entry.version).toBe(3);
  expect(await storedA1(repository, host.entry.id)).toBe("New");
  expect(await kinds(host)).toEqual([[2, "auto"]]);
});

it("refuses a restore in a stale tab: another tab saved since", async () => {
  const {repository, clock, host, old} = await edited(), id = host.entry.id;
  const other = await fixture(repository, clock);
  await paste(other, "Other tab");
  expect(other.entry.version).toBe(5);
  await expect(host.restoreVersion(old.key)).rejects.toBeInstanceOf(WorkbookLibraryConflict);
  expect(await storedA1(repository, id)).toBe("Other tab");
  expect((await repository.get(id)).entry.version).toBe(5);
  expect((await repository.listVersions(id)).map(record => record.kind)).toEqual(["auto"]);
  expect(a1(host)).toBe("New");
});

it("keeps the file link after a restore; the file then does not hold the current version", async () => {
  const fake = new FakeFileSystemAccess(), repository = new IndexedDbWorkbookLibrary(new IDBFactory()), clock = {now: 0};
  const session = createWorkbookSession({rows: 3, cols: 3}, () => {});
  expect((await session.pasteText("On disk")).status).toBe("committed");
  const handle = fake.addFile("Plan.msheet", (await adapter.export(session.snapshot().workbook.document())).bytes); session.dispose();
  const host = await fixture(repository, clock, {fileAccess: fake});
  await host.import(await fake.read(handle), {handle});
  const {save, startFilePermission} = createWorkbookSave(host, () => undefined);
  expect(await save()).toMatchObject({status: "upToDate"});
  const [opened] = await host.listVersions();
  clock.now += MINUTE; await paste(host, "Edited");
  fake.gesture(() => startFilePermission());
  expect(await save()).toMatchObject({status: "saved"});
  expect(host.fileLink).toEqual({name: "Plan.msheet", upToDate: true});
  await host.restoreVersion(opened.key);
  expect(a1(host)).toBe("On disk");
  expect(host.fileLink).toEqual({name: "Plan.msheet", upToDate: false});
  expect(host.entry.source?.name).toBe("Plan.msheet");
});

it("opens a restored version whose saved position points at a sheet it does not have", async () => {
  const repository = new IndexedDbWorkbookLibrary(new IDBFactory()), clock = {now: 0}, stored = new Map<string, string>();
  const positionStorage = {getItem: (key: string) => stored.get(key) ?? null, setItem: (key: string, value: string) => {stored.set(key, value);}, removeItem: (key: string) => {stored.delete(key);}};
  const host = await fixture(repository, clock, {positionStorage}), {save} = createWorkbookSave(host, () => undefined);
  await paste(host, "Old"); expect(await save()).toBe(true);
  const [old] = await host.listVersions();
  clock.now += MINUTE;
  await host.session.createSheet("Extra"); await host.flush();
  expect(host.session.snapshot().activeSheetId).not.toBe("sheet-1");
  host.flushPosition();
  await host.restoreVersion(old.key);
  expect(host.session.snapshot().workbook.sheets.map(sheet => sheet.name)).toEqual(["Sheet1"]);
  expect(host.session.snapshot().activeSheetId).toBe("sheet-1");
  expect(a1(host)).toBe("Old");
});

it("opens a version as a new workbook named after it, with no link and no history, and switches to it", async () => {
  const {repository, host, old} = await edited(), id = host.entry.id;
  await host.openVersionAsCopy(old.key, "Budget (Jan 1)");
  expect(host.entry.id).not.toBe(id);
  expect(host.entry.name).toBe("Budget (Jan 1)");
  expect(host.session.snapshot().workbook.settings.workbookName).toBe("Budget (Jan 1)");
  expect(a1(host)).toBe("Old");
  expect(host.fileLink).toBeNull();
  expect(await host.listVersions()).toEqual([]);
  expect(await repository.linkedIds()).toEqual([]);
  expect(await storedA1(repository, id)).toBe("New");
  expect((await repository.listVersions(id)).map(record => record.version)).toEqual([2]);
});

it("deletes only the chosen version", async () => {
  const {host, save, clock, old} = await edited();
  clock.now += MINUTE; expect(await save()).toBe(true);
  expect(await kinds(host)).toEqual([[4, "manual"], [2, "auto"]]);
  await host.deleteVersion(old.key);
  expect(await kinds(host)).toEqual([[4, "manual"]]);
  expect(a1(host)).toBe("New");
});

const storedName = async (repository: IndexedDbWorkbookLibrary, id: string) =>
  (await adapter.import((await repository.get(id)).document)).document.settings.workbookName;
/** Makes the next write to `store` (`put` or `add`) throw inside its transaction. */
const failWrite = (store: string, method: "put" | "add") => {
  const original = IDBObjectStore.prototype[method];
  return vi.spyOn(IDBObjectStore.prototype, method).mockImplementation(function (this: IDBObjectStore, ...args: [unknown, IDBValidKey?]) {
    if (this.name === store) throw new DOMException("The quota has been exceeded.", "QuotaExceededError");
    return original.apply(this, args);
  });
};

it("keeps the before-restore version even when another tab deletes versions while the restore runs", async () => {
  const {repository, clock, host, old} = await edited(), id = host.entry.id;
  // Another tab clears the history right after any snapshot this tab writes, and right after it reads the version.
  const other = new IndexedDbWorkbookLibrary(factoryOf(repository)), clear = async () => {for (const record of await other.listVersions(id)) await other.deleteVersion(id, record.key);};
  const versionBytes = repository.versionBytes.bind(repository), snapshot = repository.snapshot.bind(repository);
  vi.spyOn(repository, "versionBytes").mockImplementation(async (...args) => {const bytes = await versionBytes(...args); await clear(); return bytes;});
  vi.spyOn(repository, "snapshot").mockImplementation(async (...args) => {const record = await snapshot(...args); await clear(); return record;});
  clock.now += MINUTE;
  await host.restoreVersion(old.key);
  expect(a1(host)).toBe("Old");
  expect(await kinds(host)).toEqual([[4, "before-restore"]]);
  expect(await storedA1Of(repository, id, (await host.listVersions())[0].key)).toBe("New");
});

it.each([["the before-restore version", "versionBytes", "add"], ["the restored document", "documents", "put"]] as const)(
  "stores neither the content nor the before-restore version when writing %s fails", async (_name, store, method) => {
    const {repository, clock, host, old} = await edited(), id = host.entry.id;
    clock.now += MINUTE;
    failWrite(store, method);
    await expect(host.restoreVersion(old.key)).rejects.toMatchObject({reason: "keep"});
    vi.restoreAllMocks();
    expect(a1(host)).toBe("New");
    expect(host.entry.version).toBe(4);
    expect(await storedA1(repository, id)).toBe("New");
    expect((await repository.get(id)).entry.version).toBe(4);
    expect(await kinds(host)).toEqual([[2, "auto"]]);
    expect(host.busy).toBe(false);
  });

it("finishes a restore whose active-workbook preference cannot be written: the session shows what is stored", async () => {
  const {repository, clock, host, old} = await edited(), id = host.entry.id;
  vi.spyOn(repository, "setActive").mockRejectedValue(new Error("Preference failed."));
  clock.now += MINUTE;
  await host.restoreVersion(old.key);
  expect(a1(host)).toBe("Old");
  expect(host.entry.version).toBe(5);
  expect(await storedA1(repository, id)).toBe("Old");
  expect((await repository.get(id)).entry.version).toBe(5);
  expect(host.state).toBe("saved");
});

it("restores under the current name when that is no name, clearing the version's own name", async () => {
  const repository = new IndexedDbWorkbookLibrary(new IDBFactory()), clock = {now: 0};
  const host = await fixture(repository, clock), {save} = createWorkbookSave(host, () => undefined), id = host.entry.id;
  await rename(host, "Temp"); expect(await save()).toBe(true);
  const [temp] = await host.listVersions();
  clock.now += MINUTE;
  expect(await host.session.undo()).toMatchObject({status: "committed"}); await host.flush();
  expect(host.session.snapshot().workbook.settings.workbookName).toBeNull();
  await host.restoreVersion(temp.key);
  expect(host.session.snapshot().workbook.settings.workbookName).toBeNull();
  expect(host.entry.name).toBeNull();
  expect(await storedName(repository, id)).toBeNull();
});

it("refuses, naming the sheet, a version with a sheet named like the current workbook, leaving the content intact", async () => {
  const repository = new IndexedDbWorkbookLibrary(new IDBFactory()), clock = {now: 0};
  const host = await fixture(repository, clock), {save} = createWorkbookSave(host, () => undefined), id = host.entry.id;
  await paste(host, "Old"); expect(await save()).toBe(true);
  const [old] = await host.listVersions();
  clock.now += MINUTE;
  expect((await host.session.execute({kind: "sheet.rename", sheetId: "sheet-1", name: "Data"})).status).toBe("committed");
  await rename(host, "Sheet1"); await paste(host, "New");
  await expect(host.restoreVersion(old.key)).rejects.toMatchObject({reason: "nameConflict", sheetName: "Sheet1"});
  expect(a1(host)).toBe("New");
  expect(await storedA1(repository, id)).toBe("New");
  expect(await storedName(repository, id)).toBe("Sheet1");
  expect((await host.listVersions()).map(record => record.kind)).toEqual(["auto"]);
});

it("refuses a restore while the current content is not saved, keeping the live edit", async () => {
  const {repository, clock, host, old} = await edited(), id = host.entry.id;
  vi.spyOn(repository, "save").mockRejectedValue(new Error("Quota exceeded"));
  await paste(host, "Unsaved"); await host.flush();
  expect(host.state).toBe("error");
  clock.now += MINUTE;
  await expect(host.restoreVersion(old.key)).rejects.toBeInstanceOf(WorkbookLibrarySaveError);
  expect(a1(host)).toBe("Unsaved");
  expect(await storedA1(repository, id)).toBe("New");
  expect(await kinds(host)).toEqual([[2, "auto"]]);
});

it("opens a version of a linked workbook as a copy that is not linked; the original keeps its link", async () => {
  const fake = new FakeFileSystemAccess(), repository = new IndexedDbWorkbookLibrary(new IDBFactory()), clock = {now: 0};
  const session = createWorkbookSession({rows: 3, cols: 3}, () => {});
  expect((await session.pasteText("On disk")).status).toBe("committed");
  const handle = fake.addFile("Plan.msheet", (await adapter.export(session.snapshot().workbook.document())).bytes); session.dispose();
  const host = await fixture(repository, clock, {fileAccess: fake});
  await host.import(await fake.read(handle), {handle});
  const original = host.entry.id;
  expect(await repository.linkedIds()).toEqual([original]);
  expect(await createWorkbookSave(host, () => undefined).save()).toMatchObject({status: "upToDate"});
  const [opened] = await host.listVersions();
  await host.openVersionAsCopy(opened.key, "Plan (copy)");
  expect(host.entry.id).not.toBe(original);
  expect(host.fileLink).toBeNull();
  expect(await repository.linkedIds()).toEqual([original]);
});

it("tells whether a workbook has saved versions, counting an unreadable history as having some", async () => {
  const {repository, host} = await edited(), id = host.entry.id, blank = (await repository.create(new Uint8Array())).entry.id;
  expect([await host.hasVersions(id), await host.hasVersions(blank)]).toEqual([true, false]);
  vi.spyOn(repository, "listVersions").mockRejectedValue(new Error("Storage read failed."));
  expect(await host.hasVersions(blank)).toBe(true);
});

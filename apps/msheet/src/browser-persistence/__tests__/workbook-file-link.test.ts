// Save back to a linked .msheet file (File System Access) through the library host, with fake IndexedDB and the strict
// fake file system: what the file holds after each Save, and what the link record and header state say.
import {IDBFactory} from "fake-indexeddb";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {IndexedDbWorkbookLibrary, LIBRARY_DATABASE_NAME, LIBRARY_DATABASE_VERSION, WorkbookLibraryConflict} from "../workbook-library";
import {openWorkbookLibraryHost, type WorkbookFileChangedChoice, type WorkbookLibraryHost} from "../workbook-library-host";
import {createWorkbookFileFormats} from "../../workbook-file-formats";
import {FakeFileSystemAccess, type FakeFileHandle} from "../../__tests__/fake-file-system-access";

const hosts: WorkbookLibraryHost[] = [];
afterEach(async () => {for (const host of hosts.splice(0)) {host.dispose(); await host.flush();} vi.restoreAllMocks();});
const adapter = new RuntimeMsheetFormatAdapter({});

const through = async (bytes: Uint8Array, stream: CompressionStream | DecompressionStream) =>
  new Uint8Array(await new Response(new Blob([new Uint8Array(bytes)]).stream().pipeThrough(stream)).arrayBuffer());
/**
 * Autosave stores valid native bytes that differ from the adapter's own serialization (the same JSON, indented): a
 * file holding exactly the stored bytes proves Save wrote the stored record, not a fresh serialization.
 */
const recompressed = async (document: Parameters<typeof adapter.export>[0]) => {
  const json = new TextDecoder().decode(await through((await adapter.export(document)).bytes, new DecompressionStream("gzip")));
  return through(new TextEncoder().encode(JSON.stringify(JSON.parse(json), null, 1)), new CompressionStream("gzip"));
};
async function fixture(repository: IndexedDbWorkbookLibrary, fake: FakeFileSystemAccess) {
  const errors = vi.fn();
  const host = await openWorkbookLibraryHost(repository, {runtime: {rows: 20, cols: 10}, onError: errors, fileAccess: fake, exportDocument: recompressed});
  hosts.push(host); return host;
}
async function nativeBytes(input: string) {
  const session = createWorkbookSession({rows: 3, cols: 3}, () => {});
  try {
    expect((await session.pasteText(input)).status).toBe("committed");
    return (await adapter.export(session.snapshot().workbook.document())).bytes;
  } finally {session.dispose();}
}
/** A .msheet file on disk holding `input` in A1, opened through the picker (with its handle). */
async function openLinked(input = "On disk") {
  const fake = new FakeFileSystemAccess(), repository = new IndexedDbWorkbookLibrary(new IDBFactory());
  const original = await nativeBytes(input), handle = fake.addFile("Plan.msheet", original);
  const host = await fixture(repository, fake);
  await host.import(await fake.read(handle), {handle});
  return {fake, handle, host, repository, original};
}
const paste = async (host: WorkbookLibraryHost, text: string) => {expect((await host.session.pasteText(text)).status).toBe("committed"); await host.flush();};
/** A1's input in native workbook bytes. */
const a1 = async (bytes: Uint8Array) => {
  const content = (await adapter.import(bytes)).document.sheets["sheet-1"].cells.find(cell => cell.row === 0 && cell.col === 0)?.data.content;
  return content?.kind === "literal" ? content.input : undefined;
};
const notAsked = async (): Promise<WorkbookFileChangedChoice> => {throw Error("The file did not change on disk: Save must not ask.");};
/** Save as the user's gesture does it: the permission request starts synchronously in the gesture. */
const save = (fake: FakeFileSystemAccess, host: WorkbookLibraryHost, confirm: () => Promise<WorkbookFileChangedChoice> = notAsked) => {
  fake.gesture(() => void host.requestFilePermission());
  return host.saveToFile(confirm);
};

it("writes the stored native bytes to the linked file on Save; the file reopens equal to the stored document", async () => {
  const {fake, handle, host, repository} = await openLinked();
  expect(host.fileLink).toEqual({name: "Plan.msheet", upToDate: true});
  await paste(host, "Edited");
  expect(host.fileLink).toEqual({name: "Plan.msheet", upToDate: false});
  expect(await save(fake, host)).toEqual({status: "saved"});
  const stored = await repository.get(host.entry.id);
  expect(fake.bytes(handle)).toEqual(stored.document);
  expect(stored.document).not.toEqual((await adapter.export(host.session.snapshot().workbook.document())).bytes);
  expect((await adapter.import(fake.bytes(handle))).document).toEqual((await adapter.import(stored.document)).document);
  expect(await a1(fake.bytes(handle))).toBe("Edited");
  expect(host.fileLink).toEqual({name: "Plan.msheet", upToDate: true});
  expect(await repository.link(host.entry.id)).toMatchObject({name: "Plan.msheet", version: stored.entry.version,
    fingerprint: {size: stored.document.byteLength, lastModified: fake.lastModified(handle)}});
  expect(fake.permissionRequests).toEqual([{name: "Plan.msheet", gesture: true}]);
});

it("never writes the file on autosave", async () => {
  const {fake, handle, host, original} = await openLinked();
  const before = fake.lastModified(handle);
  await paste(host, "One"); await paste(host, "Two");
  expect(host.state).toBe("saved");
  expect(fake.bytes(handle)).toEqual(original);
  expect(fake.lastModified(handle)).toBe(before);
  expect(host.fileLink).toEqual({name: "Plan.msheet", upToDate: false});
});

it("confirms a Save with nothing new for the file without asking permission or writing", async () => {
  const {fake, handle, host, original} = await openLinked();
  const before = fake.lastModified(handle);
  expect(await host.saveToFile(notAsked)).toEqual({status: "upToDate"});
  expect(fake.permissionRequests).toEqual([]);
  expect(fake.bytes(handle)).toEqual(original);
  expect(fake.lastModified(handle)).toBe(before);
});

it("refuses to write from a stale tab: the file keeps what the other tab wrote", async () => {
  const {fake, handle, host: first, repository} = await openLinked();
  const second = await fixture(repository, fake);
  expect(second.entry.id).toBe(first.entry.id);
  await paste(first, "From the first tab");
  expect(await save(fake, first)).toEqual({status: "saved"});
  const written = fake.bytes(handle), writtenAt = fake.lastModified(handle);
  expect(await save(fake, second)).toEqual({status: "failed", reason: "conflict"});
  // Without a pending permission request (Save when the tab thinks the file is up to date) the stored link shows the
  // file moved on: the Save goes through the checks (permission is already granted) and still refuses.
  expect(second.fileLink).toEqual({name: "Plan.msheet", upToDate: true});
  expect(await second.saveToFile(notAsked)).toEqual({status: "failed", reason: "conflict"});
  expect(fake.bytes(handle)).toEqual(written);
  expect(fake.lastModified(handle)).toBe(writtenAt);
  expect(await a1(fake.bytes(handle))).toBe("From the first tab");
});

it("refuses to write the file when the browser copy could not be saved", async () => {
  const {fake, handle, host, repository, original} = await openLinked();
  vi.spyOn(repository, "save").mockRejectedValue(Error("Quota exceeded"));
  await paste(host, "Not stored");
  expect(host.state).toBe("error");
  expect(host.fileLink).toEqual({name: "Plan.msheet", upToDate: false});
  expect(await save(fake, host)).toEqual({status: "failed", reason: "browserSave"});
  expect(fake.bytes(handle)).toEqual(original);
});

it("asks before overwriting a file changed on disk: Cancel and Save as leave it, Overwrite writes", async () => {
  const {fake, handle, host, repository} = await openLinked();
  await paste(host, "Mine");
  const theirs = await nativeBytes("Theirs");
  fake.replaceExternally(handle, theirs);
  const asked: string[] = [];
  const answer = (choice: WorkbookFileChangedChoice) => async () => {asked.push(choice); return choice;};
  expect(await save(fake, host, answer("cancel"))).toEqual({status: "cancelled"});
  expect(await save(fake, host, answer("saveAs"))).toEqual({status: "saveAs"});
  expect(asked).toEqual(["cancel", "saveAs"]);
  expect(fake.bytes(handle)).toEqual(theirs);
  expect(host.fileLink).toEqual({name: "Plan.msheet", upToDate: false});
  expect(await save(fake, host, answer("overwrite"))).toEqual({status: "saved"});
  expect(asked).toEqual(["cancel", "saveAs", "overwrite"]);
  expect(fake.bytes(handle)).toEqual((await repository.get(host.entry.id)).document);
  expect(await a1(fake.bytes(handle))).toBe("Mine");
  // The new fingerprint is remembered: the next Save of a new edit does not ask again.
  await paste(host, "Mine again");
  expect(await save(fake, host)).toEqual({status: "saved"});
  expect(await a1(fake.bytes(handle))).toBe("Mine again");
});

it("keeps the original file, the committed edit and the saved browser copy when the write fails", async () => {
  const {fake, handle, host, repository, original} = await openLinked();
  await paste(host, "Committed");
  fake.failNextWrite();
  expect(await save(fake, host)).toEqual({status: "failed", reason: "other"});
  expect(fake.bytes(handle)).toEqual(original);
  expect(host.state).toBe("saved");
  expect(host.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("Committed");
  expect(await a1((await repository.get(host.entry.id)).document)).toBe("Committed");
  expect(host.fileLink).toEqual({name: "Plan.msheet", upToDate: false});
  // Retry succeeds.
  expect(await save(fake, host)).toEqual({status: "saved"});
  expect(await a1(fake.bytes(handle))).toBe("Committed");
});

it("leaves the file unchanged until the write closes", async () => {
  const {fake, handle, host, original} = await openLinked();
  await paste(host, "Pending");
  const {staged, release} = fake.holdWrites();
  const saving = save(fake, host);
  await staged;
  expect(fake.bytes(handle)).toEqual(original);
  release();
  expect(await saving).toEqual({status: "saved"});
  expect(await a1(fake.bytes(handle))).toBe("Pending");
});

it("names a moved or deleted file and a refused permission", async () => {
  const removed = await openLinked();
  await paste(removed.host, "Edit");
  removed.fake.remove(removed.handle);
  expect(await save(removed.fake, removed.host)).toEqual({status: "failed", reason: "notFound"});

  const denied = await openLinked();
  await paste(denied.host, "Edit");
  denied.fake.answerPermissions("denied");
  expect(await save(denied.fake, denied.host)).toEqual({status: "failed", reason: "permission"});
  expect(denied.fake.bytes(denied.handle)).toEqual(denied.original);
});

it("refuses a permission request made outside the user's gesture", async () => {
  const {fake, handle, host, original} = await openLinked();
  await paste(host, "Edit");
  expect(await host.requestFilePermission()).toBe(false);
  expect(await host.saveToFile(notAsked)).toEqual({status: "failed", reason: "permission"});
  expect(fake.permissionRequests).toEqual([{name: "Plan.msheet", gesture: false}]);
  expect(fake.bytes(handle)).toEqual(original);
});

it("keeps the link across a reload, with whether the file holds the saved version", async () => {
  const {fake, host, repository} = await openLinked();
  await paste(host, "Saved to file");
  expect(await save(fake, host)).toEqual({status: "saved"});
  expect((await fixture(repository, fake)).fileLink).toEqual({name: "Plan.msheet", upToDate: true});
  await paste(host, "Only in the browser");
  const reloaded = await fixture(repository, fake);
  expect(reloaded.entry.id).toBe(host.entry.id);
  expect(reloaded.fileLink).toEqual({name: "Plan.msheet", upToDate: false});
});

it("deletes the link with its workbook, and unlinks on request", async () => {
  const {host, repository} = await openLinked(), linked = host.entry.id;
  expect(await repository.linkedIds()).toEqual([linked]);
  await host.unlinkFile();
  expect(host.fileLink).toBeNull();
  expect(await repository.link(linked)).toBeNull();
  expect(await repository.linkedIds()).toEqual([]);

  const other = await openLinked(), id = other.host.entry.id;
  await other.host.create();
  expect(await other.repository.linkedIds()).toEqual([id]);
  await other.host.remove(id);
  expect(await other.repository.link(id)).toBeNull();
  expect(await other.repository.linkedIds()).toEqual([]);
});

it("creates no link for Make a copy or a new copy after a conflict", async () => {
  const {host, repository} = await openLinked(), linked = host.entry.id;
  await host.duplicate(linked, "Plan (copy)");
  expect(host.entry.id).not.toBe(linked);
  expect(host.fileLink).toBeNull();
  await host.open(linked);
  expect(host.fileLink).toEqual({name: "Plan.msheet", upToDate: true});
  await host.saveAsNew();
  expect(host.entry.id).not.toBe(linked);
  expect(host.fileLink).toBeNull();
  // The startup workbook, the opened file, the copy and the new copy.
  expect(await repository.list()).toHaveLength(4);
  expect(await repository.linkedIds()).toEqual([linked]);
});

it("does not link an XLSX file opened with a handle", async () => {
  const fake = new FakeFileSystemAccess(), repository = new IndexedDbWorkbookLibrary(new IDBFactory());
  const session = createWorkbookSession({rows: 3, cols: 3}, () => {});
  await session.pasteText("Spreadsheet");
  const xlsx = (await (await createWorkbookFileFormats({})("xlsx")).export(session.snapshot().workbook.document())).bytes;
  session.dispose();
  const handle: FakeFileHandle = fake.addFile("Plan.xlsx", xlsx), host = await fixture(repository, fake);
  await host.import(await fake.read(handle), {handle});
  expect(host.entry.fileName).toBe("Plan.xlsx");
  expect(host.fileLink).toBeNull();
  expect(await repository.linkedIds()).toEqual([]);
});

it("upgrades a version 1 library, keeping its entries, and stores links only for existing entries", async () => {
  const factory = new IDBFactory();
  const legacy = await new Promise<IDBDatabase>((resolve, reject) => {
    const request = factory.open(LIBRARY_DATABASE_NAME, 1);
    request.onupgradeneeded = () => {for (const name of ["metadata", "documents", "preferences"]) request.result.createObjectStore(name);};
    request.onsuccess = () => resolve(request.result); request.onerror = () => reject(request.error);
  });
  await new Promise<void>((resolve, reject) => {
    const tx = legacy.transaction(["metadata", "documents", "preferences"], "readwrite");
    tx.objectStore("metadata").put({id: "kept", name: "Kept", fileName: null, source: null, size: 3, createdAt: 1, updatedAt: 2, version: 4}, "kept");
    tx.objectStore("documents").put(new Uint8Array([1, 2, 3]), "kept");
    tx.objectStore("preferences").put("kept", "activeId");
    tx.oncomplete = () => resolve(); tx.onerror = () => reject(tx.error);
  });
  legacy.close();
  const repository = new IndexedDbWorkbookLibrary(factory);
  expect((await repository.list()).map(entry => [entry.id, entry.name, entry.version])).toEqual([["kept", "Kept", 4]]);
  expect((await repository.get("kept")).document).toEqual(new Uint8Array([1, 2, 3]));
  expect(await repository.active()).toBe("kept");
  expect(LIBRARY_DATABASE_VERSION).toBe(3);
  expect(await repository.link("kept")).toBeNull();
  const link = {linkId: "link-1", handle: {name: "Kept.msheet", token: "t"}, name: "Kept.msheet", version: null, fingerprint: null};
  await repository.setLink("kept", link);
  expect(await repository.link("kept")).toEqual(link);
  expect(await repository.linkedIds()).toEqual(["kept"]);
  await expect(repository.setLink("missing", link)).rejects.toBeInstanceOf(WorkbookLibraryConflict);
  expect(await repository.linkedIds()).toEqual(["kept"]);
});

it.each([
  {name: "no handle", value: {linkId: "l", name: "Plan.msheet", version: 1, fingerprint: null}},
  {name: "a bad version", value: {linkId: "l", handle: {name: "Plan.msheet"}, name: "Plan.msheet", version: 0, fingerprint: null}},
  {name: "a bad fingerprint", value: {linkId: "l", handle: {name: "Plan.msheet"}, name: "Plan.msheet", version: 1, fingerprint: {size: -1, lastModified: 1}}},
  {name: "no link identity", value: {handle: {name: "Plan.msheet"}, name: "Plan.msheet", version: 1, fingerprint: null}},
])("reads a stored link with $name as no link", async ({value}) => {
  const factory = new IDBFactory(), repository = new IndexedDbWorkbookLibrary(factory);
  const {entry} = await repository.create(new Uint8Array([1]));
  const db = await new Promise<IDBDatabase>(resolve => {const request = factory.open(LIBRARY_DATABASE_NAME, LIBRARY_DATABASE_VERSION); request.onsuccess = () => resolve(request.result);});
  await new Promise<void>(resolve => {const tx = db.transaction("fileLinks", "readwrite"); tx.objectStore("fileLinks").put(value, entry.id); tx.oncomplete = () => resolve();});
  db.close();
  expect(await repository.link(entry.id)).toBeNull();
});

it("rechecks the stored version after the Overwrite answer: a newer version written meanwhile is never replaced", async () => {
  const {fake, handle, host: first, repository} = await openLinked();
  await paste(first, "First tab, version 2");
  fake.replaceExternally(handle, await nativeBytes("Changed elsewhere"));
  let written: Uint8Array | undefined;
  const result = await save(fake, first, async () => {
    // While the first tab waits for the answer, a second tab saves version 3 to the file.
    const second = await fixture(repository, fake);
    await paste(second, "Second tab, version 3");
    expect(await save(fake, second, async () => "overwrite")).toEqual({status: "saved"});
    written = fake.bytes(handle);
    return "overwrite";
  });
  expect(result).toEqual({status: "failed", reason: "conflict"});
  expect(fake.bytes(handle)).toEqual(written);
  expect(await a1(fake.bytes(handle))).toBe("Second tab, version 3");
  expect((await repository.link(first.entry.id))?.version).toBe(3);
});

it("records no fingerprint when the file read after the write is not what was written", async () => {
  const {fake, handle, host, repository} = await openLinked();
  await paste(host, "Mine");
  const replacement = await nativeBytes("Replaced right after the write, by another application");
  fake.afterNextClose(() => fake.replaceExternally(handle, replacement));
  expect(await save(fake, host)).toEqual({status: "saved"});
  expect((await repository.link(host.entry.id))?.fingerprint).toBeNull();
  await paste(host, "Mine again");
  const asked: string[] = [];
  expect(await save(fake, host, async () => {asked.push("asked"); return "cancel";})).toEqual({status: "cancelled"});
  expect(asked).toEqual(["asked"]);
  expect(fake.bytes(handle)).toEqual(replacement);
});

it("runs a second Save after the first write finishes, so the later edit reaches the file", async () => {
  const {fake, handle, host, repository} = await openLinked();
  await paste(host, "First");
  const {staged, release} = fake.holdWrites();
  const first = save(fake, host);
  await staged;
  await paste(host, "Second");
  // Hold the second Save's write too, and let it close first if it gets there while the first write is still open.
  const later = fake.holdWrites();
  const second = save(fake, host);
  await Promise.race([later.staged, new Promise(resolve => setTimeout(resolve, 100))]);
  later.release();
  await Promise.race([second, new Promise(resolve => setTimeout(resolve, 100))]);
  release();
  expect(await first).toEqual({status: "saved"});
  expect(await second).toEqual({status: "saved"});
  expect(await a1(fake.bytes(handle))).toBe("Second");
  const stored = await repository.get(host.entry.id);
  expect(fake.bytes(handle)).toEqual(stored.document);
  expect((await repository.link(host.entry.id))?.version).toBe(stored.entry.version);
  expect(host.fileLink).toEqual({name: "Plan.msheet", upToDate: true});
});

it("does not write a file another tab unlinked before the Save looked the link up", async () => {
  const {fake, handle, host, repository, original} = await openLinked();
  const other = await fixture(repository, fake);
  await other.unlinkFile();
  await paste(host, "Edit");
  expect(host.fileLink).toEqual({name: "Plan.msheet", upToDate: false});
  expect(await save(fake, host)).toEqual({status: "failed", reason: "unlinked"});
  expect(fake.bytes(handle)).toEqual(original);
  expect(await repository.link(host.entry.id)).toBeNull();
  expect(host.fileLink).toBeNull();
});

it("does not restore a link another tab removed while the write was in progress", async () => {
  const {fake, handle, host, repository} = await openLinked();
  const other = await fixture(repository, fake);
  await paste(host, "Edit");
  const {staged, release} = fake.holdWrites();
  const saving = save(fake, host);
  await staged;
  await other.unlinkFile();
  release();
  expect(await saving).toEqual({status: "saved"});
  expect(await a1(fake.bytes(handle))).toBe("Edit");
  expect(await repository.link(host.entry.id)).toBeNull();
  expect(await repository.linkedIds()).toEqual([]);
  expect(host.fileLink).toBeNull();
});

it("reports a stale tab's Save as a conflict even when the file permission is refused; the file is unchanged", async () => {
  const {fake, handle, host: first, repository} = await openLinked();
  const second = await fixture(repository, fake);
  await paste(first, "From the first tab");
  expect(await save(fake, first)).toEqual({status: "saved"});
  const written = fake.bytes(handle);
  fake.resetPermission(handle); fake.answerPermissions("denied");
  expect(await save(fake, second)).toEqual({status: "failed", reason: "conflict"});
  expect(fake.bytes(handle)).toEqual(written);
});

it("downloads this tab's content when another tab deleted the workbook", async () => {
  const {fake, host, repository} = await openLinked();
  await paste(host, "Only this tab has it");
  const other = await fixture(repository, fake), id = host.entry.id;
  await other.create();
  await other.remove(id);
  expect(await save(fake, host)).toEqual({status: "failed", reason: "conflict"});
  expect(await a1(await host.bytes(id))).toBe("Only this tab has it");
});

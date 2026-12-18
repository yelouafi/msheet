// Other ways a workbook gets linked to a .msheet file (File System Access) through the library host, with fake
// IndexedDB and the strict fake file system: Save as… to a picked file, and reopening a file whose saved copy is opened.
import {IDBFactory} from "fake-indexeddb";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {IndexedDbWorkbookLibrary} from "../workbook-library";
import {openWorkbookLibraryHost, type WorkbookFileChangedChoice, type WorkbookLibraryHost} from "../workbook-library-host";
import {FakeFileSystemAccess} from "../../__tests__/fake-file-system-access";

const hosts: WorkbookLibraryHost[] = [];
afterEach(async () => {for (const host of hosts.splice(0)) {host.dispose(); await host.flush();} vi.restoreAllMocks();});
const adapter = new RuntimeMsheetFormatAdapter({});

async function fixture(repository: IndexedDbWorkbookLibrary, fake: FakeFileSystemAccess) {
  const host = await openWorkbookLibraryHost(repository, {runtime: {rows: 20, cols: 10}, onError: () => {}, fileAccess: fake});
  hosts.push(host); return host;
}
async function nativeBytes(input: string) {
  const session = createWorkbookSession({rows: 3, cols: 3}, () => {});
  try {
    expect((await session.pasteText(input)).status).toBe("committed");
    return (await adapter.export(session.snapshot().workbook.document())).bytes;
  } finally {session.dispose();}
}
const paste = async (host: WorkbookLibraryHost, text: string) => {expect((await host.session.pasteText(text)).status).toBe("committed"); await host.flush();};
const a1 = async (bytes: Uint8Array) => {
  const content = (await adapter.import(bytes)).document.sheets["sheet-1"].cells.find(cell => cell.row === 0 && cell.col === 0)?.data.content;
  return content?.kind === "literal" ? content.input : undefined;
};
const save = (fake: FakeFileSystemAccess, host: WorkbookLibraryHost, confirm: () => Promise<WorkbookFileChangedChoice>) => {
  fake.gesture(() => void host.requestFilePermission());
  return host.saveToFile(confirm);
};
/** The save picker's answer: an empty new file the user named, write permission granted as the browser does. */
const picked = (fake: FakeFileSystemAccess, name = "New.msheet") => {
  const handle = fake.addFile(name, new Uint8Array());
  fake.queuePick(handle);
  return fake.gesture(() => fake.pickSave!(name)).then(result => {expect(result).toBe(handle); return handle;});
};

it("Save as to a picked file writes the stored current version and links the workbook to it", async () => {
  const fake = new FakeFileSystemAccess(), repository = new IndexedDbWorkbookLibrary(new IDBFactory());
  const host = await fixture(repository, fake);
  await paste(host, "Mine");
  expect(host.fileLink).toBeNull();
  const handle = await picked(fake);
  expect(await host.saveToNewFile(handle)).toEqual({linked: true});
  const stored = await repository.get(host.entry.id);
  expect(fake.bytes(handle)).toEqual(stored.document);
  expect(host.fileLink).toEqual({name: "New.msheet", upToDate: true});
  expect(await repository.link(host.entry.id)).toMatchObject({name: "New.msheet", version: stored.entry.version,
    fingerprint: {size: stored.document.byteLength, lastModified: fake.lastModified(handle)}});
  expect(await host.linkedIds()).toEqual([host.entry.id]);
  // Save then writes the new file.
  await paste(host, "Later");
  expect(await save(fake, host, async () => {throw Error("unchanged file: no question");})).toEqual({status: "saved"});
  expect(await a1(fake.bytes(handle))).toBe("Later");
});

it("Save as writes a rescue copy and links nothing when the browser copy could not be saved", async () => {
  vi.spyOn(console, "error").mockImplementation(() => {});
  const fake = new FakeFileSystemAccess(), repository = new IndexedDbWorkbookLibrary(new IDBFactory());
  const host = await fixture(repository, fake);
  vi.spyOn(repository, "save").mockRejectedValue(new Error("QuotaExceededError"));
  expect((await host.session.pasteText("Unsaved")).status).toBe("committed");
  await host.flush();
  expect(host.state).toBe("error");
  const handle = await picked(fake);
  expect(await host.saveToNewFile(handle)).toEqual({linked: false});
  expect(await a1(fake.bytes(handle))).toBe("Unsaved");
  expect(host.fileLink).toBeNull();
  expect(await repository.link(host.entry.id)).toBeNull();
  expect(await host.linkedIds()).toEqual([]);
});

it("Save as from a stale tab writes this tab's content and links nothing", async () => {
  const fake = new FakeFileSystemAccess(), repository = new IndexedDbWorkbookLibrary(new IDBFactory());
  const host = await fixture(repository, fake);
  await paste(host, "This tab");
  // Another tab saved a newer version since.
  await repository.save(host.entry.id, host.entry.version, await nativeBytes("Other tab"));
  const handle = await picked(fake);
  expect(await host.saveToNewFile(handle)).toEqual({linked: false});
  expect(await a1(fake.bytes(handle))).toBe("This tab");
  expect(host.fileLink).toBeNull();
  expect(await repository.link(host.entry.id)).toBeNull();
});

it("relinks a reopened file whose bytes differ from the saved copy with unknown version and content: the first Save asks", async () => {
  const fake = new FakeFileSystemAccess(), repository = new IndexedDbWorkbookLibrary(new IDBFactory());
  const host = await fixture(repository, fake);
  await paste(host, "Browser copy");
  const handle = fake.addFile("Plan.msheet", await nativeBytes("On disk"));
  await host.relinkFile(handle);
  expect(host.fileLink).toEqual({name: "Plan.msheet", upToDate: false});
  expect(await repository.link(host.entry.id)).toMatchObject({name: "Plan.msheet", version: null, fingerprint: null});
  const asked: string[] = [];
  expect(await save(fake, host, async () => {asked.push("asked"); return "cancel";})).toEqual({status: "cancelled"});
  expect(asked).toEqual(["asked"]);
  expect(await a1(fake.bytes(handle))).toBe("On disk");
  expect(await save(fake, host, async () => "overwrite")).toEqual({status: "saved"});
  expect(await a1(fake.bytes(handle))).toBe("Browser copy");
  expect(host.fileLink).toEqual({name: "Plan.msheet", upToDate: true});
});

it("relinks only native files", async () => {
  const fake = new FakeFileSystemAccess(), repository = new IndexedDbWorkbookLibrary(new IDBFactory());
  const host = await fixture(repository, fake);
  const handle = fake.addFile("Plan.xlsx", new Uint8Array([1, 2, 3]));
  await host.relinkFile(handle);
  expect(host.fileLink).toBeNull();
  expect(await repository.link(host.entry.id)).toBeNull();
});

it("Replace links the new entry to the reopened file and drops the replaced entry's link", async () => {
  const fake = new FakeFileSystemAccess(), repository = new IndexedDbWorkbookLibrary(new IDBFactory());
  const host = await fixture(repository, fake);
  const first = fake.addFile("Plan.msheet", await nativeBytes("First"));
  await host.import(await fake.read(first), {handle: first});
  const old = host.entry;
  fake.replaceExternally(first, await nativeBytes("Second"));
  const file = await fake.read(first);
  await host.importReplacing(file, old.id, old.version, {handle: first});
  expect(host.entry.id).not.toBe(old.id);
  expect(host.fileLink).toEqual({name: "Plan.msheet", upToDate: true});
  expect(await repository.link(host.entry.id)).toMatchObject({name: "Plan.msheet", version: host.entry.version,
    fingerprint: {size: file.size, lastModified: file.lastModified}});
  expect(await host.linkedIds()).toEqual([host.entry.id]);
});

it("Save as to another file waits for a Save in progress, so the new link is the one that stays", async () => {
  const fake = new FakeFileSystemAccess(), repository = new IndexedDbWorkbookLibrary(new IDBFactory());
  const host = await fixture(repository, fake);
  const first = fake.addFile("Plan.msheet", await nativeBytes("On disk"));
  await host.import(await fake.read(first), {handle: first});
  await paste(host, "Edited");
  const held = fake.holdWrites();
  const saving = save(fake, host, async () => {throw Error("unchanged file: no question");});
  await held.staged;
  const target = await picked(fake);
  const savingAs = host.saveToNewFile(target);
  // Give an unqueued Save as time to link the new file before the held Save records its own link.
  await Promise.race([savingAs, new Promise(resolve => setTimeout(resolve, 100))]);
  held.release();
  expect(await saving).toEqual({status: "saved"});
  expect(await savingAs).toEqual({linked: true});
  expect(host.fileLink).toEqual({name: "New.msheet", upToDate: true});
  expect(await repository.link(host.entry.id)).toMatchObject({name: "New.msheet", version: host.entry.version});
  expect(await a1(fake.bytes(first))).toBe("Edited");
  expect(await a1(fake.bytes(target))).toBe("Edited");
});

// Link identity: each tab acts only on the link it loaded; another tab's relink is adopted, never overwritten.
const noQuestion = async (): Promise<WorkbookFileChangedChoice> => {throw Error("unchanged file: no question");};
async function linkedTabs() {
  const fake = new FakeFileSystemAccess(), repository = new IndexedDbWorkbookLibrary(new IDBFactory());
  const a = await fixture(repository, fake);
  const original = await nativeBytes("On disk"), handle = fake.addFile("Plan.msheet", original);
  await a.import(await fake.read(handle), {handle});
  const b = await fixture(repository, fake);
  expect(b.entry.id).toBe(a.entry.id);
  return {fake, repository, a, b, handle, original};
}

it("does not write the file this tab linked once another tab relinked the workbook: it adopts the new link, and Save again writes it", async () => {
  const {fake, repository, a, b, handle, original} = await linkedTabs();
  const target = await picked(fake);
  expect(await b.saveToNewFile(target)).toEqual({linked: true});
  const written = fake.bytes(target);
  await paste(a, "From A");
  expect(await save(fake, a, noQuestion)).toEqual({status: "failed", reason: "relinked", linkedTo: "New.msheet"});
  expect(fake.bytes(handle)).toEqual(original);
  expect(fake.bytes(target)).toEqual(written);
  expect(a.fileLink).toEqual({name: "New.msheet", upToDate: false});
  expect(await save(fake, a, noQuestion)).toEqual({status: "saved"});
  expect(await a1(fake.bytes(target))).toBe("From A");
  expect(fake.bytes(handle)).toEqual(original);
  expect(await repository.link(a.entry.id)).toMatchObject({name: "New.msheet", version: a.entry.version});
});

it("leaves another tab's new link in place when a Save held at the write finishes afterwards", async () => {
  const {fake, repository, a, handle} = await linkedTabs();
  await paste(a, "From A");
  // Another tab opened after the edit, so its Save as links the current version.
  const b = await fixture(repository, fake);
  const held = fake.holdWrites();
  const saving = save(fake, a, noQuestion);
  await held.staged;
  const target = await picked(fake);
  expect(await b.saveToNewFile(target)).toEqual({linked: true});
  held.release();
  expect(await saving).toEqual({status: "saved"});
  expect(await a1(fake.bytes(handle))).toBe("From A");
  expect(await repository.link(a.entry.id)).toMatchObject({name: "New.msheet"});
  expect(a.fileLink?.name).toBe("New.msheet");
});

it("relinks a reopened file as up to date only when its bytes are the stored version", async () => {
  const fake = new FakeFileSystemAccess(), repository = new IndexedDbWorkbookLibrary(new IDBFactory());
  const host = await fixture(repository, fake);
  await paste(host, "Stored");
  const stored = await repository.get(host.entry.id);
  // Same length, different bytes: not the stored version.
  const different = stored.document.slice(); different[different.length - 1] ^= 1;
  const other = fake.addFile("Plan.msheet", different);
  await host.relinkFile(other);
  expect(await repository.link(host.entry.id)).toMatchObject({name: "Plan.msheet", version: null, fingerprint: null});
  expect(host.fileLink).toEqual({name: "Plan.msheet", upToDate: false});
  const same = fake.addFile("Plan.msheet", stored.document);
  await host.relinkFile(same);
  expect(await repository.link(host.entry.id)).toMatchObject({version: stored.entry.version,
    fingerprint: {size: stored.document.byteLength, lastModified: fake.lastModified(same)}});
  expect(host.fileLink).toEqual({name: "Plan.msheet", upToDate: true});
});

it("records no fingerprint when an equal-length replacement follows the write (Save and Save as)", async () => {
  const {fake, repository, a, handle} = await linkedTabs();
  await paste(a, "Edited");
  fake.afterNextClose(() => {const now = fake.bytes(handle); now[now.length - 1] ^= 1; fake.replaceExternally(handle, now);});
  expect(await save(fake, a, noQuestion)).toEqual({status: "saved"});
  expect(await repository.link(a.entry.id)).toMatchObject({version: a.entry.version, fingerprint: null});
  const target = fake.addFile("New.msheet", new Uint8Array());
  fake.queuePick(target);
  await fake.gesture(() => fake.pickSave!("New.msheet"));
  fake.afterNextClose(() => {const now = fake.bytes(target); now[0] ^= 1; fake.replaceExternally(target, now);});
  expect(await a.saveToNewFile(target)).toEqual({linked: true});
  expect(await repository.link(a.entry.id)).toMatchObject({name: "New.msheet", fingerprint: null});
});

it("Save as links nothing when another tab saved a newer version while the file was written; the previous link stays", async () => {
  const {fake, repository, a, handle, original} = await linkedTabs();
  const before = await repository.link(a.entry.id);
  const held = fake.holdWrites();
  const target = await picked(fake);
  const savingAs = a.saveToNewFile(target);
  await held.staged;
  await repository.save(a.entry.id, a.entry.version, await nativeBytes("Other tab"));
  held.release();
  expect(await savingAs).toEqual({linked: false});
  expect(await repository.link(a.entry.id)).toEqual(before);
  expect(a.fileLink?.name).toBe("Plan.msheet");
  expect(await a1(fake.bytes(target))).toBe("On disk");
  expect(fake.bytes(handle)).toEqual(original);
});

it("a stale Unlink leaves another tab's new link and adopts it", async () => {
  const {fake, repository, a, b} = await linkedTabs();
  const target = await picked(fake);
  expect(await b.saveToNewFile(target)).toEqual({linked: true});
  expect(await a.unlinkFile()).toBe(false);
  expect(await repository.link(a.entry.id)).toMatchObject({name: "New.msheet"});
  expect(a.fileLink?.name).toBe("New.msheet");
  expect(await b.unlinkFile()).toBe(true);
  expect(await repository.link(a.entry.id)).toBeNull();
});

it("does not confirm a Save with nothing new as saved to this tab's file once another tab relinked the workbook", async () => {
  const {fake, a, b, handle, original} = await linkedTabs();
  const target = await picked(fake);
  expect(await b.saveToNewFile(target)).toEqual({linked: true});
  // Nothing new in this tab: no permission request, as the Save gesture does it then.
  expect(await a.saveToFile(noQuestion)).toEqual({status: "failed", reason: "relinked", linkedTo: "New.msheet"});
  expect(a.fileLink).toEqual({name: "New.msheet", upToDate: true});
  expect(fake.bytes(handle)).toEqual(original);
  expect(fake.permissionRequests).toEqual([]);
});

it("adopts another tab's relink made while the changed-on-disk question waited, and overwrites nothing", async () => {
  const {fake, repository, a, handle} = await linkedTabs();
  await paste(a, "From A");
  const changed = await nativeBytes("Changed elsewhere");
  fake.replaceExternally(handle, changed);
  let answer!: (choice: WorkbookFileChangedChoice) => void;
  const asked = new Promise<void>(resolve => {
    void save(fake, a, () => {resolve(); return new Promise(next => {answer = next;});}).then(result => {outcome = result;});
  });
  let outcome: unknown;
  await asked;
  const b = await fixture(repository, fake), target = await picked(fake);
  expect(await b.saveToNewFile(target)).toEqual({linked: true});
  const written = fake.bytes(target);
  answer("overwrite");
  await vi.waitFor(() => expect(outcome).toEqual({status: "failed", reason: "relinked", linkedTo: "New.msheet"}));
  expect(fake.bytes(handle)).toEqual(changed);
  expect(fake.bytes(target)).toEqual(written);
  expect(a.fileLink?.name).toBe("New.msheet");
});

it("a Save started before an earlier Save adopted another tab's link does not write the adopted file", async () => {
  const {fake, repository, a, handle, original} = await linkedTabs();
  await paste(a, "From A");
  const b = await fixture(repository, fake), target = await picked(fake);
  expect(await b.saveToNewFile(target)).toEqual({linked: true});
  const written = fake.bytes(target);
  const first = save(fake, a, noQuestion), second = save(fake, a, noQuestion);
  expect(await first).toEqual({status: "failed", reason: "relinked", linkedTo: "New.msheet"});
  expect(await second).toEqual({status: "failed", reason: "relinked", linkedTo: "New.msheet"});
  expect(fake.bytes(target)).toEqual(written);
  expect(fake.bytes(handle)).toEqual(original);
});

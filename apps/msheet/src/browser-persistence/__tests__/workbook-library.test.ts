import {IDBFactory} from "fake-indexeddb";
import {storedDocument, storedLibraryContents} from "./indexeddb-test-storage";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {RuntimeMsheetFormatAdapter, type RuntimeWorkbookDocument} from "@msheet/msheet-format/runtime";
import {IndexedDbWorkbookLibrary, WorkbookLibraryConflict} from "../workbook-library";
import {openWorkbookLibraryHost, WorkbookLibrarySaveError, WorkbookOpenCleanupError, WORKBOOK_OPEN_PHASE_STAGES, type WorkbookLibraryHost} from "../workbook-library-host";
import {createWorkbookFileFormats} from "../../workbook-file-formats";

const hosts: WorkbookLibraryHost[] = [];
afterEach(async () => {for (const host of hosts.splice(0)) {host.dispose(); await host.flush();} vi.restoreAllMocks(); vi.unstubAllGlobals();});
async function fixture(repository = new IndexedDbWorkbookLibrary(new IDBFactory()), extra = {}) {
  const errors = vi.fn();
  const host = await openWorkbookLibraryHost(repository, {runtime: {rows: 20, cols: 10}, onError: errors, ...extra});
  hosts.push(host); return {repository, host, errors};
}
const paste = async (host: WorkbookLibraryHost, text: string) => {expect((await host.session.pasteText(text)).status).toBe("committed");};
const literalInput = (document: RuntimeWorkbookDocument) => {const content = document.sheets["sheet-1"].cells[0].data.content; expect(content.kind).toBe("literal"); return content.kind === "literal" ? content.input : undefined;};
const adapter = new RuntimeMsheetFormatAdapter({});
const saved = async (repository: IndexedDbWorkbookLibrary, id: string) => (await adapter.import((await repository.get(id)).document)).document;

it("keeps blank and edited workbooks independently, switches sessions and restores the last active workbook", async () => {
  const {host, repository} = await fixture(), first = host.entry.id, previous = host.session;
  await paste(host, "First"); await host.create(); const second = host.entry.id;
  expect(second).not.toBe(first); expect(host.session).not.toBe(previous);
  expect(host.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})).toBeUndefined();
  expect(literalInput((await saved(repository, first)))).toBe("First");
  await paste(host, "Second"); await host.open(first);
  expect(host.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("First");
  expect(host.session.snapshot().history.undoDepth).toBe(0);
  expect(literalInput((await saved(repository, second)))).toBe("Second");
  const reopened = await fixture(repository); expect(reopened.host.entry.id).toBe(first);
  expect(await host.list()).toHaveLength(2);
});

it("renames through session commands, supports inactive renames and creates independent duplicates", async () => {
  const {host, repository} = await fixture(), first = host.entry.id;
  await paste(host, "42\t=A1+1"); await host.rename(first, "Budget");
  expect(host.session.snapshot().history.undoDepth).toBe(2);
  expect((await repository.get(first)).entry.name).toBe("Budget");
  await host.duplicate(first, "Budget (copy)"); const copy = host.entry.id;
  expect(copy).not.toBe(first); expect(host.entry.name).toBe("Budget (copy)");
  expect(host.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.value).toEqual({kind: "number", value: 43});
  await paste(host, "100"); await host.rename(first, "Old Budget");
  expect(host.entry.id).toBe(copy); expect((await saved(repository, first)).settings.workbookName).toBe("Old Budget");
  expect(literalInput((await saved(repository, first)))).toBe("42");
});

it("imports files as new entries and preserves the previous workbook; invalid imports leave the library alone", async () => {
  const {host, repository} = await fixture(), first = host.entry.id;
  await paste(host, "Keep me"); await host.flush();
  const session = createWorkbookSession({rows: 3, cols: 3}, () => {});
  await session.pasteText("Imported"); const bytes = (await adapter.export(session.snapshot().workbook.document())).bytes; session.dispose();
  await host.import({name: "Plan.msheet", size: bytes.length, lastModified: 100, arrayBuffer: async () => bytes.buffer} as File);
  expect(host.entry.id).not.toBe(first); expect(host.entry.fileName).toBe("Plan.msheet");
  expect(literalInput((await saved(repository, first)))).toBe("Keep me");
  const current = host.entry.id;
  await expect(host.import({name: "Broken.msheet", size: 2, arrayBuffer: async () => new TextEncoder().encode("{}").buffer} as File)).rejects.toThrow();
  expect(host.entry.id).toBe(current); expect(await host.list()).toHaveLength(2);
});

it("blocks switching on save failure, retains committed edits and permits retry", async () => {
  const {host, repository, errors} = await fixture(), id = host.entry.id, session = host.session;
  const before = await repository.get(id);
  const save = vi.spyOn(repository, "save").mockRejectedValueOnce(Error("Quota exceeded"));
  await paste(host, "Committed edit"); await host.flush();
  expect(host.state).toBe("error"); expect(errors).toHaveBeenCalled();
  await expect(host.create()).rejects.toBeInstanceOf(WorkbookLibrarySaveError);
  expect(host.entry.id).toBe(id); expect(host.session).toBe(session); expect(await host.list()).toHaveLength(1);
  expect(literalInput((await host.document(id)))).toBe("Committed edit");
  expect(await repository.get(id)).toEqual(before);
  expect(literalInput((await adapter.import(await host.bytes(id))).document)).toBe("Committed edit");
  host.retry(); await host.flush(); expect(host.state).toBe("saved"); expect(save).toHaveBeenCalledTimes(2);
  expect(literalInput(await saved(repository, id))).toBe("Committed edit");
  await host.create(); expect(await host.list()).toHaveLength(2);
});

it("cancels delayed imports on New and rejects imports when the current workbook changes", async () => {
  const {host, repository} = await fixture();
  await paste(host, "Before open"); await host.flush();
  const bytes = (await repository.get(host.entry.id)).document;
  let release!: () => void;
  const file = {name: "Delayed.msheet", size: bytes.length, lastModified: 100, arrayBuffer: () => new Promise<ArrayBuffer>(resolve => {release = () => resolve(new Uint8Array(bytes).buffer);})} as File;
  const pending = host.import(file); expect(host.busy).toBe(true);
  await vi.waitFor(() => expect(release).toBeTypeOf("function"));
  await host.create(); const id = host.entry.id; await paste(host, "New workbook edit");
  release(); expect(await pending).toBeNull(); expect(host.entry.id).toBe(id); expect(await host.list()).toHaveLength(2);
  release = undefined!;
  const changed = host.import(file); await vi.waitFor(() => expect(release).toBeTypeOf("function"));
  await paste(host, "Another edit"); release();
  await expect(changed).rejects.toMatchObject({code: "workbook-changed"});
  expect(host.entry.id).toBe(id); expect(await host.list()).toHaveLength(2);
});

it("waits for pending writes before switching without changing their destination", async () => {
  const {host, repository} = await fixture(), id = host.entry.id;
  const original = repository.save.bind(repository); let release!: () => void;
  vi.spyOn(repository, "save").mockImplementationOnce(async (...args) => {await new Promise<void>(resolve => {release = resolve;}); return original(...args);});
  await paste(host, "Slow save"); await vi.waitFor(() => expect(release).toBeTypeOf("function"));
  const switching = host.create(); expect(host.busy).toBe(true); expect(host.entry.id).toBe(id);
  release(); await switching;
  expect(literalInput((await saved(repository, id)))).toBe("Slow save");
  expect((await saved(repository, host.entry.id)).sheets["sheet-1"].cells).toHaveLength(0);
});

it("rejects stale tab saves and never resurrects a deleted workbook", async () => {
  const {host: first, repository} = await fixture(), {host: second} = await fixture(repository), id = first.entry.id;
  await paste(first, "Winner"); await first.flush();
  await paste(second, "Local unsaved copy"); await second.flush(); expect(second.state).toBe("error");
  expect(literalInput((await saved(repository, id)))).toBe("Winner");
  await expect(second.open(id)).rejects.toBeInstanceOf(WorkbookLibrarySaveError);
  await first.remove(id); expect(await repository.list()).toHaveLength(1); expect(first.entry.id).not.toBe(id);
  second.retry(); await second.flush(); expect(second.state).toBe("error");
  await expect(repository.get(id)).rejects.toBeInstanceOf(WorkbookLibraryConflict);
  expect(literalInput((await second.document(id)))).toBe("Local unsaved copy");
  await second.saveAsNew();
  expect(second.entry.id).not.toBe(id); expect(second.state).toBe("saved");
  expect(literalInput(await saved(repository, second.entry.id))).toBe("Local unsaved copy");
});

it("removes inactive workbooks without replacing the active session", async () => {
  const {host} = await fixture(), first = host.entry.id; await paste(host, "First"); await host.create();
  const second = host.entry.id, session = host.session; await host.remove(first);
  expect(host.entry.id).toBe(second); expect(host.session).toBe(session); expect(await host.list()).toHaveLength(1);
});

it("reopens the latest saved version only when explicitly requested after a conflict", async () => {
  const {host: first, repository} = await fixture(), {host: second} = await fixture(repository);
  await paste(first, "Latest saved version"); await first.flush();
  await paste(second, "My local version"); await second.flush();
  const previous = second.session;
  expect(second.state).toBe("error");
  await second.reloadSaved();
  expect(second.session).not.toBe(previous); expect(second.state).toBe("saved");
  expect(second.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("Latest saved version");
  await paste(second, "New edit"); await second.flush(); expect(second.state).toBe("saved");
});

it("rewrites workbook-qualified formulas when duplicating and does not add invalid duplicates", async () => {
  const {host} = await fixture(); await host.rename(host.entry.id, "Budget");
  expect((await host.session.execute({kind: "name.setFormula", name: "Rate", sheetId: "sheet-1", baseCell: {row: 0, col: 0}, refersTo: "=7"})).status).toBe("committed");
  await paste(host, "=Budget!Rate"); const original = host.entry.id;
  await expect(host.duplicate(original, "Sheet1")).rejects.toThrow(); expect(await host.list()).toHaveLength(1);
  await host.duplicate(original, "Next Budget");
  expect(host.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 7});
  expect(host.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toContain("Next Budget");
  const source = await host.document(original);
  expect(source.sheets["sheet-1"].cells[0].data.content).toEqual({kind: "formula", formula: "=Budget!Rate"});
});

it("rejects corrupt IndexedDB documents without overwriting them", async () => {
  const factory = new IDBFactory(), repository = new IndexedDbWorkbookLibrary(factory);
  const record = await repository.create(new Uint8Array([1]));
  await storedDocument(factory, record.entry.id, {unexpected: true});
  await expect(repository.get(record.entry.id)).rejects.toThrow("The saved workbook is missing or invalid.");
  expect(await storedDocument(factory, record.entry.id)).toEqual({unexpected: true});
  expect(await repository.list()).toHaveLength(1);
});

it.each(["reading", "decodeNative", "decodeAuthored", "reconstructResults", "encodeNative", "serializeNative", "gzipNative", "saving"])("cancel at %s preserves the session, entry, active pointer and library, then unlocks", async target => {
  const {host, repository} = await fixture();
  await paste(host, "Keep this workbook"); await host.flush();
  const session = host.session, snapshot = session.snapshot(), entry = host.entry, entries = await host.list();
  const stored = await repository.get(entry.id);
  const stop = host.subscribe(() => {if (host.progress?.phase === target) host.cancelOpen();});
  try {
    const result = await host.import({name: "Cancel.msheet", size: stored.document.length, lastModified: 100, arrayBuffer: async () => stored.document.buffer} as File);
    expect(result).toBeNull(); expect(host.busy).toBe(false); expect(host.progress).toBeNull();
    expect(host.session).toBe(session); expect(session.snapshot()).toBe(snapshot); expect(host.entry).toBe(entry);
    expect(await host.list()).toEqual(entries); expect(await host.list()).toHaveLength(1);
    expect(await repository.get(entry.id)).toEqual(stored); expect(await repository.active()).toBe(entry.id);
  } finally {stop();}
});

it.each(["record", "active"])("cancel after saving the %s rolls back staging before unlocking", async stage => {
  const {host, repository} = await fixture(), session = host.session, entry = host.entry, entries = await host.list();
  const stored = await repository.get(entry.id), snapshot = session.snapshot();
  if (stage === "record") {
    const create = repository.create.bind(repository);
    vi.spyOn(repository, "create").mockImplementationOnce(async (...args) => {const record = await create(...args); host.cancelOpen(); return record;});
  } else {
    const setActive = repository.setActive.bind(repository);
    vi.spyOn(repository, "setActive").mockImplementationOnce(async id => {await setActive(id); host.cancelOpen();});
  }
  expect(await host.import({name: "Cancel.msheet", size: stored.document.length, lastModified: 100, arrayBuffer: async () => stored.document.buffer} as File)).toBeNull();
  expect(host.busy).toBe(false); expect(host.progress).toBeNull(); expect(host.session).toBe(session); expect(host.entry).toBe(entry);
  expect(session.snapshot()).toBe(snapshot); expect(await host.list()).toEqual(entries); expect(await host.list()).toHaveLength(1);
  expect(await repository.active()).toBe(entry.id); expect(await repository.get(entry.id)).toEqual(stored);
});

it("publishes native open phases in order and holds the lock throughout read, preparation, saving and adoption", async () => {
  const {host, repository} = await fixture(), old = host.entry.id, stored = await repository.get(old);
  const phases: string[] = [];
  const stop = host.subscribe(() => {
    if (host.progress && phases.at(-1) !== host.progress.phase) {
      expect(host.busy).toBe(true); expect(host.progress.fileName).toBe("Progress.msheet"); phases.push(host.progress.phase);
    }
  });
  try {
    expect(await host.import({name: "Progress.msheet", size: stored.document.length, lastModified: 100, arrayBuffer: async () => {
      expect(host.busy).toBe(true); expect(host.progress).toEqual({fileName: "Progress.msheet", phase: "reading", stage: "reading"});
      return stored.document.buffer;
    }} as File)).toEqual([]);
    expect(phases).toEqual(["reading", "decodeNative", "decodeAuthored", "reconstructResults", "formulaCalculation", "reconstructResults", "encodeNative", "serializeNative", "gzipNative", "saving"]);
    expect(host.busy).toBe(false); expect(host.progress).toBeNull(); expect(host.entry.id).not.toBe(old); expect(await host.list()).toHaveLength(2);
  } finally {stop();}
});

it("checks Cancel again after a suspended preparation checkpoint and never adopts its result", async () => {
  let release!: () => void;
  const {host, repository} = await fixture(undefined, {yieldControl: async () => {
    if (host.progress?.phase === "decodeAuthored") await new Promise<void>(resolve => {release = resolve;});
  }});
  const session = host.session, before = session.snapshot(), entry = host.entry, stored = await repository.get(entry.id), entries = await host.list();
  const pending = host.import({name: "Suspended.msheet", size: stored.document.length, lastModified: 100, arrayBuffer: async () => stored.document.buffer} as File);
  await vi.waitFor(() => expect(release).toBeTypeOf("function"));
  expect(host.busy).toBe(true); host.cancelOpen(); release();
  expect(await pending).toBeNull(); expect(host.busy).toBe(false); expect(host.progress).toBeNull();
  expect(host.session).toBe(session); expect(session.snapshot()).toBe(before); expect(host.entry).toBe(entry);
  expect(await host.list()).toEqual(entries); expect(await host.list()).toHaveLength(1); expect(await repository.get(entry.id)).toEqual(stored);
});

it("Open cancels a pending file read before switching to the selected library workbook", async () => {
  const {host, repository} = await fixture(), first = host.entry.id;
  await paste(host, "First"); await host.create(); const second = host.entry.id;
  const stored = await repository.get(second), entries = await host.list();
  let release!: (bytes: ArrayBuffer) => void;
  const pending = host.import({name: "Delayed.msheet", size: stored.document.length, lastModified: 100,
    arrayBuffer: () => new Promise<ArrayBuffer>(resolve => {release = resolve;})} as File);
  await vi.waitFor(() => expect(release).toBeTypeOf("function"));
  expect(host.busy).toBe(true); await host.open(first);
  expect(await pending).toBeNull(); expect(host.busy).toBe(false); expect(host.progress).toBeNull(); expect(host.entry.id).toBe(first);
  expect(host.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("First");
  expect(await host.list()).toEqual(entries); expect(await host.list()).toHaveLength(2); expect(await repository.active()).toBe(first);
  release(new Uint8Array(stored.document).buffer);
});

it.each(["msheet", "xlsx"] as const)("classifies every %s open phase into a coarse stage published with the progress", async format => {
  const {host, repository} = await fixture();
  await paste(host, "7\t=A1*2\nx\t=SUM(A1:B1)"); await host.flush();
  const document = host.session.snapshot().workbook.document();
  const bytes = format === "xlsx" ? (await (await createWorkbookFileFormats({})("xlsx")).export(document)).bytes : (await repository.get(host.entry.id)).document;
  const seen: {phase: string; stage: string}[] = [];
  const stop = host.subscribe(() => {
    const progress = host.progress;
    if (progress && seen.at(-1)?.phase !== progress.phase) seen.push({phase: progress.phase, stage: progress.stage});
  });
  try {
    await host.import({name: `Phases.${format}`, size: bytes.length, lastModified: 100, arrayBuffer: async () => new Uint8Array(bytes).buffer} as File);
  } finally {stop();}
  expect(seen.length).toBeGreaterThan(5);
  if (format === "xlsx") {
    expect(WORKBOOK_OPEN_PHASE_STAGES).toHaveProperty("attributeFilterVisibility", "preparing");
    expect(seen.filter(item => item.phase === "attributeFilterVisibility"))
      .toEqual([{phase: "attributeFilterVisibility", stage: "preparing"}]);
  }
  for (const {phase, stage} of seen) {
    expect(Object.keys(WORKBOOK_OPEN_PHASE_STAGES)).toContain(phase);
    expect(stage).toBe(WORKBOOK_OPEN_PHASE_STAGES[phase]);
  }
  expect([...new Set(seen.map(item => item.stage))]).toEqual(["reading", "preparing", "calculating", "saving"]);
});

it("retries a transiently failing removal of the staged record after Cancel, leaving one entry", async () => {
  const {host, repository, errors} = await fixture(), session = host.session, entry = host.entry, entries = await host.list();
  const stored = await repository.get(entry.id);
  const create = repository.create.bind(repository);
  vi.spyOn(repository, "create").mockImplementationOnce(async (...args) => {const record = await create(...args); host.cancelOpen(); return record;});
  const remove = repository.remove.bind(repository);
  vi.spyOn(repository, "remove").mockRejectedValueOnce(new Error("transient")).mockImplementation(remove);
  expect(await host.import({name: "Cancel.msheet", size: stored.document.length, lastModified: 100, arrayBuffer: async () => stored.document.buffer} as File)).toBeNull();
  expect(errors).toHaveBeenCalledTimes(1);
  expect(host.busy).toBe(false); expect(host.session).toBe(session); expect(host.entry).toBe(entry);
  expect(await host.list()).toEqual(entries); expect(await host.list()).toHaveLength(1);
});

it("reports a Cancel whose staged record cannot be removed, naming the entry, and unlocks", async () => {
  const {host, repository} = await fixture(), session = host.session, entry = host.entry;
  const stored = await repository.get(entry.id);
  const create = repository.create.bind(repository);
  vi.spyOn(repository, "create").mockImplementationOnce(async (...args) => {const record = await create(...args); host.cancelOpen(); return record;});
  const remove = repository.remove.bind(repository);
  vi.spyOn(repository, "remove").mockRejectedValue(new Error("storage unavailable"));
  const failure = await host.import({name: "Cancel.msheet", size: stored.document.length, lastModified: 100, arrayBuffer: async () => stored.document.buffer} as File).catch(error => error);
  expect(failure).toBeInstanceOf(WorkbookOpenCleanupError);
  const entries = await host.list();
  expect(entries).toHaveLength(2);
  expect(entries.map(item => item.id)).toContain((failure as WorkbookOpenCleanupError).entryId);
  expect((failure as WorkbookOpenCleanupError).entryId).not.toBe(entry.id);
  expect(host.busy).toBe(false); expect(host.progress).toBeNull(); expect(host.session).toBe(session); expect(host.entry).toBe(entry);
  // The entry stays removable once storage recovers.
  vi.mocked(repository.remove).mockImplementation(remove);
  await host.remove((failure as WorkbookOpenCleanupError).entryId);
  expect(await host.list()).toHaveLength(1);
});


it("writes the import fingerprint once, preserving it through autosave and rename, but not copies", async () => {
  const {host, repository} = await fixture();
  expect(host.entry.source).toBeNull();
  const bytes = (await repository.get(host.entry.id)).document;
  await host.import({name: "Plan.msheet", size: 123, lastModified: 1234, arrayBuffer: async () => new Uint8Array(bytes).buffer} as File);
  const importedId = host.entry.id;
  expect(host.entry.source).toEqual({name: "Plan.msheet", size: 123, lastModified: 1234});
  await paste(host, "Autosaved"); await host.flush(); await host.rename(importedId, "Renamed");
  expect(host.entry.source).toEqual({name: "Plan.msheet", size: 123, lastModified: 1234});
  expect((await repository.get(importedId)).entry.source).toEqual(host.entry.source);
  await host.saveAsNew(); expect(host.entry.source).toBeNull();
  expect((await repository.get(host.entry.id)).entry.source).toBeNull();
  expect((await repository.get(importedId)).entry.source).toEqual({name: "Plan.msheet", size: 123, lastModified: 1234});
  await host.duplicate(importedId, "Duplicate"); expect(host.entry.source).toBeNull();
  await host.saveAsNew(); expect(host.entry.source).toBeNull();
  expect(await host.list()).toHaveLength(5);
});

it.each([{size: undefined, lastModified: 1234}, {size: 123, lastModified: undefined}, {size: Number.NaN, lastModified: 1234},
  {size: 123, lastModified: Number.POSITIVE_INFINITY}, {size: "123", lastModified: 1234}, {name: undefined, size: 123, lastModified: 1234}])(
  "stores a null source for an opened file without a usable fingerprint %j and still lists", async fingerprint => {
  const {host, repository} = await fixture();
  const bytes = (await repository.get(host.entry.id)).document;
  await host.import({name: "Plan.msheet", ...fingerprint, arrayBuffer: async () => new Uint8Array(bytes).buffer} as unknown as File);
  const importedId = host.entry.id;
  expect(host.entry.source).toBeNull();
  const entries = await host.list();
  expect(entries).toHaveLength(2);
  expect(entries.find(entry => entry.id === importedId)?.source).toBeNull();
  expect((await repository.get(importedId)).entry.source).toBeNull();
});

it("reads absent source as null in list and get without rewriting metadata", async () => {
  const factory = new IDBFactory(), repository = new IndexedDbWorkbookLibrary(factory);
  const {entry} = await repository.create(new Uint8Array([1]));
  const {source: _source, ...legacy} = entry;
  await storedLibraryContents(factory, legacy);
  expect(await repository.list()).toEqual([{...legacy, source: null}]);
  expect((await repository.get(entry.id)).entry.source).toBeNull();
  expect((await storedLibraryContents(factory)).metadata).toEqual([legacy]);
});

it.each([undefined, {}, {name: "Plan.msheet", size: -1, lastModified: 1}, {name: "Plan.msheet", size: 1, lastModified: "1"},
  {name: 7, size: 1, lastModified: 1}])("rejects malformed source metadata %j without changing storage", async source => {
  const factory = new IDBFactory(), repository = new IndexedDbWorkbookLibrary(factory);
  const {entry} = await repository.create(new Uint8Array([1]));
  const metadata = {...entry, source};
  await storedLibraryContents(factory, metadata);
  await expect(repository.list()).rejects.toThrow("Invalid workbook library metadata.");
  await expect(repository.get(entry.id)).rejects.toThrow("Invalid workbook library metadata.");
  expect((await storedLibraryContents(factory)).metadata).toEqual([{...entry, source}]);
});

it("records the stored document's byte length on create and on each save, ignoring the original file's size", async () => {
  const factory = new IDBFactory(), repository = new IndexedDbWorkbookLibrary(factory);
  const source = {name: "Plan.xlsx", size: 9000, lastModified: 1} as File;
  const {entry} = await repository.create(new Uint8Array([1, 2, 3]), null, "Plan.xlsx", source);
  expect(entry.size).toBe(3);
  expect(entry.source).toEqual({name: "Plan.xlsx", size: 9000, lastModified: 1});
  expect(await repository.list()).toEqual([entry]);
  const saved = await repository.save(entry.id, 1, new Uint8Array([4, 5, 6, 7, 8]));
  expect(saved.size).toBe(5);
  expect((await repository.get(entry.id)).entry.size).toBe(5);
  expect((await repository.list()).map(listed => listed.size)).toEqual([5]);
  expect((await storedLibraryContents(factory)).metadata).toEqual([saved]);
});

it("records the size of autosaved, renamed and duplicated workbooks from their stored bytes", async () => {
  const {host, repository} = await fixture(), first = host.entry.id;
  await paste(host, "Size me"); await host.flush();
  expect(host.entry.size).toBe((await repository.get(first)).document.byteLength);
  await host.duplicate(first, "Copy");
  const copy = await repository.get(host.entry.id);
  expect(copy.entry.size).toBe(copy.document.byteLength);
  expect(copy.entry.size).toBeGreaterThan(0);
});

it("records the byte length of a document viewing part of a larger buffer", async () => {
  const factory = new IDBFactory(), repository = new IndexedDbWorkbookLibrary(factory);
  const {entry} = await repository.create(new Uint8Array(new Uint8Array([9, 1, 2, 3, 4, 9]).buffer, 1, 4));
  expect(entry.size).toBe(4);
  expect((await repository.list()).map(listed => listed.size)).toEqual([4]);
  expect(Array.from((await repository.get(entry.id)).document)).toEqual([1, 2, 3, 4]);
});

it("reads absent size as null in list and get without rewriting metadata", async () => {
  const factory = new IDBFactory(), repository = new IndexedDbWorkbookLibrary(factory);
  const {entry} = await repository.create(new Uint8Array([1]));
  const {size: _size, ...legacy} = entry;
  await storedLibraryContents(factory, legacy);
  expect(await repository.list()).toEqual([{...legacy, size: null}]);
  expect((await repository.get(entry.id)).entry.size).toBeNull();
  expect((await storedLibraryContents(factory)).metadata).toEqual([legacy]);
});

it.each([null, undefined, -1, 1.5, "12", Number.NaN, Number.POSITIVE_INFINITY])("rejects malformed size metadata %j without changing storage", async size => {
  const factory = new IDBFactory(), repository = new IndexedDbWorkbookLibrary(factory);
  const {entry} = await repository.create(new Uint8Array([1]));
  const metadata = {...entry, size};
  await storedLibraryContents(factory, metadata);
  await expect(repository.list()).rejects.toThrow("Invalid workbook library metadata.");
  await expect(repository.get(entry.id)).rejects.toThrow("Invalid workbook library metadata.");
  expect((await storedLibraryContents(factory)).metadata).toEqual([{...entry, size}]);
});

it.each([true, false])("replaces a file after adopting it (old is current: %s), removing its local preferences", async isCurrent => {
  const storage = new Map<string, string>();
  const {host, repository} = await fixture(undefined, {positionStorage: {
    getItem: (key: string) => storage.get(key) ?? null, setItem: (key: string, value: string) => {storage.set(key, value);},
    removeItem: (key: string) => {storage.delete(key);},
  }});
  const blank = host.entry.id;
  await paste(host, "Incoming file");
  const incoming = (await adapter.export(host.session.snapshot().workbook.document())).bytes;
  await host.flush();
  const file = new File([new Uint8Array(incoming)], "Plan.msheet", {lastModified: 1234});
  await host.import(file); const old = host.entry.id;
  await paste(host, "Old saved copy"); await host.flush(); const oldVersion = host.entry.version;
  host.session.goTo("B3"); host.flushPosition();
  expect(storage.has(`msheet-working-position:${old}`)).toBe(true);
  if (!isCurrent) await host.open(blank);
  const busyStates: boolean[] = [], stop = host.subscribe(() => {busyStates.push(host.busy);});
  const result = await host.importReplacing(file, old, oldVersion); stop();
  expect(result).toEqual({diagnostics: [], removalError: null});
  const entries = await host.list(); expect(entries).toHaveLength(2);
  expect(entries.filter(entry => entry.fileName === "Plan.msheet")).toEqual([host.entry]);
  expect(host.entry.id).not.toBe(old); expect(await repository.active()).toBe(host.entry.id);
  expect(storage.has(`msheet-working-position:${old}`)).toBe(false);
  expect(host.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.value).toBe("Incoming file");
  await host.reloadSaved();
  expect(host.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.value).toBe("Incoming file");
  expect(await host.list()).toHaveLength(2);
  expect(busyStates.length).toBeGreaterThan(2);
  expect(busyStates.filter((state, index) => state !== busyStates[index - 1])).toEqual([true, false]);
});

it("keeps the newly opened copy and reports a replacement version conflict", async () => {
  const {host, repository, errors} = await fixture();
  const bytes = (await repository.get(host.entry.id)).document;
  await host.import(new File([new Uint8Array(bytes)], "Plan.msheet", {lastModified: 1234})); const old = host.entry;
  const result = await host.importReplacing({name: "Plan.msheet", size: bytes.length, lastModified: 1234,
    arrayBuffer: async () => {
      await repository.save(old.id, old.version, bytes, "Other tab");
      return new Uint8Array(bytes).buffer;
    }} as File, old.id, old.version);
  expect(result?.diagnostics).toEqual([]); expect(result?.removalError).toBeInstanceOf(WorkbookLibraryConflict);
  expect(errors.mock.calls.map(call => call[0])).toEqual([result?.removalError]);
  const entries = await host.list(); expect(entries).toHaveLength(3);
  expect(entries.filter(entry => entry.fileName === "Plan.msheet")).toHaveLength(2);
  expect(host.entry.id).not.toBe(old.id); expect(await repository.active()).toBe(host.entry.id);
  expect((await repository.get(old.id)).entry).toMatchObject({version: 2, name: "Other tab"});
});

it.each(["reading", "staged", "invalid"])("leaves the replaced entry untouched on %s cancellation or failure", async stage => {
  const {host, repository} = await fixture();
  const bytes = (await repository.get(host.entry.id)).document;
  await host.import(new File([new Uint8Array(bytes)], "Plan.msheet", {lastModified: 1234}));
  const old = await repository.get(host.entry.id), before = await host.list(), session = host.session;
  const stop = host.subscribe(() => {if (stage === "reading" && host.progress?.stage === "reading") host.cancelOpen();});
  if (stage === "staged") {
    const create = repository.create.bind(repository);
    vi.spyOn(repository, "create").mockImplementationOnce(async (...args) => {const record = await create(...args); host.cancelOpen(); return record;});
  }
  try {
    const result = host.importReplacing(new File([stage === "invalid" ? new Uint8Array([1]) : new Uint8Array(bytes)], "Plan.msheet", {lastModified: 1234}), old.entry.id, old.entry.version);
    if (stage === "invalid") await expect(result).rejects.toThrow(); else expect(await result).toBeNull();
    expect(await host.list()).toEqual(before); expect(await host.list()).toHaveLength(2);
    expect(await repository.get(old.entry.id)).toEqual(old); expect(host.session).toBe(session);
    expect(await repository.active()).toBe(old.entry.id); expect(host.busy).toBe(false);
  } finally {stop();}
});

it("retains the old entry, active pointer and position when replacement activation fails, cleaning staged storage", async () => {
  const storage = new Map<string, string>();
  const factory = new IDBFactory(), repository = new IndexedDbWorkbookLibrary(factory);
  const {host} = await fixture(repository, {positionStorage: {
    getItem: (key: string) => storage.get(key) ?? null, setItem: (key: string, value: string) => {storage.set(key, value);},
    removeItem: (key: string) => {storage.delete(key);},
  }});
  const old = host.entry, session = host.session, bytes = (await repository.get(old.id)).document;
  const preferences = new Map([[`msheet-split-pane-preferences:${old.id}`, "saved preference"]]);
  vi.stubGlobal("localStorage", {
    getItem: (key: string) => preferences.get(key) ?? null, removeItem: (key: string) => {preferences.delete(key);},
  });
  host.session.goTo("D7"); host.flushPosition();
  const position = storage.get(`msheet-working-position:${old.id}`), before = await storedLibraryContents(factory);
  vi.spyOn(repository, "setActive").mockRejectedValueOnce(Error("Replacement activation failed"));
  await expect(host.importReplacing(new File([new Uint8Array(bytes)], "Plan.msheet"), old.id, old.version)).rejects.toThrow("Replacement activation failed");
  expect(host.entry).toBe(old); expect(host.session).toBe(session);
  expect(host.session.snapshot().selection.activeCell).toEqual({row: 6, col: 3});
  expect(await host.list()).toEqual([old]); expect(await repository.active()).toBe(old.id);
  expect(storage.get(`msheet-working-position:${old.id}`)).toBe(position);
  expect(preferences.get(`msheet-split-pane-preferences:${old.id}`)).toBe("saved preference");
  expect(await storedLibraryContents(factory)).toEqual(before);
  expect(before.metadata).toHaveLength(1); expect(before.documents).toHaveLength(1); expect(before.preferences).toHaveLength(1);
  expect(host.busy).toBe(false); expect(host.progress).toBeNull();
});

it("never downloads or copies another tab's version of the current workbook", async () => {
  const {host: first, repository} = await fixture(), id = first.entry.id;
  await paste(first, "Alpha"); await first.flush();
  const {host: second} = await fixture(repository);
  await paste(second, "Beta"); await second.flush(); expect(second.state).toBe("saved");
  expect(literalInput(await saved(repository, id))).toBe("Beta");
  // The first tab is idle (nothing to save) but shows Alpha: its native download is what it shows.
  expect(first.state).toBe("saved");
  expect(literalInput((await adapter.import(await first.bytes(id))).document)).toBe("Alpha");
  const entries = await repository.list();
  await expect(first.duplicate(id, "Alpha (copy)")).rejects.toBeInstanceOf(WorkbookLibraryConflict);
  expect(await repository.list()).toEqual(entries); expect(first.entry.id).toBe(id); expect(await repository.active()).toBe(id);
  expect(first.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("Alpha");
  // The tab that saved last still downloads and copies the stored version.
  expect(literalInput((await adapter.import(await second.bytes(id))).document)).toBe("Beta");
  await second.duplicate(id, "Beta (copy)");
  expect(literalInput(await saved(repository, second.entry.id))).toBe("Beta");
});

it("removes the copy and keeps the original current when Make a copy cannot switch to it", async () => {
  const {host, repository, errors} = await fixture(), original = host.entry, session = host.session;
  await paste(host, "Kept"); await host.flush();
  const entries = await repository.list();
  vi.spyOn(repository, "setActive").mockRejectedValueOnce(Error("Activation failed"));
  await expect(host.duplicate(original.id, "Kept (copy)")).rejects.toThrow("Activation failed");
  expect(host.entry.id).toBe(original.id); expect(host.session).toBe(session); expect(await repository.active()).toBe(original.id);
  expect(await repository.list()).toEqual(entries); expect(errors).not.toHaveBeenCalled();
});

it("reports a copy it could not remove after a failed switch, and retries the removal once", async () => {
  const {host, repository, errors} = await fixture(), original = host.entry;
  vi.spyOn(repository, "setActive").mockRejectedValueOnce(Error("Activation failed"));
  const remove = vi.spyOn(repository, "remove").mockRejectedValueOnce(Error("Remove failed 1")).mockRejectedValueOnce(Error("Remove failed 2"));
  await expect(host.duplicate(original.id, "Copy")).rejects.toThrow("Activation failed");
  expect(remove).toHaveBeenCalledTimes(2);
  expect(errors.mock.calls.map(([error]) => (error as Error).message)).toEqual(["Remove failed 1", "Remove failed 2"]);
  expect(host.entry.id).toBe(original.id); expect(await repository.active()).toBe(original.id);
  remove.mockRestore();
  // A transient failure is retried once and leaves no copy behind.
  errors.mockClear(); const entries = (await repository.list()).filter(entry => entry.id === original.id);
  for (const entry of (await repository.list()).filter(entry => entry.id !== original.id)) await repository.remove(entry.id, entry.version);
  vi.spyOn(repository, "setActive").mockRejectedValueOnce(Error("Activation failed"));
  vi.spyOn(repository, "remove").mockRejectedValueOnce(Error("Remove failed once"));
  await expect(host.duplicate(original.id, "Copy")).rejects.toThrow("Activation failed");
  expect(await repository.list()).toEqual(entries);
  expect(errors.mock.calls.map(([error]) => (error as Error).message)).toEqual(["Remove failed once"]);
});

it("commits zoom immediately while unrelated row measurement is held and reopens the saved zoom", async () => {
  const {host, repository} = await fixture();
  await paste(host, "Edited"); await host.flush();
  const id = host.entry.id, session = host.session;
  let release!: () => void;
  const held = new Promise<{updates: []; automaticRows: []}>(resolve => {release = () => resolve({updates: [], automaticRows: []});});
  session.attachRowHeightResolver(() => held);
  const refresh = session.refreshRowHeights();
  const zoom = session.execute({kind: "sheet.setZoom", sheetId: "sheet-1", zoom: 80});
  try {
    await vi.waitFor(() => expect(session.snapshot().workbook.sheet("sheet-1").zoom).toBe(80));
    expect((await zoom).status).toBe("committed");
    expect(session.snapshot().pendingCommandCount).toBe(0);
    await host.flush(); expect(host.state).toBe("saved");
    await host.create(); await host.open(id);
    expect(host.session.snapshot().workbook.sheet("sheet-1").zoom).toBe(80);
    expect((await saved(repository, id)).sheets["sheet-1"].zoom).toBe(80);
    expect(host.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("Edited");
    expect(await host.list()).toHaveLength(2);
  } finally {release(); await refresh.result; await zoom;}
});

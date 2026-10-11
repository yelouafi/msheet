import {IDBFactory} from "fake-indexeddb";
import {storedDocument} from "./indexeddb-test-storage";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {RuntimeMsheetFormatAdapter, type RuntimeWorkbookDocument} from "@msheet/msheet-format/runtime";
import {IndexedDbWorkbookLibrary, WorkbookLibraryConflict} from "../workbook-library";
import {openWorkbookLibraryHost, WorkbookLibrarySaveError, type WorkbookLibraryHost} from "../workbook-library-host";

const hosts: WorkbookLibraryHost[] = [];
afterEach(async () => {for (const host of hosts.splice(0)) {host.dispose(); await host.flush();} vi.restoreAllMocks();});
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
  await host.import({name: "Plan.msheet", size: bytes.length, arrayBuffer: async () => bytes.buffer} as File);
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
  const bytes = (await repository.get(host.entry.id)).document;
  let release!: () => void;
  const file = {name: "Delayed.msheet", size: bytes.length, arrayBuffer: () => new Promise<ArrayBuffer>(resolve => {release = () => resolve(new Uint8Array(bytes).buffer);})} as File;
  const pending = host.import(file); expect(host.busy).toBe(false);
  await host.create(); const id = host.entry.id; await paste(host, "New workbook edit");
  release(); expect(await pending).toBeNull(); expect(host.entry.id).toBe(id); expect(await host.list()).toHaveLength(2);
  const changed = host.import(file); await paste(host, "Another edit"); release();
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
  const {host} = await fixture(), first = host.entry.id; await host.create();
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

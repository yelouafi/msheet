import {afterEach, expect, it, vi} from "vitest";
import {IDBFactory} from "fake-indexeddb";
import {numberBackend} from "@msheet/core/numeric";
import {createWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {readNativeTestFile} from "../../../../../packages/msheet-format/src/__tests__/helpers/native-test-file";
import {createWorkbookSessionPersistence} from "../workbook-session-persistence";
import {IndexedDbWorkbookLibrary} from "../workbook-library";
import {openWorkbookLibraryHost, type WorkbookLibraryHost} from "../workbook-library-host";

const hosts: WorkbookLibraryHost[] = [];
afterEach(async () => {for (const host of hosts.splice(0)) {host.dispose(); await host.flush();} vi.restoreAllMocks();});
const onError = (error: unknown) => {throw error;};
const at = {row: 0, col: 0};
const file = (bytes: Uint8Array) => ({name: "Prepared.msheet", size: bytes.length, lastModified: 1234, arrayBuffer: async () => new Uint8Array(bytes).buffer}) as File;
async function probe() {
  let evaluations = 0;
  const definition = {id: "probe", canonicalName: "PROBE", category: "test", impl: () => {evaluations++; return {kind: "number" as const, value: 7};}};
  const runtime = {rows: 10, cols: 5, formulaFunctionPacks: [{functions: [definition]}]};
  const source = createWorkbookRuntime(runtime, onError);
  await source.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{...at, input: "=PROBE()"}, {row: 0, col: 1, input: "=A1+1"}]});
  const {bytes} = await new RuntimeMsheetFormatAdapter(runtime).export(source.snapshot().document()); source.dispose(); evaluations = 0;
  return {runtime, bytes, definition, count: () => evaluations};
}
async function host(repository: IndexedDbWorkbookLibrary, runtime = {}, extra = {}) {
  const opened = await openWorkbookLibraryHost(repository, {runtime, onError, ...extra}); hosts.push(opened); return opened;
}

it("prepares persisted startup once, retaining bytes without a startup save", async () => {
  const p = await probe(), repository = new IndexedDbWorkbookLibrary(new IDBFactory());
  const record = await repository.create(p.bytes); await repository.setActive(record.entry.id);
  const before = await repository.get(record.entry.id), opened = await host(repository, p.runtime);
  expect(p.count()).toBe(1);
  expect(opened.entry.id).toBe(record.entry.id);
  expect(opened.session.snapshot().workbook.cell("sheet-1", at)?.value).toEqual({kind: "number", value: 7});
  expect(opened.session.snapshot().history.undoDepth).toBe(0);
  await opened.flush();
  expect(await repository.get(record.entry.id)).toEqual(before);
  expect(opened.state).toBe("saved");
  expect(p.count()).toBe(1);
});

it("prepares file import once and stores the same canonical result before adoption", async () => {
  const p = await probe(), repository = new IndexedDbWorkbookLibrary(new IDBFactory()), opened = await host(repository, p.runtime);
  const previous = opened.entry.id;
  expect(await opened.import(file(p.bytes))).toEqual([]);
  expect(p.count()).toBe(1);
  expect(opened.entry.id).not.toBe(previous);
  expect(opened.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.value).toEqual({kind: "number", value: 8});
  expect(opened.session.snapshot().history.undoDepth).toBe(0);
  const stored = await repository.get(opened.entry.id);
  expect(await readNativeTestFile(stored.document)).toBe(await readNativeTestFile(p.bytes));
  await opened.flush();
  expect((await repository.get(opened.entry.id)).entry.version).toBe(1);
  expect(await repository.list()).toHaveLength(2);
  expect(p.count()).toBe(1);
});

it("captures library policy before repository I/O for startup and later native imports", async () => {
  const p = await probe(), repository = new IndexedDbWorkbookLibrary(new IDBFactory());
  const record = await repository.create(p.bytes); await repository.setActive(record.entry.id);
  const original = repository.list.bind(repository);
  let release!: () => void;
  vi.spyOn(repository, "list").mockImplementationOnce(async () => {await new Promise<void>(resolve => {release = resolve;}); return original();});
  const opening = host(repository, p.runtime);
  p.definition.impl = () => ({kind: "number", value: 99});
  release();
  const opened = await opening;
  expect(opened.session.snapshot().workbook.cell("sheet-1", at)?.value).toEqual({kind: "number", value: 7});
  expect(await opened.import(file(p.bytes))).toEqual([]);
  expect(opened.session.snapshot().workbook.cell("sheet-1", at)?.value).toEqual({kind: "number", value: 7});
  expect(p.count()).toBe(2);
});

it("binds prepared opening and future autosave to the policy captured before I/O", async () => {
  const p = await probe();
  const numericBackend = {...numberBackend, add: (a: Parameters<typeof numberBackend.add>[0], b: Parameters<typeof numberBackend.add>[1]) => numberBackend.fromNumber(a.value + b.value + 10)};
  const options = {runtime: {...p.runtime, numericBackend, calculationLimits: {maxCellReads: 100}}, onError};
  const factory = createWorkbookSessionPersistence(options);
  const preparing = factory.prepareNativeImport(p.bytes);
  p.definition.impl = () => ({kind: "number", value: 99});
  numericBackend.add = numberBackend.add;
  options.runtime.calculationLimits.maxCellReads = 0;
  const prepared = await preparing;
  const backend = {load: vi.fn(async () => {throw Error("Prepared import reloaded its bytes");}), save: vi.fn(async (_bytes: Uint8Array) => {})};
  const owner = prepared.open(backend, () => {});
  try {
    expect(backend.load).not.toHaveBeenCalled();
    expect(owner.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.value).toEqual({kind: "number", value: 18});
    expect(() => prepared.open(backend, () => {})).toThrow("already been opened");
    expect((await owner.session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "=PROBE()+2"}]})).status).toBe("committed");
    await owner.flush();
    expect(owner.state).toBe("saved");
    expect(owner.session.snapshot().workbook.cell("sheet-1", {row: 1, col: 0})?.value).toEqual({kind: "number", value: 19});
    expect(backend.save).toHaveBeenCalledOnce();
    const saved = await new RuntimeMsheetFormatAdapter({...factory.runtime, resultAgreement: "strict"}).import(backend.save.mock.calls[0][0]);
    expect(saved.document.results.cells["sheet-1"]).toContainEqual({row: 1, col: 0, data: {value: {kind: "number", value: 19}}});
  } finally {owner.dispose(); await owner.flush();}
});

it("keeps the current workbook and library when storing the canonical import fails", async () => {
  const p = await probe(), repository = new IndexedDbWorkbookLibrary(new IDBFactory()), opened = await host(repository, p.runtime);
  const before = opened.session.snapshot(), id = opened.entry.id;
  vi.spyOn(repository, "create").mockRejectedValueOnce(Error("Quota exceeded"));
  await expect(opened.import(file(p.bytes))).rejects.toThrow("Quota exceeded");
  expect(opened.session.snapshot()).toBe(before);
  expect(opened.entry.id).toBe(id);
  expect(await repository.active()).toBe(id);
  expect(await repository.list()).toHaveLength(1);
});

it("leaves the current workbook untouched when canonical serialization fails", async () => {
  const p = await probe(), repository = new IndexedDbWorkbookLibrary(new IDBFactory()), opened = await host(repository, p.runtime);
  const before = opened.session.snapshot(), id = opened.entry.id;
  vi.spyOn(RuntimeMsheetFormatAdapter.prototype, "exportPrepared").mockRejectedValueOnce(Error("Canonical encoding failed"));
  await expect(opened.import(file(p.bytes))).rejects.toThrow("Canonical encoding failed");
  expect(opened.session.snapshot()).toBe(before);
  expect(await repository.active()).toBe(id);
  expect(await repository.list()).toHaveLength(1);
});

it("disposes a failed candidate and removes its staged entry when activation fails", async () => {
  const p = await probe(), repository = new IndexedDbWorkbookLibrary(new IDBFactory());
  const disposals: ReturnType<typeof vi.fn>[] = [];
  const opened = await host(repository, p.runtime, {createPivotExecutor: () => {
    const dispose = vi.fn(); disposals.push(dispose); return {execute: vi.fn(), dispose};
  }});
  const before = opened.session.snapshot(), id = opened.entry.id;
  vi.spyOn(repository, "setActive").mockRejectedValueOnce(Error("Active storage failed"));
  await expect(opened.import(file(p.bytes))).rejects.toThrow("Active storage failed");
  expect(opened.session.snapshot()).toBe(before);
  expect(await repository.active()).toBe(id);
  expect(await repository.list()).toHaveLength(1);
  expect(disposals).toHaveLength(2);
  expect(disposals[0]).not.toHaveBeenCalled();
  expect(disposals[1]).toHaveBeenCalledOnce();
});

it("disposes an acquired executor if constructing the candidate's scheduler fails", async () => {
  const p = await probe(), repository = new IndexedDbWorkbookLibrary(new IDBFactory());
  const disposals: ReturnType<typeof vi.fn>[] = [];
  const createPreparationScheduler = vi.fn(() => () => Promise.resolve());
  const opened = await host(repository, p.runtime, {createPreparationScheduler, createPivotExecutor: () => {
    const dispose = vi.fn(); disposals.push(dispose); return {execute: vi.fn(), dispose};
  }});
  const before = opened.session.snapshot(), id = opened.entry.id;
  createPreparationScheduler.mockImplementationOnce(() => {throw Error("Scheduler creation failed");});
  await expect(opened.import(file(p.bytes))).rejects.toThrow("Scheduler creation failed");
  expect(opened.session.snapshot()).toBe(before);
  expect(await repository.active()).toBe(id);
  expect(await repository.list()).toHaveLength(1);
  expect(disposals).toHaveLength(2);
  expect(disposals[0]).not.toHaveBeenCalled();
  expect(disposals[1]).toHaveBeenCalledOnce();
});

it("keeps edits made while repository creation is pending and removes the abandoned entry", async () => {
  const p = await probe(), repository = new IndexedDbWorkbookLibrary(new IDBFactory()), opened = await host(repository, p.runtime);
  const id = opened.entry.id, original = repository.create.bind(repository);
  let release!: () => void;
  vi.spyOn(repository, "create").mockImplementationOnce(async (...args) => {await new Promise<void>(resolve => {release = resolve;}); return original(...args);});
  const opening = opened.import(file(p.bytes));
  await vi.waitFor(() => expect(release).toBeTypeOf("function"));
  expect((await opened.session.pasteText("Keep edit")).status).toBe("committed");
  const before = opened.session.snapshot(); release();
  await expect(opening).rejects.toMatchObject({code: "workbook-changed"});
  expect(opened.session.snapshot()).toBe(before);
  expect(opened.entry.id).toBe(id);
  expect(await repository.active()).toBe(id);
  expect(await repository.list()).toHaveLength(1);
});

it("restores active selection and disposes the candidate if an edit arrives during activation", async () => {
  const p = await probe(), repository = new IndexedDbWorkbookLibrary(new IDBFactory());
  const executors: {execute: ReturnType<typeof vi.fn>; dispose: ReturnType<typeof vi.fn>}[] = [];
  const opened = await host(repository, p.runtime, {createPivotExecutor: () => {
    const executor = {execute: vi.fn(), dispose: vi.fn()}; executors.push(executor); return executor;
  }});
  const id = opened.entry.id, original = repository.setActive.bind(repository);
  let release!: () => void;
  vi.spyOn(repository, "setActive").mockImplementationOnce(async target => {await original(target); await new Promise<void>(resolve => {release = resolve;});});
  const opening = opened.import(file(p.bytes));
  await vi.waitFor(() => expect(release).toBeTypeOf("function"));
  expect((await opened.session.pasteText("Keep active edit")).status).toBe("committed");
  const before = opened.session.snapshot(); release();
  await expect(opening).rejects.toMatchObject({code: "workbook-changed"});
  expect(opened.session.snapshot()).toBe(before);
  expect(await repository.active()).toBe(id);
  expect(await repository.list()).toHaveLength(1);
  expect(executors).toHaveLength(2);
  expect(executors[0].dispose).not.toHaveBeenCalled();
  expect(executors[1].dispose).toHaveBeenCalledOnce();
});

it("discards a prepared candidate on disposal while activation is pending", async () => {
  const p = await probe(), repository = new IndexedDbWorkbookLibrary(new IDBFactory()), opened = await host(repository, p.runtime);
  const id = opened.entry.id, original = repository.setActive.bind(repository);
  let release!: () => void;
  vi.spyOn(repository, "setActive").mockImplementationOnce(async target => {await original(target); await new Promise<void>(resolve => {release = resolve;});});
  const opening = opened.import(file(p.bytes));
  await vi.waitFor(() => expect(release).toBeTypeOf("function"));
  opened.dispose(); release();
  expect(await opening).toBeNull();
  expect(await repository.active()).toBe(id);
  expect(await repository.list()).toHaveLength(1);
});

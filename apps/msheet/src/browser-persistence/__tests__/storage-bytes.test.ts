import {IDBFactory} from "fake-indexeddb";
import {expect, it} from "vitest";
import {IndexedDbWorkbookLibrary, createLibraryPersistenceBackend} from "../workbook-library";
import {openWorkbookLibraryHost} from "../workbook-library-host";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {storedDocument, storedLibraryContents} from "./indexeddb-test-storage";

it("stores tight Uint8Array copies and round-trips non-UTF-8 bytes through the library backend", async () => {
  const factory = new IDBFactory(), repository = new IndexedDbWorkbookLibrary(factory);
  const bytes = new Uint8Array([99, 0x1f, 0x8b, 0xff, 0x00, 88]).subarray(1, 5);
  const record = await repository.create(bytes);
  const created = await storedDocument(factory, record.entry.id);
  expect(created).toEqual(new Uint8Array([0x1f, 0x8b, 0xff, 0x00]));
  expect((created as Uint8Array).buffer.byteLength).toBe(4);
  const backend = createLibraryPersistenceBackend(repository, record, () => {});
  await backend.save(bytes);
  const stored = await storedDocument(factory, record.entry.id);
  expect(stored).toBeInstanceOf(Uint8Array);
  expect(stored).toEqual(new Uint8Array([0x1f, 0x8b, 0xff, 0x00]));
  expect((stored as Uint8Array).buffer.byteLength).toBe(4);
  expect((await repository.get(record.entry.id)).document).toEqual(new Uint8Array([0x1f, 0x8b, 0xff, 0x00]));
  expect(await backend.load()).toEqual(new Uint8Array([0x1f, 0x8b, 0xff, 0x00]));
  expect(await repository.list()).toHaveLength(1);
});

it("recovers a string document under a new id without changing the stored record after autosave", async () => {
  const factory = new IDBFactory(), repository = new IndexedDbWorkbookLibrary(factory);
  const record = await repository.create(new Uint8Array([1]));
  await storedDocument(factory, record.entry.id, '{"old":"é€"}');
  await repository.setActive(record.entry.id);
  const errors: unknown[] = [];
  const host = await openWorkbookLibraryHost(repository, {runtime: {rows: 20, cols: 10}, onError: error => errors.push(error)});
  try {
    expect(host.unopenable?.entry).toEqual(record.entry);
    expect(host.unopenableBytes()).toBeNull();
    expect(errors).toHaveLength(1);
    expect(host.entry.id).not.toBe(record.entry.id);
    expect(host.session.snapshot().workbook.document().sheets["sheet-1"].cells).toHaveLength(0);
    expect((await host.session.pasteText("7")).status).toBe("committed");
    await host.flush();
    expect(host.state).toBe("saved");
    expect(host.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 7});
    expect(await repository.list()).toHaveLength(2);
    expect(await repository.active()).toBe(host.entry.id);
    const saved = await new RuntimeMsheetFormatAdapter({}).import((await repository.get(host.entry.id)).document);
    expect(saved.document.sheets["sheet-1"].cells).toEqual([{row: 0, col: 0, data: {content: {kind: "literal", input: "7", value: {kind: "number", value: 7}, source: {kind: "number", fractionDigits: 0, isPercent: false}}}}]);
    expect((await repository.list()).find(entry => entry.id === record.entry.id)).toEqual(record.entry);
    expect(await storedDocument(factory, record.entry.id)).toBe('{"old":"é€"}');
  } finally {host.dispose(); await host.flush();}
});

it("autosaves opaque non-UTF-8 encoder bytes without a text round trip", async () => {
  const factory = new IDBFactory(), repository = new IndexedDbWorkbookLibrary(factory);
  const states: string[] = [];
  const host = await openWorkbookLibraryHost(repository, {runtime: {}, onError: error => {throw error;},
    exportDocument: async () => new Uint8Array([0x1f, 0x8b, 0xff, 0x00])});
  const stop = host.subscribe(() => states.push(host.state));
  try {
    expect((await host.session.pasteText("7")).status).toBe("committed");
    await host.flush();
    expect(states).toEqual(["saving", "saving", "saved"]);
    expect((await repository.get(host.entry.id)).document).toEqual(new Uint8Array([0x1f, 0x8b, 0xff, 0x00]));
    expect(await host.bytes(host.entry.id)).toEqual(new Uint8Array([0x1f, 0x8b, 0xff, 0x00]));
    expect(await repository.list()).toHaveLength(1);
  } finally {stop(); host.dispose(); await host.flush();}
});

it("returns the exact stored non-UTF-8 bytes for an unopenable download", async () => {
  const factory = new IDBFactory(), repository = new IndexedDbWorkbookLibrary(factory);
  const record = await repository.create(new Uint8Array([0x1f, 0x8b, 0xff, 0x00]));
  const host = await openWorkbookLibraryHost(repository, {runtime: {}, onError: () => {}});
  try {
    expect(host.unopenable?.entry.id).toBe(record.entry.id);
    expect(host.unopenableBytes()).toEqual(new Uint8Array([0x1f, 0x8b, 0xff, 0x00]));
    expect(await host.bytes(record.entry.id)).toEqual(new Uint8Array([0x1f, 0x8b, 0xff, 0x00]));
    expect(await repository.list()).toHaveLength(2);
    expect(await storedDocument(factory, record.entry.id)).toEqual(new Uint8Array([0x1f, 0x8b, 0xff, 0x00]));
  } finally {host.dispose(); await host.flush();}
});

it("rejects string create and save inputs before changing any library storage", async () => {
  const factory = new IDBFactory(), repository = new IndexedDbWorkbookLibrary(factory);
  const invalid = "native document" as unknown as Uint8Array;
  await expect(repository.create(invalid)).rejects.toThrow("Workbook document must be a Uint8Array.");
  await expect(repository.save("missing", 1, invalid)).rejects.toThrow("Workbook document must be a Uint8Array.");
  expect(await factory.databases()).toEqual([]);
  const record = await repository.create(new Uint8Array([0x1f, 0x8b, 0xff, 0x00]), "Keep");
  await repository.setActive(record.entry.id);
  const before = await storedLibraryContents(factory);
  expect(before.metadata).toHaveLength(1);
  expect(before.documents).toEqual([new Uint8Array([0x1f, 0x8b, 0xff, 0x00])]);
  expect(before.preferences).toEqual([record.entry.id]);
  await expect(repository.create(invalid, "Bad create")).rejects.toThrow("Workbook document must be a Uint8Array.");
  expect(await storedLibraryContents(factory)).toEqual(before);
  await expect(repository.save(record.entry.id, 1, invalid, "Bad save")).rejects.toThrow("Workbook document must be a Uint8Array.");
  expect(await storedLibraryContents(factory)).toEqual(before);
  expect(await repository.list()).toEqual([record.entry]);
});

it("rejects a string autosave input before opening or changing storage", async () => {
  const factory = new IDBFactory(), repository = new IndexedDbWorkbookLibrary(factory);
  const bytes = new Uint8Array([0x1f, 0x8b, 0xff, 0x00]);
  const unopened = createLibraryPersistenceBackend(repository, {document: bytes,
    entry: {id: "missing", name: null, fileName: null, source: null, size: null, createdAt: 0, updatedAt: 0, version: 1}}, () => {});
  await expect(unopened.save("native document" as unknown as Uint8Array)).rejects.toThrow("Workbook document must be a Uint8Array.");
  expect(await factory.databases()).toEqual([]);
  const record = await repository.create(bytes), backend = createLibraryPersistenceBackend(repository, record, () => {});
  await backend.save(bytes);
  const before = await repository.get(record.entry.id);
  expect(before.entry.version).toBe(2);
  await expect(backend.save("bad save" as unknown as Uint8Array)).rejects.toThrow("Workbook document must be a Uint8Array.");
  expect(await backend.load()).toEqual(new Uint8Array([0x1f, 0x8b, 0xff, 0x00]));
  expect(await repository.get(record.entry.id)).toEqual(before);
  expect(await repository.list()).toHaveLength(1);
});

it("deletes a preserved string record through the host and keeps the active recovery session usable", async () => {
  const factory = new IDBFactory(), repository = new IndexedDbWorkbookLibrary(factory);
  const keep = await repository.create(new Uint8Array([9, 8]), "Keep");
  const broken = await repository.create(new Uint8Array([1]), "Broken");
  await storedDocument(factory, broken.entry.id, "old string document");
  await repository.setActive(broken.entry.id);
  const errors: unknown[] = [];
  const host = await openWorkbookLibraryHost(repository, {runtime: {}, onError: error => errors.push(error)});
  try {
    const session = host.session, id = host.entry.id;
    expect(errors).toHaveLength(1);
    expect(host.unopenable?.entry.id).toBe(broken.entry.id);
    expect(await repository.list()).toHaveLength(3);
    await host.remove(broken.entry.id);
    expect(host.session).toBe(session);
    expect(host.entry.id).toBe(id);
    expect(host.busy).toBe(false);
    expect(await repository.active()).toBe(id);
    expect((await repository.list()).map(entry => entry.id).sort()).toEqual([keep.entry.id, id].sort());
    expect(await storedDocument(factory, broken.entry.id)).toBeUndefined();
    expect(await repository.get(keep.entry.id)).toEqual(keep);
    expect((await session.pasteText("7")).status).toBe("committed");
    await host.flush();
    expect(host.state).toBe("saved");
    expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 7});
    expect((await storedLibraryContents(factory)).documents).toHaveLength(2);
  } finally {host.dispose(); await host.flush();}
});

it("removes the active recovery workbook when the next candidate has a string document", async () => {
  const factory = new IDBFactory(), repository = new IndexedDbWorkbookLibrary(factory);
  const broken = await repository.create(new Uint8Array([1]), "Broken");
  await storedDocument(factory, broken.entry.id, "old string document");
  await repository.setActive(broken.entry.id);
  const errors: unknown[] = [];
  const host = await openWorkbookLibraryHost(repository, {runtime: {}, onError: error => errors.push(error)});
  try {
    const recovery = host.entry.id, previous = host.session;
    expect(await repository.list()).toHaveLength(2);
    await host.remove(recovery);
    expect(host.entry.id).not.toBe(recovery);
    expect(host.entry.id).not.toBe(broken.entry.id);
    expect(host.session).not.toBe(previous);
    expect(host.busy).toBe(false);
    expect(host.state).toBe("saved");
    expect(host.session.snapshot().workbook.document().sheets["sheet-1"].cells).toEqual([]);
    expect(await repository.active()).toBe(host.entry.id);
    expect((await repository.list()).map(entry => entry.id).sort()).toEqual([broken.entry.id, host.entry.id].sort());
    expect(await storedDocument(factory, recovery)).toBeUndefined();
    expect(await storedDocument(factory, broken.entry.id)).toBe("old string document");
    expect((await host.session.pasteText("11")).status).toBe("committed");
    await host.flush();
    expect(host.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 11});
    expect(host.state).toBe("saved");
    expect(errors).toHaveLength(2);
  } finally {host.dispose(); await host.flush();}
});

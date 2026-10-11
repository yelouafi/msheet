// @vitest-environment jsdom
import {afterEach, beforeEach, expect, it, vi} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {createWorkbookSession} from "@msheet/session/runtime";
import {CALCULATION_SEMANTICS_VERSION, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {openPersistedWorkbookSession, type WorkbookPersistenceState} from "../workbook-session-persistence";
import {openWorkbookLibraryHost} from "../workbook-library-host";
import {LIBRARY_STORAGE_KEY, LocalStorageWorkbookLibrary} from "../workbook-library";

beforeEach(() => {const encoder = new TextEncoder(); vi.stubGlobal("TextEncoder", class {encode(value?: string) {return new Uint8Array(encoder.encode(value));}});});
afterEach(() => {vi.restoreAllMocks(); vi.unstubAllGlobals(); localStorage.clear();});

const packs = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
const A1 = {row: 0, col: 0}, A2 = {row: 1, col: 0};
const value = (session: {snapshot(): {workbook: {cell(sheetId: string, at: {row: number; col: number}): {value?: unknown} | undefined}}}, at: {row: number; col: number}) =>
  session.snapshot().workbook.cell("sheet-1", at)?.value;

/** A1 =1+1, A2 =A1*10, stored with a stale A1 result (99, true value 2). */
async function staleDocument(limits?: object) {
  const source = createWorkbookSession({rows: 20, cols: 10, ...packs, calculationLimits: limits}, () => {});
  await source.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=1+1"}, {row: 1, col: 0, input: "=A1*10"}]});
  const bytes = (await new RuntimeMsheetFormatAdapter(packs).export(source.snapshot().workbook.document())).bytes; source.dispose();
  const text = new TextDecoder().decode(bytes);
  const stale = text.replace('"value":{"kind":"number","value":2}', '"value":{"kind":"number","value":99}');
  expect(stale).not.toBe(text);
  return stale;
}
async function strictReport(raw: string) {
  const {document} = await new RuntimeMsheetFormatAdapter(packs).import(new TextEncoder().encode(raw));
  const loaded = loadWorkbookRuntime(document, packs, error => {throw error;});
  if (loaded.status !== "loaded") throw new Error(`Strict reload rejected: ${JSON.stringify(loaded)}`);
  loaded.runtime.dispose();
  return loaded.report;
}

it("opens a stale autosave recomputed, without saving or marking modified; the first edit saves a strictly reloadable copy", async () => {
  const stored = await staleDocument();
  let raw: string | null = stored;
  const backend = {load: vi.fn(async () => raw), save: vi.fn(async (value: string) => {raw = value;})};
  const states: WorkbookPersistenceState[] = [];
  const owner = await openPersistedWorkbookSession({backend, runtime: packs, onError: error => {throw error;}, onState: state => states.push(state)});
  expect(value(owner.session, A1)).toEqual({kind: "number", value: 2});
  expect(value(owner.session, A2)).toEqual({kind: "number", value: 20});
  await owner.flush();
  expect(backend.save.mock.calls).toHaveLength(0);
  expect(states).toEqual(["saved"]);
  expect(raw).toBe(stored);
  expect((await owner.session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 2, col: 0, input: "5"}]})).status).toBe("committed");
  await owner.flush();
  expect(backend.save.mock.calls).toHaveLength(1);
  expect(await strictReport(raw!)).toEqual({changedCells: 0, changedFilterRows: 0, changedPivots: 0, droppedClaimCells: 0, resourceErrors: 0, samples: [],
    semanticsChanged: false, savedSemantics: CALCULATION_SEMANTICS_VERSION});
  expect(JSON.parse(raw!).document.results.evaluation.calculationSemantics).toBe(CALCULATION_SEMANTICS_VERSION);
  owner.dispose();
});

it("opens stale library entries recomputed through the library host: startup, open and duplicate never write; an edit then saves", async () => {
  const stale = await staleDocument();
  const repository = new LocalStorageWorkbookLibrary(localStorage);
  const first = await repository.create(await staleDocument(), null, "a.msheet"), second = await repository.create(stale, null, "b.msheet");
  await repository.setActive(first.entry.id);
  const before = localStorage.getItem(LIBRARY_STORAGE_KEY);
  const writes = vi.spyOn(Storage.prototype, "setItem");
  const host = await openWorkbookLibraryHost(repository, {runtime: packs, onError: error => {throw error;}});
  expect(host.unopenable).toBeNull();
  expect(value(host.session, A1)).toEqual({kind: "number", value: 2});
  await host.flush();
  expect(writes.mock.calls).toHaveLength(0);
  expect(localStorage.getItem(LIBRARY_STORAGE_KEY)).toBe(before);
  writes.mockRestore();
  await host.open(second.entry.id);
  expect(host.entry.id).toBe(second.entry.id);
  expect(value(host.session, A1)).toEqual({kind: "number", value: 2});
  expect(host.state).toBe("saved");
  await host.duplicate(first.entry.id, "Copy");
  expect(value(host.session, A1)).toEqual({kind: "number", value: 2});
  await host.flush();
  const after = JSON.parse(localStorage.getItem(LIBRARY_STORAGE_KEY)!) as {workbooks: {entry: {id: string; version: number}; document: string}[]};
  // Only the duplicate (an explicit user action) is new; both opened entries are untouched.
  expect(after.workbooks).toHaveLength(3);
  for (const id of [first.entry.id, second.entry.id]) {
    const was = (JSON.parse(before!) as typeof after).workbooks.find(record => record.entry.id === id)!;
    expect(after.workbooks.find(record => record.entry.id === id)).toEqual(was);
  }
  await host.session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 2, col: 0, input: "5"}]});
  await host.flush();
  const saved = (await repository.get(host.entry.id)).document;
  expect((await strictReport(saved)).changedCells).toBe(0);
  host.dispose();
});

it("opens a stale native file recomputed through the library host's file import", async () => {
  const bytes = new TextEncoder().encode(await staleDocument());
  const file = {name: "stale.msheet", size: bytes.byteLength, arrayBuffer: async () => bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength)} as unknown as File;
  const host = await openWorkbookLibraryHost(new LocalStorageWorkbookLibrary(localStorage), {runtime: packs, onError: error => {throw error;}});
  const initial = host.entry.id;
  expect(await host.import(file)).toEqual([]);
  expect(host.entry.id).not.toBe(initial);
  expect(value(host.session, A1)).toEqual({kind: "number", value: 2});
  expect(host.state).toBe("saved");
  host.dispose();
});

it("opens an over-limit formula as #CALC! through the library host", async () => {
  const limits = {maxCellReads: 10};
  const source = createWorkbookSession({rows: 60, cols: 8, ...packs}, () => {});
  await source.execute({kind: "cells.write", sheetId: "sheet-1", writes: [...Array.from({length: 50}, (_, row) => ({row, col: 2, input: "1"})), {row: 0, col: 0, input: "=SUM(C1:C50)"}, {row: 0, col: 1, input: "=7"}]});
  const text = new TextDecoder().decode((await new RuntimeMsheetFormatAdapter(packs).export(source.snapshot().workbook.document())).bytes); source.dispose();
  const repository = new LocalStorageWorkbookLibrary(localStorage), record = await repository.create(text);
  await repository.setActive(record.entry.id);
  const before = localStorage.getItem(LIBRARY_STORAGE_KEY);
  const host = await openWorkbookLibraryHost(repository, {runtime: {...packs, calculationLimits: limits}, onError: error => {throw error;}});
  expect(host.unopenable).toBeNull();
  expect(value(host.session, A1)).toEqual({kind: "error", type: "#CALC!"});
  expect(value(host.session, {row: 0, col: 1})).toEqual({kind: "number", value: 7});
  expect(localStorage.getItem(LIBRARY_STORAGE_KEY)).toBe(before);
  // The first edit autosaves despite the resource error, keeping the recorded #CALC!.
  expect((await host.session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 3, input: "5"}]})).status).toBe("committed");
  await host.flush();
  expect(host.state).toBe("saved");
  const savedCells = JSON.parse((await repository.get(host.entry.id)).document).document.results.cells["sheet-1"] as {row: number; col: number; data: {value: unknown}}[];
  expect(savedCells.find(cell => cell.row === 0 && cell.col === 0)!.data.value).toEqual({kind: "error", type: "#CALC!"});
  host.dispose();
});

it("still routes a structurally invalid stored copy to startup recovery in recompute mode", async () => {
  const stale = await staleDocument();
  const parsed = JSON.parse(stale);
  const cells = parsed.document.sheets["sheet-1"].cells;
  parsed.document.sheets["sheet-1"].cells = [...cells, cells[0]];
  const broken = JSON.stringify(parsed);
  const repository = new LocalStorageWorkbookLibrary(localStorage), record = await repository.create(broken);
  await repository.setActive(record.entry.id);
  const onError = vi.fn();
  const host = await openWorkbookLibraryHost(repository, {runtime: packs, onError});
  expect(host.unopenable?.entry.id).toBe(record.entry.id);
  expect(host.entry.id).not.toBe(record.entry.id);
  expect(onError).toHaveBeenCalledOnce();
  expect((await repository.get(record.entry.id)).document).toBe(broken);
  host.dispose();
});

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
afterEach(() => {vi.useRealTimers(); vi.restoreAllMocks(); vi.unstubAllGlobals(); localStorage.clear();});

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
  const stale = text.replace('"values":[2,20]', '"values":[99,20]');
  expect(stale).not.toBe(text);
  return stale;
}
async function strictReport(raw: string, calculationLimits?: {maxCellReads: number}) {
  const runtime = {...packs, calculationLimits};
  const {document} = await new RuntimeMsheetFormatAdapter(runtime).import(new TextEncoder().encode(raw));
  const loaded = loadWorkbookRuntime(document, runtime, error => {throw error;});
  if (loaded.status !== "loaded") throw new Error(`Strict reload rejected: ${JSON.stringify(loaded)}`);
  loaded.runtime.dispose();
  return loaded.report;
}

async function calculationLimitDocument(volatile = false) {
  const source = createWorkbookSession({rows: 30, cols: 4, ...packs, calculationLimits: {maxCellReads: 5}}, error => {throw error;});
  try {
    expect((await source.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: volatile ? "=B1+SUM(C1:C20)" : "7"},
      {row: 0, col: 1, input: volatile ? "=TODAY()" : "3"},
    ]})).status).toBe("committed");
    return new TextDecoder().decode((await new RuntimeMsheetFormatAdapter({...packs, calculationLimits: {maxCellReads: 5}})
      .export(source.snapshot().workbook.document())).bytes);
  } finally {source.dispose();}
}

it("autosaves a live #CALC! edit and silently reopens a strictly agreeing stored copy under the same limits", async () => {
  const limits = {maxCellReads: 5};
  const repository = new LocalStorageWorkbookLibrary(localStorage), record = await repository.create(await calculationLimitDocument());
  await repository.setActive(record.entry.id);
  const errors: unknown[] = [];
  const options = {runtime: {...packs, calculationLimits: limits}, onError: (error: unknown) => {errors.push(error);}};
  const host = await openWorkbookLibraryHost(repository, options);
  try {
    expect(host.unopenable).toBeNull();
    expect(value(host.session, A1)).toEqual({kind: "number", value: 7});
    expect((await host.session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{...A1, input: "=SUM(C1:C20)"}]})).status).toBe("committed");
    expect(value(host.session, A1)).toEqual({kind: "error", type: "#CALC!"});
    await host.flush();
    expect(host.state).toBe("saved");
    const saved = await repository.get(record.entry.id);
    expect(saved.entry.version).toBe(2);
    expect(await strictReport(saved.document, limits)).toEqual({changedCells: 0, changedFilterRows: 0, changedPivots: 0,
      droppedClaimCells: 0, resourceErrors: 1, samples: [{sheetId: "sheet-1", row: 0, col: 0, reason: "resourceLimit"}],
      semanticsChanged: false, savedSemantics: CALCULATION_SEMANTICS_VERSION});
    host.dispose();
    const before = localStorage.getItem(LIBRARY_STORAGE_KEY);
    const reopened = await openWorkbookLibraryHost(repository, options);
    try {
      expect(reopened.unopenable).toBeNull();
      expect(reopened.entry.id).toBe(record.entry.id);
      expect(value(reopened.session, A1)).toEqual({kind: "error", type: "#CALC!"});
      await reopened.flush();
      expect(reopened.state).toBe("saved");
      expect(localStorage.getItem(LIBRARY_STORAGE_KEY)).toBe(before);
      expect(errors).toEqual([]);
    } finally {reopened.dispose();}
  } finally {host.dispose();}
});

it("duplicates and renames library workbooks holding a recorded #CALC!", async () => {
  const limits = {maxCellReads: 5};
  const repository = new LocalStorageWorkbookLibrary(localStorage);
  const source = await repository.create(await calculationLimitDocument(true));
  await repository.setActive(source.entry.id);
  const errors: unknown[] = [];
  const host = await openWorkbookLibraryHost(repository, {runtime: {...packs, calculationLimits: limits}, onError: error => errors.push(error)});
  try {
    expect(value(host.session, A1)).toEqual({kind: "error", type: "#CALC!"});
    await host.duplicate(source.entry.id, "Copy");
    const copyId = host.entry.id;
    expect(copyId).not.toBe(source.entry.id);
    expect(host.entry.name).toBe("Copy");
    expect(host.session.snapshot().workbook.settings.workbookName).toBe("Copy");
    expect(value(host.session, A1)).toEqual({kind: "error", type: "#CALC!"});
    expect(host.state).toBe("saved");
    await host.rename(copyId, "Renamed copy");
    expect(host.entry.name).toBe("Renamed copy");
    expect(host.session.snapshot().workbook.settings.workbookName).toBe("Renamed copy");
    expect(value(host.session, A1)).toEqual({kind: "error", type: "#CALC!"});
    expect(host.state).toBe("saved");
    await host.rename(source.entry.id, "Renamed original");
    const entries = await host.list();
    expect(entries).toHaveLength(2);
    expect(entries.find(entry => entry.id === source.entry.id)?.name).toBe("Renamed original");
    expect(entries.find(entry => entry.id === copyId)?.name).toBe("Renamed copy");
    for (const id of [source.entry.id, copyId]) {
      const saved = await repository.get(id);
      expect((await new RuntimeMsheetFormatAdapter({...packs, calculationLimits: limits}).import(new TextEncoder().encode(saved.document))).document.settings.workbookName).toBe(id === source.entry.id ? "Renamed original" : "Renamed copy");
      await host.open(id);
      expect(host.entry.id).toBe(id);
      expect(host.session.snapshot().workbook.cell("sheet-1", A1)?.input).toBe("=B1+SUM(C1:C20)");
      expect(value(host.session, A1)).toEqual({kind: "error", type: "#CALC!"});
      expect(host.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.input).toBe("=TODAY()");
      expect(await strictReport(saved.document, limits)).toEqual({changedCells: 0, changedFilterRows: 0, changedPivots: 0,
        droppedClaimCells: 0, resourceErrors: 1, samples: [{sheetId: "sheet-1", row: 0, col: 0, reason: "resourceLimit"}],
        semanticsChanged: false, savedSemantics: CALCULATION_SEMANTICS_VERSION});
    }
    expect(errors).toEqual([]);
  } finally {host.dispose();}
});

it("recalculates TODAY() and autosaves an unrelated edit when a recorded #CALC! depends on it", async () => {
  vi.useFakeTimers({toFake: ["Date"]});
  vi.setSystemTime(new Date("2024-01-01T12:00:00Z"));
  const limits = {maxCellReads: 5};
  const repository = new LocalStorageWorkbookLibrary(localStorage), record = await repository.create(await calculationLimitDocument(true));
  await repository.setActive(record.entry.id);
  const errors: unknown[] = [];
  const host = await openWorkbookLibraryHost(repository, {runtime: {...packs, calculationLimits: limits}, onError: error => errors.push(error)});
  try {
    expect(value(host.session, A1)).toEqual({kind: "error", type: "#CALC!"});
    expect(host.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.input).toBe("=TODAY()");
    expect(value(host.session, {row: 0, col: 1})).toEqual({kind: "number", value: 45292});
    vi.setSystemTime(new Date("2024-01-02T12:00:00Z"));
    expect((await host.session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 3, input: "5"}]})).status).toBe("committed");
    expect(value(host.session, {row: 0, col: 1})).toEqual({kind: "number", value: 45293});
    expect(value(host.session, {row: 0, col: 3})).toEqual({kind: "number", value: 5});
    expect(value(host.session, A1)).toEqual({kind: "error", type: "#CALC!"});
    await host.flush();
    expect(host.state).toBe("saved");
    const saved = await repository.get(record.entry.id);
    expect(saved.entry.version).toBe(2);
    const savedCells = (await new RuntimeMsheetFormatAdapter({...packs, calculationLimits: limits}).import(new TextEncoder().encode(saved.document))).document.results.cells["sheet-1"];
    expect(savedCells).toHaveLength(3);
    expect(savedCells.find(cell => cell.row === 0 && cell.col === 0)?.data.value).toEqual({kind: "error", type: "#CALC!"});
    expect(savedCells.find(cell => cell.row === 0 && cell.col === 1)?.data.value).toEqual({kind: "number", value: 45293});
    expect(savedCells.find(cell => cell.row === 0 && cell.col === 3)?.data.value).toEqual({kind: "number", value: 5});
    expect((await strictReport(saved.document, limits)).changedCells).toBe(0);
    expect(errors).toEqual([]);
  } finally {host.dispose();}
});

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
  const savedCells = (await new RuntimeMsheetFormatAdapter({...packs, calculationLimits: limits}).import(new TextEncoder().encode((await repository.get(host.entry.id)).document))).document.results.cells["sheet-1"];
  expect(savedCells.find(cell => cell.row === 0 && cell.col === 0)!.data.value).toEqual({kind: "error", type: "#CALC!"});
  host.dispose();
});

it("still routes a structurally invalid stored copy to startup recovery in recompute mode", async () => {
  const stale = await staleDocument();
  const parsed = JSON.parse(stale);
  const cells = parsed.document.sheets["sheet-1"].cells;
  cells.runs.push(...cells.runs.slice(0, 3));
  cells.indices.push(cells.indices[0]);
  cells.values.push(cells.values[0]);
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

// @vitest-environment jsdom
import {gzipNativeTestFile, readNativeTestFile} from "../../../../../packages/msheet-format/src/__tests__/helpers/native-test-file";
import {installIndexedDb} from "./indexeddb-test-storage";
import {afterEach, beforeEach, expect, it, vi} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {createWorkbookSession} from "@msheet/session/runtime";
import {CALCULATION_SEMANTICS_VERSION, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {openPersistedWorkbookSession, type WorkbookPersistenceState} from "../workbook-session-persistence";
import {openWorkbookLibraryHost} from "../workbook-library-host";
import {IndexedDbWorkbookLibrary} from "../workbook-library";

beforeEach(() => {installIndexedDb(); const encoder = new TextEncoder(); vi.stubGlobal("TextEncoder", class {encode(value?: string) {return new Uint8Array(encoder.encode(value));}});});
afterEach(() => {vi.useRealTimers(); vi.restoreAllMocks(); vi.unstubAllGlobals(); localStorage.clear();});

const records = async (repository: IndexedDbWorkbookLibrary) => Promise.all((await repository.list()).map(entry => repository.get(entry.id)));

const packs = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
const A1 = {row: 0, col: 0}, A2 = {row: 1, col: 0};
const value = (session: {snapshot(): {workbook: {cell(sheetId: string, at: {row: number; col: number}): {value?: unknown} | undefined}}}, at: {row: number; col: number}) =>
  session.snapshot().workbook.cell("sheet-1", at)?.value;

/** A1 =1+1 and A2 =A1*10, stored without any calculated values. */
async function replayDocument(limits?: object) {
  const source = createWorkbookSession({rows: 20, cols: 10, ...packs, calculationLimits: limits}, () => {});
  await source.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=1+1"}, {row: 1, col: 0, input: "=A1*10"}]});
  const bytes = (await new RuntimeMsheetFormatAdapter(packs).export(source.snapshot().workbook.document())).bytes; source.dispose();
  const native = JSON.parse(await readNativeTestFile(bytes));
  expect(native.version).toBe(5);
  expect(native.document.results).not.toHaveProperty("cells");
  return bytes;
}
async function strictReport(raw: Uint8Array, calculationLimits?: {maxCellReads: number}) {
  const runtime = {...packs, calculationLimits};
  const {document} = await new RuntimeMsheetFormatAdapter(runtime).import(raw);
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
      // C1:C20 hold values: blank rows past a range's used ones cost nothing.
      ...Array.from({length: 20}, (_, row) => ({row, col: 2, input: "1"})),
    ]})).status).toBe("committed");
    return (await new RuntimeMsheetFormatAdapter({...packs, calculationLimits: {maxCellReads: 5}})
      .export(source.snapshot().workbook.document())).bytes;
  } finally {source.dispose();}
}

it("autosaves a live #CALC! edit and silently reopens under the same limits", async () => {
  const limits = {maxCellReads: 5};
  const repository = new IndexedDbWorkbookLibrary(indexedDB), record = await repository.create(await calculationLimitDocument());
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
    const before = await records(repository);
    const reopened = await openWorkbookLibraryHost(repository, options);
    try {
      expect(reopened.unopenable).toBeNull();
      expect(reopened.entry.id).toBe(record.entry.id);
      expect(value(reopened.session, A1)).toEqual({kind: "error", type: "#CALC!"});
      await reopened.flush();
      expect(reopened.state).toBe("saved");
      expect(await records(repository)).toEqual(before);
      expect(errors).toEqual([]);
    } finally {reopened.dispose();}
  } finally {host.dispose();}
});

it("duplicates and renames library workbooks replaying #CALC!", async () => {
  const limits = {maxCellReads: 5};
  const repository = new IndexedDbWorkbookLibrary(indexedDB);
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
      expect((await new RuntimeMsheetFormatAdapter({...packs, calculationLimits: limits}).import(saved.document)).document.settings.workbookName).toBe(id === source.entry.id ? "Renamed original" : "Renamed copy");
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

it("recalculates TODAY() and autosaves an unrelated edit when a calculation-limited formula depends on it", async () => {
  vi.useFakeTimers({toFake: ["Date"]});
  vi.setSystemTime(new Date("2024-01-01T12:00:00Z"));
  const limits = {maxCellReads: 5};
  const repository = new IndexedDbWorkbookLibrary(indexedDB), record = await repository.create(await calculationLimitDocument(true));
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
    const savedCells = (await new RuntimeMsheetFormatAdapter({...packs, calculationLimits: limits}).import(saved.document)).document.results.cells["sheet-1"];
    expect(savedCells.filter(cell => cell.col !== 2)).toHaveLength(3); // Column C holds the summed values.
    expect(savedCells.find(cell => cell.row === 0 && cell.col === 0)?.data.value).toEqual({kind: "error", type: "#CALC!"});
    expect(savedCells.find(cell => cell.row === 0 && cell.col === 1)?.data.value).toEqual({kind: "number", value: 45293});
    expect(savedCells.find(cell => cell.row === 0 && cell.col === 3)?.data.value).toEqual({kind: "number", value: 5});
    expect((await strictReport(saved.document, limits)).changedCells).toBe(0);
    expect(errors).toEqual([]);
  } finally {host.dispose();}
});

it("opens native autosave inputs recalculated, without saving or marking modified; the first edit saves a strictly reloadable copy", async () => {
  const stored = await replayDocument();
  let raw: Uint8Array | null = stored;
  const backend = {load: vi.fn(async () => raw), save: vi.fn(async (value: Uint8Array) => {raw = value;})};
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
  expect(JSON.parse(await readNativeTestFile(raw!)).document.results.evaluation.calculationSemantics).toBe(CALCULATION_SEMANTICS_VERSION);
  owner.dispose();
});

it("opens native library inputs recalculated through the library host: startup, open and duplicate never write; an edit then saves", async () => {
  const stale = await replayDocument();
  const repository = new IndexedDbWorkbookLibrary(indexedDB);
  const first = await repository.create(await replayDocument(), null, "a.msheet"), second = await repository.create(stale, null, "b.msheet");
  await repository.setActive(first.entry.id);
  const before = await records(repository);
  const host = await openWorkbookLibraryHost(repository, {runtime: packs, onError: error => {throw error;}});
  expect(host.unopenable).toBeNull();
  expect(value(host.session, A1)).toEqual({kind: "number", value: 2});
  expect(await host.bytes(first.entry.id)).toEqual(first.document);
  await host.flush();
  expect(await records(repository)).toEqual(before);
  await host.open(second.entry.id);
  expect(host.entry.id).toBe(second.entry.id);
  expect(value(host.session, A1)).toEqual({kind: "number", value: 2});
  expect(host.state).toBe("saved");
  await host.duplicate(first.entry.id, "Copy");
  expect(value(host.session, A1)).toEqual({kind: "number", value: 2});
  await host.flush();
  const after = await records(repository);
  // Only the explicit duplicate is new; opening keeps both source records intact.
  expect(after).toHaveLength(3);
  expect(before).toHaveLength(2);
  for (const id of [first.entry.id, second.entry.id]) {
    expect(after.find(record => record.entry.id === id)).toEqual(before.find(record => record.entry.id === id));
  }
  await host.session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 2, col: 0, input: "5"}]});
  await host.flush();
  const saved = (await repository.get(host.entry.id)).document;
  expect((await strictReport(saved)).changedCells).toBe(0);
  host.dispose();
});

it("E9 silently opens a stamp 1 IndexedDB autosave without rewriting it, then stamps the first edit with the current version", async () => {
  const older = JSON.parse(await readNativeTestFile(await replayDocument()));
  expect(older.document.results.evaluation.calculationSemantics).toBe(CALCULATION_SEMANTICS_VERSION);
  older.document.results.evaluation.calculationSemantics = 1;
  const stored = await gzipNativeTestFile(JSON.stringify(older));
  const repository = new IndexedDbWorkbookLibrary(indexedDB), record = await repository.create(stored);
  await repository.setActive(record.entry.id);
  const errors: unknown[] = [];
  const host = await openWorkbookLibraryHost(repository, {runtime: packs, onError: error => errors.push(error)});
  try {
    expect(host.unopenable).toBeNull();
    expect(host.entry.id).toBe(record.entry.id);
    expect(host.state).toBe("saved");
    expect(value(host.session, A1)).toEqual({kind: "number", value: 2});
    expect(value(host.session, A2)).toEqual({kind: "number", value: 20});
    await host.flush();
    expect(await repository.list()).toHaveLength(1);
    const afterOpen = await repository.get(record.entry.id);
    expect(afterOpen.entry.version).toBe(1);
    expect(afterOpen.document).toEqual(stored);
    expect(JSON.parse(await readNativeTestFile(afterOpen.document))).toEqual(older);
    expect(errors).toEqual([]);
    expect((await host.session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 2, col: 0, input: "5"}]})).status).toBe("committed");
    expect(value(host.session, {row: 2, col: 0})).toEqual({kind: "number", value: 5});
    await host.flush();
    expect(host.state).toBe("saved");
    expect(await repository.list()).toHaveLength(1);
    const saved = await repository.get(record.entry.id);
    expect(saved.entry.version).toBe(2);
    expect(JSON.parse(await readNativeTestFile(saved.document)).document.results.evaluation.calculationSemantics).toBe(CALCULATION_SEMANTICS_VERSION);
    expect(await strictReport(saved.document)).toEqual({changedCells: 0, changedFilterRows: 0, changedPivots: 0,
      droppedClaimCells: 0, resourceErrors: 0, samples: [], semanticsChanged: false, savedSemantics: CALCULATION_SEMANTICS_VERSION});
    expect(errors).toEqual([]);
  } finally {host.dispose();}
});

it("opens authored native inputs recalculated through the library host's file import", async () => {
  const bytes = await replayDocument();
  const file = {name: "stale.msheet", size: bytes.byteLength, arrayBuffer: async () => bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength)} as unknown as File;
  const host = await openWorkbookLibraryHost(new IndexedDbWorkbookLibrary(indexedDB), {runtime: packs, onError: error => {throw error;}});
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
  const text = (await new RuntimeMsheetFormatAdapter(packs).export(source.snapshot().workbook.document())).bytes; source.dispose();
  const repository = new IndexedDbWorkbookLibrary(indexedDB), record = await repository.create(text);
  await repository.setActive(record.entry.id);
  const before = await records(repository);
  const host = await openWorkbookLibraryHost(repository, {runtime: {...packs, calculationLimits: limits}, onError: error => {throw error;}});
  expect(host.unopenable).toBeNull();
  expect(value(host.session, A1)).toEqual({kind: "error", type: "#CALC!"});
  expect(value(host.session, {row: 0, col: 1})).toEqual({kind: "number", value: 7});
  expect(await records(repository)).toEqual(before);
  // The first edit autosaves despite the resource error, reproducing #CALC! under the same limits.
  expect((await host.session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 3, input: "5"}]})).status).toBe("committed");
  await host.flush();
  expect(host.state).toBe("saved");
  const savedCells = (await new RuntimeMsheetFormatAdapter({...packs, calculationLimits: limits}).import((await repository.get(host.entry.id)).document)).document.results.cells["sheet-1"];
  expect(savedCells.find(cell => cell.row === 0 && cell.col === 0)!.data.value).toEqual({kind: "error", type: "#CALC!"});
  host.dispose();
});

it("still routes a structurally invalid stored copy to startup recovery in recompute mode", async () => {
  const stale = await replayDocument();
  const parsed = JSON.parse(await readNativeTestFile(stale));
  const cells = parsed.document.sheets["sheet-1"].cells;
  cells.pages.push(JSON.parse(JSON.stringify(cells.pages[0])));
  const broken = await gzipNativeTestFile(JSON.stringify(parsed));
  const repository = new IndexedDbWorkbookLibrary(indexedDB), record = await repository.create(broken);
  await repository.setActive(record.entry.id);
  const onError = vi.fn();
  const host = await openWorkbookLibraryHost(repository, {runtime: packs, onError});
  expect(host.unopenable?.entry.id).toBe(record.entry.id);
  expect(host.entry.id).not.toBe(record.entry.id);
  expect(onError).toHaveBeenCalledOnce();
  expect((await repository.get(record.entry.id)).document).toEqual(broken);
  host.dispose();
});

it("preserves a session load-refusal code without replacing or saving the published workbook", async () => {
  const source = createWorkbookSession({rows: 20, cols: 10, ...packs}, error => {throw error;});
  const owner = await openPersistedWorkbookSession({backend: {load: async () => null, save: async () => {throw new Error("Unexpected save");}},
    runtime: packs, onError: error => {throw error;}, onState: () => {}});
  try {
    expect((await source.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "=10"}, {row: 1, col: 1, input: "x"},
    ]})).status).toBe("committed");
    expect((await source.execute({kind: "filter.set", target: {kind: "range", sheetId: "sheet-1"}, hasHeaders: true,
      range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, criteria: {0: {type: "greaterThan", value: 5}}})).status).toBe("committed");
    const document = JSON.parse(JSON.stringify(source.snapshot().workbook.document()));
    expect(document.sheets["sheet-1"].cells).toHaveLength(3);
    document.sheets["sheet-1"].cells[1].data.content.formula = "=IF(SUBTOTAL(103,B2:B2)=1,0,10)";
    const session = owner.session, before = session.snapshot();
    expect(() => owner.replaceDocument(document)).toThrow(expect.objectContaining({code: "filterCalculationDidNotSettle",
      message: "Filtering and calculation did not settle within the command limit."}));
    expect(owner.session).toBe(session);
    expect(owner.session.snapshot()).toBe(before);
    await owner.flush();
    expect(owner.state).toBe("idle");
  } finally {source.dispose(); owner.dispose();}
});

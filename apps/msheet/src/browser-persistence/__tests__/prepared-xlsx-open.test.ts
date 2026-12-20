import {afterEach, expect, it, vi} from "vitest";
import {IDBFactory} from "fake-indexeddb";
import {numberBackend} from "@msheet/core/numeric";
import {createWorkbookSessionPersistence} from "../workbook-session-persistence";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, preparedWorkbookLoadDocument} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {RuntimeWorkbookXlsxAdapter} from "@msheet/workbook-xlsx/runtime";
import {IndexedDbWorkbookLibrary} from "../workbook-library";
import {openWorkbookLibraryHost, type WorkbookLibraryHost} from "../workbook-library-host";

const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
const onError = (error: unknown) => {throw error;};
const hosts: WorkbookLibraryHost[] = [];
afterEach(async () => {for (const host of hosts.splice(0)) {host.dispose(); await host.flush();} vi.restoreAllMocks();});
async function fixture() {
  const runtime = createWorkbookRuntime({...options, rows: 10, cols: 5}, onError);
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: "=SUM(3,4)"}, {row: 0, col: 1, input: "=SEQUENCE(2)"},
      {row: 0, col: 3, input: "=NOW()"}, {row: 1, col: 3, input: "=RAND()"},
    ]})).status).toBe("committed");
    const {bytes} = await new RuntimeWorkbookXlsxAdapter(options).export(runtime.snapshot().document());
    return {name: "Prepared.xlsx", size: bytes.length, lastModified: 1234, arrayBuffer: async () => new Uint8Array(bytes).buffer} as File;
  } finally {runtime.dispose();}
}
async function setup(extra = {}) {
  const repository = new IndexedDbWorkbookLibrary(new IDBFactory());
  const host = await openWorkbookLibraryHost(repository, {runtime: options, onError, ...extra});
  hosts.push(host); return {host, repository};
}

it("adopts the prepared XLSX without reopening stored bytes, then reloads the identical saved document", async () => {
  const file = await fixture(), {host, repository} = await setup();
  const decode = vi.spyOn(RuntimeMsheetFormatAdapter.prototype, "prepareImport").mockRejectedValue(Error("Unexpected reopen from stored bytes"));
  expect(await host.import(file)).toEqual([]);
  decode.mockRestore();
  const before = host.session.snapshot().workbook.document();
  expect(before.sheetOrder).toEqual(["sheet-1"]);
  expect(before.results.cells["sheet-1"]).toHaveLength(5);
  expect(before.results.cells["sheet-1"]).toContainEqual({row: 0, col: 0, data: {value: {kind: "number", value: 7}}});
  expect(host.session.snapshot().workbook.revision).toBe(0);
  expect(host.session.snapshot().history).toMatchObject({undoDepth: 0, redoDepth: 0});
  expect(host.state).toBe("saved");
  await host.flush();
  expect((await repository.get(host.entry.id)).entry.version).toBe(1);
  expect(await repository.list()).toHaveLength(2);
  await host.reloadSaved();
  expect(host.session.snapshot().workbook.document()).toEqual(before);
  expect(host.session.snapshot().workbook.revision).toBe(0);
  expect(host.session.snapshot().history).toMatchObject({undoDepth: 0, redoDepth: 0});
  expect(host.state).toBe("saved");
});

it("removes the staged XLSX record when adoption fails and retains the current saved workbook", async () => {
  const file = await fixture(), {host, repository} = await setup();
  const before = host.session.snapshot(), id = host.entry.id;
  vi.spyOn(repository, "setActive").mockRejectedValueOnce(Error("XLSX activation failed"));
  await expect(host.import(file)).rejects.toThrow("XLSX activation failed");
  expect(host.session.snapshot()).toBe(before);
  expect(host.state).toBe("saved");
  expect(await repository.active()).toBe(id);
  expect(await repository.list()).toHaveLength(1);
});

it("returns XLSX import diagnostics with the adopted saved state", async () => {
  const file = await fixture(), {host} = await setup();
  const original = RuntimeWorkbookXlsxAdapter.prototype.prepareImport;
  vi.spyOn(RuntimeWorkbookXlsxAdapter.prototype, "prepareImport").mockImplementationOnce(async function(this: RuntimeWorkbookXlsxAdapter, bytes) {
    const result = await original.call(this, bytes);
    return {...result, diagnostics: [{severity: "warning" as const, code: "formula-result" as const, sheetName: "Sheet1", message: "Captured XLSX diagnostic"}]};
  });
  expect(await host.import(file)).toEqual([{severity: "warning", code: "formula-result", sheetName: "Sheet1", message: "Captured XLSX diagnostic"}]);
  expect(host.state).toBe("saved");
  expect(host.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 7});
});

it("binds XLSX preparation, adoption and autosave to persistence's captured settings; foreign prepared state cannot be supplied", async () => {
  const definition = {id: "custom", canonicalName: "CUSTOM", category: "test", impl: () => ({kind: "number" as const, value: 7})};
  const numericBackend = {...numberBackend, add: (a: Parameters<typeof numberBackend.add>[0], b: Parameters<typeof numberBackend.add>[1]) => numberBackend.fromNumber(a.value + b.value + 10)};
  const runtime = {formulaFunctionPacks: [{functions: [definition]}], numericBackend, calculationLimits: {maxCellReads: 100}};
  const source = createWorkbookRuntime(runtime, onError);
  let bytes: Uint8Array;
  try {
    expect((await source.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=CUSTOM()+1"}]})).status).toBe("committed");
    bytes = (await new RuntimeWorkbookXlsxAdapter(runtime).export(source.snapshot().document())).bytes;
  } finally {source.dispose();}
  const persistence = createWorkbookSessionPersistence({runtime, onError});
  // A separately captured adapter now has a different function environment.
  definition.impl = () => ({kind: "number", value: 99});
  numericBackend.add = numberBackend.add;
  runtime.calculationLimits.maxCellReads = 0;
  const foreign = await new RuntimeWorkbookXlsxAdapter({formulaFunctionPacks: runtime.formulaFunctionPacks}).prepareImport(bytes);
  expect(preparedWorkbookLoadDocument(foreign.prepared).results.cells["sheet-1"]).toEqual([{row: 0, col: 0, data: {value: {kind: "number", value: 100}}}]);
  const prepared = await persistence.prepareXlsxImport(bytes);
  // The bound opener has no prepared-handle parameter. Even a backend holding
  // foreign bytes cannot replace the state captured by this persistence owner.
  const foreignBytes = (await new RuntimeMsheetFormatAdapter({formulaFunctionPacks: runtime.formulaFunctionPacks}).exportPrepared(foreign.prepared)).bytes;
  let stored = foreignBytes;
  const owner = prepared.open({load: async () => stored, save: async bytes => {stored = bytes;}}, () => {});
  try {
    expect(prepared).not.toHaveProperty("prepared");
    expect(owner.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 18});
    expect(owner.session.snapshot().history).toMatchObject({undoDepth: 0, redoDepth: 0});
    expect(owner.state).toBe("saved");
    expect(() => prepared.open({load: async () => null, save: async () => {}}, () => {})).toThrow("already been opened");
    expect((await owner.session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "=CUSTOM()+2"}]})).status).toBe("committed");
    await owner.flush();
    expect(owner.state).toBe("saved");
    expect(owner.session.snapshot().workbook.cell("sheet-1", {row: 1, col: 0})?.value).toEqual({kind: "number", value: 19});
    expect((await owner.session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 2, col: 0, input: "=A1"}]})).status).toBe("committed");
    await owner.flush();
    expect(owner.session.snapshot().workbook.cell("sheet-1", {row: 2, col: 0})?.value).toEqual({kind: "number", value: 18});
    const saved = await new RuntimeMsheetFormatAdapter({...persistence.runtime, resultAgreement: "strict"}).import(stored);
    expect(saved.document).toEqual(owner.session.snapshot().workbook.document());
  } finally {owner.dispose(); await owner.flush();}
});


it("retains edits made during XLSX staging and removes the cancelled candidate", async () => {
  const file = await fixture(), {host, repository} = await setup();
  const id = host.entry.id, create = repository.create.bind(repository);
  let release!: () => void;
  vi.spyOn(repository, "create").mockImplementationOnce(async (...args) => {
    await new Promise<void>(resolve => {release = resolve;}); return create(...args);
  });
  const opening = host.import(file);
  await vi.waitFor(() => expect(release).toBeTypeOf("function"));
  expect((await host.session.pasteText("Keep XLSX staging edit")).status).toBe("committed");
  const before = host.session.snapshot(); release();
  await expect(opening).rejects.toMatchObject({code: "workbook-changed"});
  expect(host.session.snapshot()).toBe(before);
  expect(host.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.value).toBe("Keep XLSX staging edit");
  expect(await repository.active()).toBe(id);
  expect(await repository.list()).toHaveLength(1);
});

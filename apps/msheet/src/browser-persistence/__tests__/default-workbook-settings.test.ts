import {afterEach, expect, it, vi} from "vitest";
import {IDBFactory} from "fake-indexeddb";
import {createWorkbookSession} from "@msheet/session/runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {RuntimeWorkbookXlsxAdapter} from "@msheet/workbook-xlsx/runtime";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {IndexedDbWorkbookLibrary} from "../workbook-library";
import {openWorkbookLibraryHost, type WorkbookLibraryHost} from "../workbook-library-host";
import {loadPersistedUiSettings, updatePersistedUiSettings} from "../../store/display-language-persistence";

const english = {locale: "en-US", functionLanguage: "", dateOrderPreference: "browser", decimalSeparator: "", thousandsSeparator: "", currencySymbol: ""} as const;
const french = {locale: "fr-FR", functionLanguage: "fr", dateOrderPreference: "dmy", decimalSeparator: ",", thousandsSeparator: " ", currencySymbol: "€"} as const;
const runtime = {rows: 10, cols: 5, formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
const hosts: WorkbookLibraryHost[] = [];
afterEach(async () => {
  for (const host of hosts.splice(0)) {host.dispose(); await host.flush();}
  vi.restoreAllMocks(); vi.unstubAllGlobals();
});
async function setup(extra = {}, repository = new IndexedDbWorkbookLibrary(new IDBFactory())) {
  const errors: unknown[] = [];
  const host = await openWorkbookLibraryHost(repository, {runtime, onError: error => {errors.push(error);}, ...extra});
  hosts.push(host); return {host, repository, errors};
}
const file = (name: string, bytes: Uint8Array) => ({name, size: bytes.length, lastModified: 1234, arrayBuffer: async () => new Uint8Array(bytes).buffer}) as File;
function expectBlank(host: WorkbookLibraryHost, settings: typeof english | typeof french) {
  const state = host.session.snapshot();
  expect(state.workbook.document().settings).toEqual({...settings, workbookName: null});
  expect(state.workbook.document().sheets["sheet-1"].cells).toHaveLength(0);
  expect(state.history).toMatchObject({undoDepth: 0, redoDepth: 0});
}

it("copies the live preference on first boot, create and remove-active without history", async () => {
  let settings: typeof english | typeof french = french;
  const {host, errors} = await setup({newWorkbookSettings: () => settings});
  expectBlank(host, french);
  settings = english;
  expect((await host.session.pasteText("Existing workbook")).status).toBe("committed");
  await host.create(); expectBlank(host, english);
  await host.remove((await host.list()).find(entry => entry.id !== host.entry.id)!.id);
  settings = french;
  await host.remove(host.entry.id); expectBlank(host, french);
  expect(await host.list()).toHaveLength(1); expect(errors).toEqual([]);
});

it("uses the preference for the blank fallback while preserving an unopenable stored workbook", async () => {
  const repository = new IndexedDbWorkbookLibrary(new IDBFactory());
  const broken = await repository.create(new Uint8Array([1, 2, 3]));
  await repository.setActive(broken.entry.id);
  const {host, errors} = await setup({newWorkbookSettings: () => french}, repository);
  expectBlank(host, french);
  expect(host.unopenable?.entry.id).toBe(broken.entry.id);
  expect((await repository.get(broken.entry.id)).document).toEqual(new Uint8Array([1, 2, 3]));
  expect(await host.list()).toHaveLength(2); expect(errors).toHaveLength(1);
});

it("reports a corrupt preference and still boots with default settings", async () => {
  const {host, errors} = await setup({newWorkbookSettings: () => ({...french, decimalSeparator: "1"})});
  expectBlank(host, english);
  expect(errors).toHaveLength(1);
  expect(errors[0]).toBeInstanceOf(TypeError);
  expect((errors[0] as Error).message).toBe("Invalid decimal separator.");
  expect(await host.list()).toHaveLength(1);
});

it("imports XLSX using a default changed after mount, publishing comma TEXT/FIXED results with no undo", async () => {
  const values = new Map<string, string>();
  vi.stubGlobal("localStorage", {getItem: (key: string) => values.get(key) ?? null, setItem: (key: string, value: string) => {values.set(key, value);}});
  updatePersistedUiSettings({defaultWorkbookSettings: english});
  const {host, repository, errors} = await setup({newWorkbookSettings: () => loadPersistedUiSettings().defaultWorkbookSettings});
  const source = createWorkbookSession({...runtime, settings: english}, error => {throw error;});
  let bytes: Uint8Array;
  try {
    expect((await source.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: '=TEXT(1.5,"General")'}, {row: 0, col: 1, input: '=FIXED(1.5,2,TRUE())'},
    ]})).status).toBe("committed");
    bytes = (await new RuntimeWorkbookXlsxAdapter(runtime).export(source.snapshot().workbook.document())).bytes;
  } finally {source.dispose();}
  updatePersistedUiSettings({defaultWorkbookSettings: french});
  await host.import(file("Regional.xlsx", bytes));
  const state = host.session.snapshot();
  expect(state.workbook.document().settings).toEqual({...french, workbookName: null});
  expect(state.workbook.cell("sheet-1", {row: 0, col: 0})?.value).toBe("1,5");
  expect(state.workbook.cell("sheet-1", {row: 0, col: 1})?.value).toBe("1,50");
  expect(state.workbook.document().sheets["sheet-1"].cells).toHaveLength(2);
  expect(state.history).toMatchObject({undoDepth: 0, redoDepth: 0});
  expect(await host.session.undo()).toBeNull();
  expect(host.session.snapshot()).toBe(state);
  expect(await repository.list()).toHaveLength(2); expect(errors).toEqual([]);
  await host.reloadSaved();
  expect(host.session.snapshot().workbook.settings).toEqual({...french, workbookName: null});
});

it("keeps native import, duplicate, reloadSaved, open, rename and saveAsNew document regional settings", async () => {
  const {host, errors} = await setup({newWorkbookSettings: () => french});
  const source = createWorkbookSession({...runtime, settings: english}, error => {throw error;});
  let bytes: Uint8Array;
  try {
    bytes = (await new RuntimeMsheetFormatAdapter(runtime).export(source.snapshot().workbook.document())).bytes;
  } finally {source.dispose();}
  expect(await host.import(file("English.msheet", bytes))).toEqual([]);
  expectBlank(host, english);
  const original = host.entry.id;
  await host.duplicate(original, "Copy");
  expect(host.session.snapshot().workbook.settings).toEqual({...english, workbookName: "Copy"});
  await host.reloadSaved();
  expect(host.session.snapshot().workbook.settings).toEqual({...english, workbookName: "Copy"});
  await host.rename(host.entry.id, "Renamed");
  await host.flush();
  expect(host.session.snapshot().workbook.settings).toEqual({...english, workbookName: "Renamed"});
  await host.saveAsNew();
  expect(host.session.snapshot().workbook.settings).toEqual({...english, workbookName: "Renamed"});
  await host.open(original); expectBlank(host, english);
  expect(await host.list()).toHaveLength(4); expect(errors).toEqual([]);
});

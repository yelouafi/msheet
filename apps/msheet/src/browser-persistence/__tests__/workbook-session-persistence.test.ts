import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {expect, it, vi} from "vitest";
import {openPersistedWorkbookSession, type WorkbookPersistenceState} from "../workbook-session-persistence";
import type {BrowserPersistenceBackend} from "../backend";
import type {PivotComputationOutput} from "@msheet/pivot";

it("coalesces delayed host exports, retries failures and finishes captured saves after disposal", async () => {
  const backend = {load: async () => null, save: vi.fn(async (_raw: Uint8Array) => {})};
  const jobs: {resolve(bytes: Uint8Array): void; reject(error: unknown): void}[] = [];
  const exportDocument = vi.fn(() => new Promise<Uint8Array>((resolve, reject) => jobs.push({resolve, reject})));
  const onError = vi.fn(), states: WorkbookPersistenceState[] = [];
  const owner = await openPersistedWorkbookSession({backend, runtime: {}, exportDocument, onError, onState: state => states.push(state)});
  const edit = (input: string) => owner.session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input}]});
  await edit("1"); await edit("2");
  expect(jobs).toHaveLength(1);
  jobs[0].resolve(new TextEncoder().encode("superseded"));
  await vi.waitFor(() => expect(jobs).toHaveLength(2));
  expect(backend.save).not.toHaveBeenCalled();
  jobs[1].reject(Error("Worker failed")); await owner.flush();
  expect(states.at(-1)).toBe("error"); expect(onError).toHaveBeenCalledOnce();
  owner.retry(); expect(jobs).toHaveLength(3);
  owner.dispose(); jobs[2].resolve(new TextEncoder().encode("latest"));
  await owner.flush(); expect(backend.save).toHaveBeenCalledExactlyOnceWith(new TextEncoder().encode("latest"), undefined);
  expect(exportDocument.mock.calls).toHaveLength(3);
});

function fixture(save?: BrowserPersistenceBackend["save"]) {
  let raw: Uint8Array | null = null;
  const backend = {load: vi.fn(async () => raw), save: vi.fn(save ?? (async value => {raw = value;}))};
  const onError = vi.fn(), states: WorkbookPersistenceState[] = [];
  const open = () => openPersistedWorkbookSession({backend, runtime: {}, onError, onState: state => states.push(state)});
  return {backend, open, states, onError};
}

it("owns separate executors across replacement and cancels the previous session's pending work", async () => {
  const pools: {execute: ReturnType<typeof vi.fn>; dispose: ReturnType<typeof vi.fn>; cancel: ReturnType<typeof vi.fn>}[] = [];
  const persistence = await openPersistedWorkbookSession({backend: {load: async () => null, save: async () => {}}, runtime: {}, onError: vi.fn(), onState: () => {},
    createPivotExecutor: () => {
      const cancel = vi.fn(), dispose = vi.fn(), execute = vi.fn(() => ({result: new Promise<PivotComputationOutput>(() => {}), cancel}));
      const pool = {execute, dispose, cancel}; pools.push(pool); return pool;
    }});
  const previous = persistence.session;
  await previous.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}]});
  const document = previous.snapshot().workbook.document();
  const pending = previous.execute({kind: "pivot.createOnNewSheet", name: "Report", sheetName: "Report",
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["amount"]},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}});
  await vi.waitFor(() => expect(pools[0].execute).toHaveBeenCalledOnce());
  const replacement = persistence.replaceDocument(document);
  expect(await pending).toMatchObject({status: "rejected", code: "disposed"});
  expect(replacement).not.toBe(previous); expect(pools).toHaveLength(2);
  expect(pools[0].cancel).toHaveBeenCalledOnce(); expect(pools[0].dispose).toHaveBeenCalledOnce();
  expect(pools[1].dispose).not.toHaveBeenCalled();
  persistence.dispose(); persistence.dispose();
  expect(pools[1].dispose).toHaveBeenCalledOnce(); await persistence.flush();
});

it("releases a failed replacement's executor while preserving the current session", async () => {
  const disposals: ReturnType<typeof vi.fn>[] = [], onError = vi.fn();
  const persistence = await openPersistedWorkbookSession({backend: {load: async () => null, save: async () => {}}, runtime: {}, onError, onState: () => {},
    createPivotExecutor: () => {
      const dispose = vi.fn(); disposals.push(dispose);
      return {execute() {throw new Error("Unexpected computation");}, dispose};
    }});
  const previous = persistence.session;
  expect(() => persistence.replaceDocument({} as never)).toThrow();
  expect(persistence.session).toBe(previous);
  expect(disposals[0]).not.toHaveBeenCalled(); expect(disposals[1]).toHaveBeenCalledOnce();
  disposals[0].mockImplementation(() => {throw new Error("Cleanup failed");});
  const replacement = persistence.replaceDocument(previous.snapshot().workbook.document());
  expect(persistence.session).toBe(replacement); expect(onError).toHaveBeenCalledOnce();
  persistence.dispose(); await persistence.flush();
});
it("reloads native committed content and ignores selection and edit drafts", async () => {
  const f = fixture(), first = await f.open();
  first.session.navigate("down"); first.session.beginEdit("draft"); first.session.cancelEdit();
  await first.flush(); expect(f.backend.save).not.toHaveBeenCalled();
  await first.session.pasteText("42\t=1+2"); await first.flush();
  expect(f.states.at(-1)).toBe("saved"); first.dispose();
  const second = await f.open();
  expect(second.session.snapshot().workbook.cell("sheet-1", {row: 1, col: 0})?.value).toEqual({kind: "number", value: 42});
  expect(second.session.snapshot().workbook.cell("sheet-1", {row: 1, col: 1})?.value).toEqual({kind: "number", value: 3});
  expect(second.session.snapshot().history.undoDepth).toBe(0);
  second.dispose();
});
it("serializes overlapping writes and saves the latest revision last", async () => {
  let release!: () => void;
  const saved: Uint8Array[] = [];
  const f = fixture(async raw => {saved.push(raw); if (saved.length === 1) await new Promise<void>(resolve => {release = resolve;});});
  const persistence = await f.open();
  await persistence.session.pasteText("1");
  await vi.waitFor(() => expect(saved).toHaveLength(1));
  await persistence.session.pasteText("2"); await persistence.session.pasteText("3");
  expect(saved).toHaveLength(1); expect(f.states).not.toContain("saved");
  release(); await persistence.flush();
  expect(saved).toHaveLength(2); expect(f.states.at(-1)).toBe("saved");
  const latest = await openPersistedWorkbookSession({backend: {load: async () => saved[1], save: async () => {}}, runtime: {}, onError: f.onError, onState: () => {}});
  expect(latest.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 3});
  latest.dispose(); persistence.dispose();
});
it("reports save failure without rejecting edits and recovers on the next commit", async () => {
  const f = fixture(); f.backend.save.mockRejectedValueOnce(new Error("quota"));
  const persistence = await f.open();
  expect((await persistence.session.pasteText("1")).status).toBe("committed"); await persistence.flush();
  expect(f.states.at(-1)).toBe("error"); expect(f.onError).toHaveBeenCalledOnce();
  await persistence.session.pasteText("2"); await persistence.flush();
  expect(f.states.at(-1)).toBe("saved"); persistence.dispose();
});
it("fails startup on unreadable or invalid records without writing anything", async () => {
  const f = fixture(); f.backend.load.mockRejectedValueOnce(new Error("read failed"));
  await expect(f.open()).rejects.toThrow("read failed");
  f.backend.load.mockResolvedValueOnce(new TextEncoder().encode("{broken"));
  await expect(f.open()).rejects.toThrow();
  expect(f.backend.save).not.toHaveBeenCalled();
});
it("finishes captured saves after disposal without late UI notifications", async () => {
  let release!: () => void;
  const f = fixture(async () => new Promise<void>(resolve => {release = resolve;}));
  const persistence = await f.open(); await persistence.session.pasteText("1");
  await vi.waitFor(() => expect(f.backend.save).toHaveBeenCalledOnce());
  persistence.dispose(); const states = [...f.states]; release(); await persistence.flush();
  expect(f.states).toEqual(states); persistence.dispose();
});
it("retries the current committed workbook without creating history or duplicate saves", async () => {
  const f = fixture(); f.backend.save.mockRejectedValueOnce(new Error("quota"));
  const persistence = await f.open();
  await persistence.session.pasteText("42"); await persistence.flush();
  const snapshot = persistence.session.snapshot();
  persistence.retry(); persistence.retry(); await persistence.flush();
  expect(f.backend.save).toHaveBeenCalledTimes(2);
  expect(f.states.at(-1)).toBe("saved");
  expect(persistence.session.snapshot()).toBe(snapshot);
  persistence.retry(); await persistence.flush();
  expect(f.backend.save).toHaveBeenCalledTimes(2);
  persistence.dispose(); persistence.retry();
  expect(f.backend.save).toHaveBeenCalledTimes(2);
});
it("keeps draining saves when host notification callbacks throw", async () => {
  let writes = 0;
  const persistence = await openPersistedWorkbookSession({
    backend: {load: async () => null, save: async () => {writes++; if (writes === 1) throw Error("quota");}},
    runtime: {}, onError: () => {throw Error("reporting");}, onState: () => {throw Error("view");},
  });
  await persistence.session.pasteText("1"); await persistence.flush();
  persistence.retry(); await persistence.flush();
  expect(writes).toBe(2);
  await persistence.session.pasteText("2"); await persistence.flush();
  expect(writes).toBe(3); persistence.dispose();
});

it("atomically replaces the session and saves the new document after old in-flight writes", async () => {
  let release!: () => void;
  const saved: Uint8Array[] = [];
  const f = fixture(async raw => {saved.push(raw); if (saved.length === 1) await new Promise<void>(resolve => {release = resolve;});});
  const persistence = await f.open(); await persistence.session.pasteText("old");
  await vi.waitFor(() => expect(saved).toHaveLength(1));
  await persistence.session.pasteText("superseded");
  const source = await fixture().open(); await source.session.pasteText("new");
  const document = source.session.snapshot().workbook.document(), old = persistence.session;
  const replacement = persistence.replaceDocument(document);
  expect(persistence.session).toBe(replacement); expect(replacement).not.toBe(old);
  expect(replacement.snapshot().history.undoDepth).toBe(0);
  expect(replacement.snapshot().workbook.document()).toEqual(document);
  release(); await persistence.flush(); expect(saved).toHaveLength(2);
  const restored = await openPersistedWorkbookSession({backend: {load: async () => saved.at(-1)!, save: async () => {}}, runtime: {}, onError: () => {}, onState: () => {}});
  expect(restored.session.snapshot().workbook.document()).toEqual(document);
  restored.dispose(); source.dispose(); persistence.dispose();
});
it("retains the live session and save record if replacement validation fails", async () => {
  const f = fixture(), persistence = await f.open(); await persistence.session.pasteText("42"); await persistence.flush();
  const session = persistence.session, before = session.snapshot(), writes = f.backend.save.mock.calls.length;
  expect(() => persistence.replaceDocument({} as never)).toThrow();
  expect(persistence.session).toBe(session); expect(session.snapshot()).toBe(before);
  await persistence.flush(); expect(f.backend.save).toHaveBeenCalledTimes(writes); persistence.dispose();
});

it("keeps an opened workbook live when its initial save fails and retries that version", async () => {
  const f = fixture(), persistence = await f.open(); await persistence.session.pasteText("old"); await persistence.flush();
  const source = await fixture().open(); await source.session.pasteText("opened");
  const document = source.session.snapshot().workbook.document();
  f.backend.save.mockRejectedValueOnce(new Error("quota"));
  const replacement = persistence.replaceDocument(document); await persistence.flush();
  expect(f.states.at(-1)).toBe("error"); expect(persistence.session).toBe(replacement);
  expect(replacement.snapshot().workbook.document()).toEqual(document);
  const before = replacement.snapshot(); persistence.retry(); await persistence.flush();
  expect(f.states.at(-1)).toBe("saved"); expect(replacement.snapshot()).toBe(before);
  const reloaded = await f.open(); expect(reloaded.session.snapshot().workbook.document()).toEqual(document);
  reloaded.dispose(); source.dispose(); persistence.dispose();
});
it("saves only the latest replacement behind an old storage write", async () => {
  let release!: () => void;
  const writes: Uint8Array[] = [];
  const f = fixture(async raw => {writes.push(raw); if (writes.length === 1) await new Promise<void>(resolve => {release = resolve;});});
  const persistence = await f.open(); await persistence.session.pasteText("old"); await vi.waitFor(() => expect(writes).toHaveLength(1));
  const source = await fixture().open(); await source.session.pasteText("first");
  persistence.replaceDocument(source.session.snapshot().workbook.document());
  await source.session.pasteText("last"); const document = source.session.snapshot().workbook.document();
  persistence.replaceDocument(document); release(); await persistence.flush();
  expect(writes).toHaveLength(2);
  const reloaded = await openPersistedWorkbookSession({backend: {load: async () => writes[1], save: async () => {}}, runtime: {}, onError: () => {}, onState: () => {}});
  expect(reloaded.session.snapshot().workbook.document()).toEqual(document);
  reloaded.dispose(); source.dispose(); persistence.dispose();
});
it("keeps saving visible while a submitted command outlives the previous revision's save", async () => {
  const states: WorkbookPersistenceState[] = [], backend = {load: async () => null, save: vi.fn(async () => {})};
  let finishExport!: (bytes: Uint8Array) => void;
  const execute = vi.fn(() => ({result: new Promise<PivotComputationOutput>(() => {}), cancel: vi.fn()}));
  const owner = await openPersistedWorkbookSession({backend, runtime: {}, onError: vi.fn(), onState: state => states.push(state),
    exportDocument: () => new Promise(resolve => {finishExport = resolve;}),
    createPivotExecutor: () => ({execute, dispose: vi.fn()})});
  await owner.session.pasteText("Amount\n3");
  const startPivot = () => owner.session.execute({kind: "pivot.createOnNewSheet", name: "Report", sheetName: "Report",
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["amount"]},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}});
  const pending = startPivot();
  await vi.waitFor(() => expect(execute).toHaveBeenCalledOnce());
  finishExport(new TextEncoder().encode("previous committed revision")); await owner.flush();
  expect(backend.save).toHaveBeenCalledOnce(); expect(states.at(-1)).toBe("saving");
  expect(states).not.toContain("saved");
  owner.session.cancelPendingCommands();
  expect(await pending).toMatchObject({status: "rejected", code: "canceled"});
  expect(states.at(-1)).toBe("saved");
  const next = startPivot();
  await vi.waitFor(() => expect(execute).toHaveBeenCalledTimes(2));
  expect(states.at(-1)).toBe("saving");
  owner.session.cancelPendingCommands();
  expect(await next).toMatchObject({status: "rejected", code: "canceled"});
  expect(states.at(-1)).toBe("saved");
  expect(backend.save).toHaveBeenCalledOnce(); owner.dispose();
});


it("creates a blank workbook with fresh history behind an old in-flight save", async () => {
  let release!: () => void, saved: Uint8Array | null = null;
  const writes: Uint8Array[] = [];
  const backend = {load: async () => saved, save: async (raw: Uint8Array) => {
    writes.push(raw); if (writes.length === 1) await new Promise<void>(resolve => {release = resolve;}); saved = raw;
  }};
  const options = {backend, runtime: {rows: 20, cols: 10}, onError: vi.fn(), onState: vi.fn()};
  const owner = await openPersistedWorkbookSession(options), previous = owner.session;
  await previous.pasteText("42\t=1+2"); await previous.createSheet("Other");
  await vi.waitFor(() => expect(writes).toHaveLength(1));
  const replacement = owner.createNewWorkbook();
  expect(replacement).not.toBe(previous); expect(owner.session).toBe(replacement);
  expect(replacement.snapshot()).toMatchObject({activeSheetId: "sheet-1", history: {undoDepth: 0, redoDepth: 0}, editing: null});
  expect(replacement.snapshot().workbook.sheets).toHaveLength(1);
  expect(replacement.snapshot().workbook.document().sheets["sheet-1"].cells).toEqual([]);
  expect(() => previous.beginEdit("late")).toThrow("disposed");
  release(); await owner.flush(); expect(writes).toHaveLength(2);
  const document = replacement.snapshot().workbook.document(); owner.dispose();
  const restored = await openPersistedWorkbookSession(options);
  expect(restored.session.snapshot().workbook.document()).toEqual(document);
  expect(options.onError).not.toHaveBeenCalled(); restored.dispose();
});

it("keeps the current workbook when creating its replacement host fails", async () => {
  let fail = false;
  const owner = await openPersistedWorkbookSession({backend: {load: async () => null, save: async () => {}}, runtime: {},
    onError: vi.fn(), onState: vi.fn(), createPivotExecutor: () => {
      if (fail) throw Error("Unavailable worker pool");
      return {execute: vi.fn(), dispose: vi.fn()};
    }});
  await owner.session.pasteText("keep"); const previous = owner.session, before = previous.snapshot();
  fail = true; expect(() => owner.createNewWorkbook()).toThrow("Unavailable worker pool");
  expect(owner.session).toBe(previous); expect(previous.snapshot()).toBe(before);
  expect(() => owner.replaceDocument(undefined as never)).toThrow("Expected a workbook document");
  expect(owner.session).toBe(previous); owner.dispose(); await owner.flush();
});

it("keeps an edit committed after export exceeds the document cap and saves it on retry", async () => {
  let limited = true;
  const saved: Uint8Array[] = [], errors: unknown[] = [], states: WorkbookPersistenceState[] = [];
  const owner = await openPersistedWorkbookSession({backend: {load: async () => null, save: async bytes => {saved.push(bytes);}},
    runtime: {}, onError: error => errors.push(error), onState: state => states.push(state),
    exportDocument: async document => (await new RuntimeMsheetFormatAdapter(limited ? {maxDocumentBytes: 1} : {}).export(document)).bytes});
  try {
    expect((await owner.session.pasteText("42")).status).toBe("committed");
    const committed = owner.session.snapshot();
    await owner.flush();
    expect(owner.state).toBe("error");
    expect(states.at(-1)).toBe("error");
    expect(errors).toHaveLength(1);
    expect(errors[0]).toMatchObject({code: "too-large"});
    expect(saved).toHaveLength(0);
    expect(owner.session.snapshot()).toBe(committed);
    expect(committed.workbook.cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 42});
    expect(committed.history.undoDepth).toBe(1);
    limited = false; owner.retry(); await owner.flush();
    expect(owner.state).toBe("saved");
    expect(states.at(-1)).toBe("saved");
    expect(saved).toHaveLength(1);
    expect((await new RuntimeMsheetFormatAdapter({}).import(saved[0])).document).toEqual(committed.workbook.document());
    expect(owner.session.snapshot()).toBe(committed);
    expect(errors).toHaveLength(1);
  } finally {owner.dispose(); await owner.flush();}
});
it("keeps palette Apply committed after autosave failure and retries the exact native palette without extra history", async () => {
  const {OFFICE_COLOR_THEME} = await import("@msheet/core/colors");
  const {createWorkbookColorThemeEditor} = await import("@msheet/session/runtime");
  let failing = true;
  const saved: Uint8Array[] = [], errors: string[] = [], states: WorkbookPersistenceState[] = [];
  const persistence = await openPersistedWorkbookSession({runtime: {},
    backend: {load: async () => null, save: async bytes => {if (failing) throw Error("quota"); saved.push(bytes);}},
    onError: error => errors.push(String(error)), onState: state => states.push(state)});
  const editor = createWorkbookColorThemeEditor(persistence.session);
  const palette = {colors: {...OFFICE_COLOR_THEME.colors, dk1: "#cc0000", accent1: "#123456"}};
  expect((await editor.apply(palette)).status).toBe("committed");
  const committed = persistence.session.snapshot(); await persistence.flush();
  expect(states.at(-1)).toBe("error"); expect(errors).toEqual(["Error: quota"]); expect(saved).toHaveLength(0);
  expect(persistence.session.snapshot()).toBe(committed);
  expect(committed.workbook.colorTheme).toEqual(palette); expect(committed.history).toEqual({undoDepth: 1, redoDepth: 0});
  failing = false; persistence.retry(); await persistence.flush();
  expect(states.at(-1)).toBe("saved"); expect(saved).toHaveLength(1);
  expect(persistence.session.snapshot()).toBe(committed);
  const document = (await new RuntimeMsheetFormatAdapter({}).import(saved[0])).document;
  expect(document.colorTheme).toEqual(palette); expect(document.defaultTextColor).toEqual({kind: "theme", slot: "dk1"});
  expect(document.sheets["sheet-1"].cells).toHaveLength(0);
  editor.dispose(); persistence.dispose();
});

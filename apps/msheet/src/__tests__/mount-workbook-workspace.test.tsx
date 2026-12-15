// @vitest-environment jsdom
import {installIndexedDb} from "../browser-persistence/__tests__/indexeddb-test-storage";
import {afterEach, beforeEach, expect, it, vi} from "vitest";
import type {ReactElement} from "react";
import type {Root} from "react-dom/client";
import type {WorkbookSession} from "@msheet/session/runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {exportRuntimeMsheet} from "@msheet/msheet-format/runtime-export";
import {activeStoredWorkbook} from "./workbook-library-test-storage";
import {mountWorkbookWorkspace} from "../mount-workbook-workspace";
import type {NativeExportRequest} from "../workers/native-export-transfer";
import {cleanup, render as renderUi} from "@testing-library/react";
import {WorkbookWorkspace} from "../ui/WorkbookWorkspace";
import {mockGridLayout} from "../ui/__tests__/grid-canvas-dom-test-harness";

beforeEach(() => {const encoder = new TextEncoder(); vi.stubGlobal("TextEncoder", class {encode(value?: string) {return new Uint8Array(encoder.encode(value));}});});

let unmount: (() => void) | undefined;
afterEach(() => {cleanup(); unmount?.(); unmount = undefined; localStorage.clear(); vi.unstubAllGlobals(); vi.restoreAllMocks();});
it("drains captured saves before disposing the workspace's reused export worker", async () => {
  const workers: FakeWorker[] = [];
  class FakeWorker {
    onmessage: ((event: MessageEvent) => void) | null = null;
    onerror = null; onmessageerror = null;
    terminate = vi.fn();
    postMessage = vi.fn<(request: NativeExportRequest) => void>();
    constructor(_url: URL, options: WorkerOptions) {if (options.name === "msheet-native-export") workers.push(this);}
    async finish(index: number) {
      const request = this.postMessage.mock.calls[index][0];
      if (request.kind !== undefined) throw Error("Expected a small document transfer.");
      const {bytes} = await exportRuntimeMsheet(request.document);
      // A real worker transfer creates the typed array in the receiving realm.
      this.onmessage!({data: {id: request.id, status: "exported", bytes: new Uint8Array(bytes)}} as MessageEvent);
    }
  }
  vi.stubGlobal("Worker", FakeWorker); installIndexedDb();
  const render = vi.fn(), root = {render, unmount: vi.fn()} as unknown as Root;
  unmount = await mountWorkbookWorkspace(root);
  const tree = render.mock.calls[0][0] as ReactElement<{children: ReactElement<{children: ReactElement<{session: WorkbookSession}>}>}>;
  const session = tree.props.children.props.children.props.session;
  expect(workers).toHaveLength(0);
  expect((await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "1"}]})).status).toBe("committed");
  expect(workers).toHaveLength(1); expect(workers[0].postMessage).toHaveBeenCalledOnce();
  expect((await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "2"}]})).status).toBe("committed");
  unmount(); unmount(); expect(root.unmount).toHaveBeenCalledOnce();
  expect(workers[0].terminate).not.toHaveBeenCalled();
  await workers[0].finish(0);
  await vi.waitFor(() => expect(workers[0].postMessage).toHaveBeenCalledTimes(2));
  expect(workers[0].terminate).not.toHaveBeenCalled();
  await workers[0].finish(1);
  await vi.waitFor(() => expect(workers[0].terminate).toHaveBeenCalledOnce());
  expect(workers).toHaveLength(1);
  const saved = await new RuntimeMsheetFormatAdapter({}).import((await activeStoredWorkbook()).document);
  expect(saved.document.sheets["sheet-1"].cells).toMatchObject([{row: 0, col: 0, data: {content: {input: "2"}}}]);
});

it("starts with no current save even when obsolete recovery records are corrupt", async () => {
  installIndexedDb();
  vi.stubGlobal("Worker", undefined);
  // jsdom's host TextEncoder creates Node-realm byte arrays; browser encoding
  // creates arrays in the same realm as the native adapter.
  const encoder = new TextEncoder();
  vi.stubGlobal("TextEncoder", class {encode(value?: string) {return new Uint8Array(encoder.encode(value));}});
  localStorage.setItem("msheet-data", "{obsolete");
  localStorage.setItem("msheet-data-recovery-authoritative", "1");
  const render = vi.fn(), root = {render, unmount: vi.fn()} as unknown as Root;
  unmount = await mountWorkbookWorkspace(root);
  const tree = render.mock.calls[0][0] as ReactElement<{children: ReactElement<{children: ReactElement<{session: WorkbookSession}>}>}>;
  const session = tree.props.children.props.children.props.session;
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})).toBeUndefined();
  expect((await activeStoredWorkbook()).entry.name).toBeNull();
  expect((await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=1+2"}]})).status).toBe("committed");
  await vi.waitFor(async () => expect((await new RuntimeMsheetFormatAdapter({}).import((await activeStoredWorkbook()).document)).document.sheets["sheet-1"].cells).toHaveLength(1));
  unmount(); unmount = undefined;
  render.mockClear();
  unmount = await mountWorkbookWorkspace(root);
  const reopened = render.mock.calls[0][0] as typeof tree;
  expect(reopened.props.children.props.children.props.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 3});
  expect(localStorage.getItem("msheet-data")).toBe("{obsolete");
});

it("flushes local navigation on page lifecycle events without content saves or unload warnings", async () => {
  installIndexedDb(); vi.stubGlobal("Worker", undefined);
  const render = vi.fn(), root = {render, unmount: vi.fn()} as unknown as Root;
  unmount = await mountWorkbookWorkspace(root);
  const tree = render.mock.calls[0][0] as ReactElement<{children: ReactElement<{children: ReactElement<{session: WorkbookSession; workbookId: string}>}>}>;
  const {session,workbookId} = tree.props.children.props.children.props;
  const key = `msheet-working-position:${workbookId}`, before = await activeStoredWorkbook(), snapshot = session.snapshot();
  session.goTo("M80"); window.dispatchEvent(new Event("pagehide"));
  expect(JSON.parse(localStorage.getItem(key)!).navigation.selections['sheet-1'].activeCell).toEqual({row:79,col:12});
  session.goTo("D5"); vi.spyOn(document,"visibilityState","get").mockReturnValue("hidden");
  document.dispatchEvent(new Event("visibilitychange"));
  expect(JSON.parse(localStorage.getItem(key)!).navigation.selections['sheet-1'].activeCell).toEqual({row:4,col:3});
  session.goTo("B3"); const unload = new Event("beforeunload",{cancelable:true}); window.dispatchEvent(unload);
  expect(unload.defaultPrevented).toBe(false);
  expect(JSON.parse(localStorage.getItem(key)!).navigation.selections['sheet-1'].activeCell).toEqual({row:2,col:1});
  expect(session.snapshot().workbook).toBe(snapshot.workbook); expect(session.snapshot().history).toEqual(snapshot.history);
  expect(await activeStoredWorkbook()).toEqual(before);
  unmount(); unmount = undefined; const saved = localStorage.getItem(key);
  expect(()=>window.dispatchEvent(new Event("pagehide"))).not.toThrow();
  expect(localStorage.getItem(key)).toBe(saved);
});

async function libraryWorkspace() {
  installIndexedDb(); vi.stubGlobal("Worker", undefined);
  const render = vi.fn(), root = {render, unmount: vi.fn()} as unknown as Root;
  unmount = await mountWorkbookWorkspace(root);
  type Props = import("react").ComponentProps<typeof import("../ui/WorkbookWorkspace").WorkbookWorkspace>;
  const props = () => (render.mock.calls.at(-1)![0] as ReactElement<{children: ReactElement<{children: ReactElement<Props>}>}>).props.children.props.children.props;
  const frameProps = () => (render.mock.calls.at(-1)![0] as ReactElement<{children: ReactElement<import("react").ComponentProps<typeof import("../ui/WorkbookWorkspaceFrame").WorkbookWorkspaceFrame>>}>).props.children.props;
  const {IndexedDbWorkbookLibrary} = await import("../browser-persistence/workbook-library");
  const repository = new IndexedDbWorkbookLibrary(indexedDB);
  const blank = (await repository.list())[0];
  const bytes = (await repository.get(blank.id)).document;
  const file = (name = "Plan.msheet", size = 123, lastModified = 456) => ({name, size, lastModified, arrayBuffer: async () => new Uint8Array(bytes).buffer}) as File;
  return {props, frameProps, repository, blank, file};
}

it("opens the exact saved id without importing, including when already current", async () => {
  const {props, repository, blank, file} = await libraryWorkspace();
  await props().onOpenFile!(file(), async () => {throw Error("Unexpected match");});
  const imported = await activeStoredWorkbook();
  await props().library!.open(blank.id);
  let prompt: import("../ui/WorkbookReopenDialog").WorkbookReopenPrompt | undefined;
  await props().onOpenFile!(file(), async value => {prompt = value; return "open";});
  expect(prompt).toMatchObject({exact: true, fileName: "Plan.msheet", entry: {id: imported.entry.id}});
  expect(await repository.list()).toHaveLength(2); expect(await repository.active()).toBe(imported.entry.id);
  const session = props().session;
  await props().onOpenFile!(file(), async () => "open");
  expect(props().session).toBe(session); expect(await repository.list()).toHaveLength(2);
});

it.each([[124, 456], [123, 457]])("keeps both for changed fingerprint %s/%s and takes the latest case-insensitive name match", async (size, lastModified) => {
  const {props, repository, file} = await libraryWorkspace();
  await props().onOpenFile!(file(), async () => "cancel"); const first = (await activeStoredWorkbook()).entry;
  let prompt: import("../ui/WorkbookReopenDialog").WorkbookReopenPrompt | undefined;
  await props().onOpenFile!(file("plan.msheet", size, lastModified), async value => {prompt = value; return "both";});
  expect(prompt).toMatchObject({exact: false, entry: {id: first.id}});
  const second = (await activeStoredWorkbook()).entry;
  vi.spyOn(Date, "now").mockReturnValue(3_000_000_000_000);
  await repository.save(first.id, 1, (await repository.get(first.id)).document);
  await props().onOpenFile!(file(), async value => {prompt = value; return "cancel";});
  expect(prompt?.entry.id).toBe(first.id);
  const entries = await repository.list(); expect(entries).toHaveLength(3);
  expect(entries.filter(entry => entry.fileName?.toLowerCase() === "plan.msheet")).toHaveLength(2);
  expect(await repository.active()).toBe(second.id);
});

it("uses fileName for entries without source and cancels without any import or new notice", async () => {
  const {props, repository, blank, file} = await libraryWorkspace();
  const bytes = (await repository.get(blank.id)).document;
  const existing = await repository.create(bytes, null, "PLAN.msheet");
  const before = await repository.list(), session = props().session;
  let prompt: import("../ui/WorkbookReopenDialog").WorkbookReopenPrompt | undefined;
  await props().onOpenFile!(file(), async value => {prompt = value; return "cancel";});
  expect(prompt).toMatchObject({exact: false, entry: {id: existing.entry.id, source: null}});
  expect(await repository.list()).toEqual(before); expect(await repository.list()).toHaveLength(2);
  expect(props().session).toBe(session); expect(props().fileNotice).toBeUndefined();
});

it("replaces a known file, adopts its new id, and keeps the browser-copy notice", async () => {
  const {props, repository, file} = await libraryWorkspace();
  await props().onOpenFile!(file(), async () => "cancel"); const old = (await activeStoredWorkbook()).entry;
  props().session.goTo("B3"); window.dispatchEvent(new Event("pagehide"));
  expect(localStorage.getItem(`msheet-working-position:${old.id}`)).not.toBeNull();
  localStorage.setItem(`msheet-split-pane-preferences:${old.id}`, "saved preference");
  await props().onOpenFile!(file(), async () => "replace");
  const entries = await repository.list(); expect(entries).toHaveLength(2);
  expect(entries.filter(entry => entry.fileName === "Plan.msheet")).toEqual([(await activeStoredWorkbook()).entry]);
  expect(await repository.active()).not.toBe(old.id);
  expect(localStorage.getItem(`msheet-working-position:${old.id}`)).toBeNull();
  expect(localStorage.getItem(`msheet-split-pane-preferences:${old.id}`)).toBeNull();
  expect(props().fileNotice).toEqual({fileName: "Plan.msheet", operation: "open", diagnostics: []});
});

it("flushes a pending edit of the current imported workbook before matching, so Replace sees its saved version", async () => {
  const {props, repository, file} = await libraryWorkspace();
  await props().onOpenFile!(file(), async () => "both"); const old = (await activeStoredWorkbook()).entry;
  expect((await props().session.pasteText("Browser edit")).status).toBe("committed");
  let prompt: import("../ui/WorkbookReopenDialog").WorkbookReopenPrompt | undefined;
  await props().onOpenFile!(file(), async value => {prompt = value; return "replace";});
  expect(prompt).toMatchObject({exact: true, entry: {id: old.id, version: 2}});
  const entries = await repository.list(); expect(entries).toHaveLength(2);
  expect(entries.filter(entry => entry.id === old.id)).toEqual([]);
  expect(entries.filter(entry => entry.fileName === "Plan.msheet")).toEqual([(await activeStoredWorkbook()).entry]);
  expect(props().fileNotice).toEqual({fileName: "Plan.msheet", operation: "open", diagnostics: []});
});

it("keeps a copy edited in another repository while the chooser is open and renders the replacement error", async () => {
  const {props, repository, file} = await libraryWorkspace();
  vi.spyOn(console, "error").mockImplementation(() => {});
  await props().onOpenFile!(file(), async () => "cancel"); const old = await activeStoredWorkbook();
  await props().onOpenFile!(file(), async prompt => {
    expect(prompt.entry).toMatchObject({id: old.entry.id, version: 1});
    const {IndexedDbWorkbookLibrary} = await import("../browser-persistence/workbook-library");
    const {createWorkbookSession} = await import("@msheet/session/runtime");
    const other = new IndexedDbWorkbookLibrary(indexedDB), edit = createWorkbookSession({}, () => {});
    try {
      expect((await edit.pasteText("Other tab edit")).status).toBe("committed");
      const {bytes} = await new RuntimeMsheetFormatAdapter({}).export(edit.snapshot().workbook.document());
      await other.save(old.entry.id, old.entry.version, bytes);
    } finally {edit.dispose();}
    return "replace";
  });
  expect(await repository.list()).toHaveLength(3); expect(await repository.active()).not.toBe(old.entry.id);
  expect(props().fileNotice).toEqual({fileName: "Plan.msheet", operation: "open", diagnostics: [], replacementRemovalFailed: true});
  expect((await repository.get(old.entry.id)).entry.version).toBe(2);
  const edited = await new RuntimeMsheetFormatAdapter({}).import((await repository.get(old.entry.id)).document);
  expect(edited.document.sheets["sheet-1"].cells).toMatchObject([{row: 0, col: 0, data: {content: {input: "Other tab edit"}}}]);
  expect(edited.document.sheets["sheet-1"].cells).toHaveLength(1);
  expect(props().session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})).toBeUndefined();
  mockGridLayout();
  const view = renderUi(<WorkbookWorkspace {...props()} displayLanguage="en" viewport={{width: 1200, height: 800, scrollLeft: 0, scrollTop: 0}} />);
  expect(view.getAllByTestId("workbook-replacement-error")).toHaveLength(1);
  expect(view.getByTestId("workbook-replacement-error").textContent).toContain("The file was opened, but the previous saved copy could not be removed.");
});

it("replaces missing old document bytes using the chooser metadata", async () => {
  const {props, repository, file} = await libraryWorkspace();
  await props().onOpenFile!(file(), async () => "cancel"); const old = (await activeStoredWorkbook()).entry;
  const {LIBRARY_DATABASE_NAME, LIBRARY_DATABASE_VERSION} = await import("../browser-persistence/workbook-library");
  const db = await new Promise<IDBDatabase>(resolve => {const request = indexedDB.open(LIBRARY_DATABASE_NAME, LIBRARY_DATABASE_VERSION); request.onsuccess = () => resolve(request.result);});
  try {
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction("documents", "readwrite"); tx.objectStore("documents").delete(old.id);
      tx.oncomplete = () => resolve(); tx.onabort = tx.onerror = () => reject(tx.error);
    });
  } finally {db.close();}
  expect(await repository.list()).toHaveLength(2);
  await props().onOpenFile!(file(), async () => "replace");
  const entries = await repository.list(); expect(entries).toHaveLength(2);
  expect(entries.filter(entry => entry.id === old.id)).toEqual([]);
  expect(entries.filter(entry => entry.fileName === "Plan.msheet")).toEqual([(await activeStoredWorkbook()).entry]);
  expect(props().workbookId).toBe(await repository.active());
  expect(props().fileNotice).toEqual({fileName: "Plan.msheet", operation: "open", diagnostics: []});
});

it("renders the incoming XLSX diagnostic and browser-copy sentence through Replace", async () => {
  const {props, repository} = await libraryWorkspace();
  const {writeXlsx} = await import("@msheet/xlsx");
  const bytes = await writeXlsx({dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: true,
    styles: [{}], differentialStyles: [{alignment: {horizontal: "centerContinuous"}, font: {bold: true}}],
    sheets: [{name: "Alignment", visibility: "visible", showGridlines: true, frozenRows: 0, frozenColumns: 0,
      columns: [], rows: [], merges: [], cells: [{row: 0, col: 0, value: {kind: "number", value: 9}}],
      conditionalFormats: [{ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], priority: 1, stopIfTrue: false,
        differentialStyleIndex: 0, condition: {type: "formula", expression: "A1>0"}}]}]});
  const file = {name: "Alignment.xlsx", size: bytes.length, lastModified: 1234,
    arrayBuffer: async () => new Uint8Array(bytes).buffer} as File;
  await props().onOpenFile!(file, async () => "both"); const old = (await activeStoredWorkbook()).entry;
  await props().onOpenFile!(file, async prompt => {expect(prompt.entry.id).toBe(old.id); return "replace";});
  expect(await repository.list()).toHaveLength(2); expect(await repository.active()).not.toBe(old.id);
  expect(props().fileNotice?.diagnostics).toEqual([{severity: "warning", code: "conditional-formats", sheetName: "Alignment",
    message: "Conditional-format centerContinuous alignment is approximated by dropping the alignment."}]);
  expect(props().session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 9});
  mockGridLayout();
  const view = renderUi(<WorkbookWorkspace {...props()} displayLanguage="en" viewport={{width: 1200, height: 800, scrollLeft: 0, scrollTop: 0}} />);
  expect(view.getAllByTestId("workbook-file-warnings")).toHaveLength(1);
  expect(view.getByTestId("workbook-file-warnings").querySelectorAll("li")).toHaveLength(1);
  expect(view.getByTestId("workbook-file-warnings").textContent).toContain("Alignment: Conditional-format centerContinuous alignment is approximated by dropping the alignment.");
  expect(view.getByTestId("workbook-file-copy-notice").textContent).toBe("You are editing a copy saved in this browser. The original file “Alignment.xlsx” is not changed.");
});

it("withdraws the mounted frame cancellation binding after replacement adoption until removal settles", async () => {
  const {props, frameProps, repository, file} = await libraryWorkspace();
  await props().onOpenFile!(file(), async () => "both"); const old = (await activeStoredWorkbook()).entry;
  const {IndexedDbWorkbookLibrary} = await import("../browser-persistence/workbook-library");
  const remove = IndexedDbWorkbookLibrary.prototype.remove;
  let release!: () => void;
  vi.spyOn(IndexedDbWorkbookLibrary.prototype, "remove").mockImplementationOnce(async function(this: InstanceType<typeof IndexedDbWorkbookLibrary>, ...args) {
    await new Promise<void>(resolve => {release = resolve;}); await remove.apply(this, args);
  });
  const result = props().onOpenFile!(file(), async () => "replace");
  try {
    await vi.waitFor(() => expect(release).toBeTypeOf("function"));
    expect(props().workbookId).not.toBe(old.id); expect(await repository.active()).toBe(props().workbookId);
    expect(frameProps().busy).toBe(true); expect(frameProps().progress?.stage).toBe("saving");
    expect(frameProps().onCancel).toBeUndefined();
  } finally {release();}
  await result;
  expect(frameProps().busy).toBe(false); expect(frameProps().progress).toBeNull();
  expect(props().fileNotice).toEqual({fileName: "Plan.msheet", operation: "open", diagnostics: []});
  expect(await repository.list()).toHaveLength(2);
});

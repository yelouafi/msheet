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

beforeEach(() => {const encoder = new TextEncoder(); vi.stubGlobal("TextEncoder", class {encode(value?: string) {return new Uint8Array(encoder.encode(value));}});});

let unmount: (() => void) | undefined;
afterEach(() => {unmount?.(); unmount = undefined; localStorage.clear(); vi.unstubAllGlobals(); vi.restoreAllMocks();});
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

// @vitest-environment jsdom
import {afterEach, expect, it, vi} from "vitest";
import type {ReactElement} from "react";
import type {Root} from "react-dom/client";
import type {WorkbookSession} from "@msheet/session/runtime";
import {exportRuntimeMsheet} from "@msheet/msheet-format/runtime-export";
import {mountWorkbookWorkspace} from "../mount-workbook-workspace";
import type {NativeExportRequest} from "../workers/native-export-worker";

let unmount: (() => void) | undefined;
afterEach(() => {unmount?.(); unmount = undefined; localStorage.clear(); vi.unstubAllGlobals();});
it("drains captured saves before disposing the workspace's reused export worker", async () => {
  const workers: FakeWorker[] = [];
  class FakeWorker {
    onmessage: ((event: MessageEvent) => void) | null = null;
    onerror = null; onmessageerror = null;
    terminate = vi.fn();
    postMessage = vi.fn<(request: NativeExportRequest) => void>();
    constructor(_url: URL, options: WorkerOptions) {if (options.name === "msheet-native-export") workers.push(this);}
    finish(index: number) {
      const request = this.postMessage.mock.calls[index][0];
      const {bytes} = exportRuntimeMsheet(request.document);
      // A real worker transfer creates the typed array in the receiving realm.
      this.onmessage!({data: {id: request.id, status: "exported", bytes: new Uint8Array(bytes)}} as MessageEvent);
    }
  }
  vi.stubGlobal("Worker", FakeWorker); vi.stubGlobal("indexedDB", undefined);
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
  workers[0].finish(0);
  await vi.waitFor(() => expect(workers[0].postMessage).toHaveBeenCalledTimes(2));
  expect(workers[0].terminate).not.toHaveBeenCalled();
  workers[0].finish(1);
  await vi.waitFor(() => expect(workers[0].terminate).toHaveBeenCalledOnce());
  expect(workers).toHaveLength(1);
  const saved = JSON.parse(localStorage.getItem("workbook-runtime-v2-autosave")!);
  expect(saved.document.sheets["sheet-1"].cells).toMatchObject([{row: 0, col: 0, data: {content: {input: "2"}}}]);
});

import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookRuntime} from "@msheet/workbook-runtime";
import {exportNativeWorkbookInWorker} from "../native-export-worker";

afterEach(() => vi.useRealTimers());
function fixture() {
  const worker = {onmessage: null, onerror: null, onmessageerror: null,
    postMessage: vi.fn(), terminate: vi.fn()} as unknown as Worker;
  const document = createWorkbookRuntime({}, () => {}).snapshot().document();
  return {worker, document, run: () => exportNativeWorkbookInWorker(document, () => worker)};
}
it("captures one document, transfers bytes back and releases the worker exactly once", async () => {
  const {worker, document, run} = fixture(), pending = run();
  expect(worker.postMessage).toHaveBeenCalledWith(document);
  const receive = worker.onmessage!, bytes = new Uint8Array([123, 125]);
  receive.call(worker, {data: {status: "exported", bytes}} as MessageEvent);
  expect(await pending).toBe(bytes);
  receive.call(worker, {data: {status: "rejected", message: "Late"}} as MessageEvent);
  expect(worker.terminate).toHaveBeenCalledOnce();
  expect(worker.onmessage).toBeNull(); expect(worker.onerror).toBeNull(); expect(worker.onmessageerror).toBeNull();
});
it.each([{status: "exported", bytes: []}, {status: "exported", bytes: new Uint8Array()},
  {status: "rejected", message: "Limit exceeded"}, null])("rejects failed or malformed responses and releases the worker: %j", async response => {
  const {worker, run} = fixture(), pending = run();
  worker.onmessage!.call(worker, {data: response} as MessageEvent);
  await expect(pending).rejects.toThrow(); expect(worker.terminate).toHaveBeenCalledOnce();
});
it("settles clone errors, worker errors and timeout without leaving a worker alive", async () => {
  vi.useFakeTimers();
  for (const failure of ["post", "error", "decode", "timeout"]) {
    const {worker, run} = fixture();
    if (failure === "post") vi.mocked(worker.postMessage).mockImplementation(() => {throw Error("Clone failed");});
    const pending = run(), rejected = expect(pending).rejects.toThrow();
    if (failure === "error") worker.onerror!.call(worker, {message: "Failed", preventDefault: vi.fn()} as unknown as ErrorEvent);
    if (failure === "decode") worker.onmessageerror!.call(worker, {} as MessageEvent);
    if (failure === "timeout") await vi.advanceTimersByTimeAsync(60_000);
    await rejected; expect(worker.terminate).toHaveBeenCalledOnce();
  }
  await expect(exportNativeWorkbookInWorker(fixture().document, () => {throw Error("Unavailable");})).rejects.toThrow("Unavailable");
  expect(vi.getTimerCount()).toBe(0);
});

import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookRuntime} from "@msheet/workbook-runtime";
import {createNativeWorkbookExporter} from "../native-export-worker";

const owners: ReturnType<typeof createNativeWorkbookExporter>[] = [];
afterEach(() => {for (const owner of owners.splice(0)) owner.dispose(); vi.useRealTimers();});
function fixture() {
  const workers: Worker[] = [];
  const createWorker = vi.fn(() => {
    const worker = {onmessage: null, onerror: null, onmessageerror: null,
      postMessage: vi.fn(), terminate: vi.fn()} as unknown as Worker;
    workers.push(worker); return worker;
  });
  const exporter = createNativeWorkbookExporter(createWorker); owners.push(exporter);
  const runtime = createWorkbookRuntime({}, () => {}), document = runtime.snapshot().document(); runtime.dispose();
  const receive = (id: number, value: unknown = {status: "exported", bytes: new Uint8Array([123, 125])}, worker = workers.at(-1)!) =>
    worker.onmessage!.call(worker, {data: value === null ? null : {id, ...value as object}} as MessageEvent);
  return {workers, createWorker, exporter, document, receive, run: () => exporter.exportDocument(document)};
}
it("lazily reuses the serializer and associates overlapping and late responses with their documents", async () => {
  vi.useFakeTimers();
  const {workers, createWorker, exporter, document, run, receive} = fixture();
  expect(createWorker).not.toHaveBeenCalled();
  const first = run(), second = run();
  expect(createWorker).toHaveBeenCalledOnce();
  expect(workers[0].postMessage).toHaveBeenNthCalledWith(1, {id: 1, document});
  expect(workers[0].postMessage).toHaveBeenNthCalledWith(2, {id: 2, document});
  const bytes = new Uint8Array([123, 125]); receive(2, {status: "exported", bytes});
  expect(await second).toBe(bytes);
  receive(2, {status: "rejected", message: "Late"}); receive(1);
  await expect(first).resolves.toEqual(bytes);
  const third = run(); receive(3); await third;
  expect(createWorker).toHaveBeenCalledOnce(); expect(workers[0].terminate).not.toHaveBeenCalled();
  exporter.dispose(); exporter.dispose(); expect(workers[0].terminate).toHaveBeenCalledOnce();
  expect(workers[0].onmessage).toBeNull(); expect(workers[0].onerror).toBeNull(); expect(workers[0].onmessageerror).toBeNull();
  expect(vi.getTimerCount()).toBe(0);
});
it.each([{status: "exported", bytes: []}, {status: "exported", bytes: new Uint8Array()},
  {status: "unknown"}, null])("retires a malformed serializer and creates a fresh one for retry: %j", async response => {
  const {workers, run, receive} = fixture(), pending = run();
  const stale = workers[0].onmessage!;
  receive(1, response); await expect(pending).rejects.toThrow("Invalid native export worker response");
  expect(workers[0].terminate).toHaveBeenCalledOnce();
  const retry = run(); expect(workers).toHaveLength(2);
  stale.call(workers[0], {data: {id: 2, status: "rejected", message: "Stale"}} as MessageEvent);
  receive(2); await expect(retry).resolves.toBeInstanceOf(Uint8Array);
});
it("preserves validation rejection while keeping a healthy serializer available", async () => {
  const {workers, run, receive} = fixture(), pending = run();
  receive(1, {status: "rejected", message: "Limit exceeded"}); await expect(pending).rejects.toThrow("Limit exceeded");
  expect(workers[0].terminate).not.toHaveBeenCalled();
  const retry = run(); receive(2); await retry; expect(workers).toHaveLength(1);
});

it("accepts worker bytes at the native file cap and rejects a response one byte over it", async () => {
  const {run, receive} = fixture();
  const oversized = new Uint8Array(67_108_865), atCap = oversized.subarray(0, 67_108_864);
  const accepted = run();
  receive(1, {status: "exported", bytes: atCap});
  await expect(accepted).resolves.toBe(atCap);
  const rejected = run();
  receive(2, {status: "exported", bytes: oversized});
  await expect(rejected).rejects.toThrow("Invalid native export worker response.");
});

it("validates arbitrary captured documents before sending them to serialization", async () => {
  const {exporter, workers, document, receive} = fixture();
  const copied = structuredClone(document);
  const pending = exporter.exportDocument(copied);
  expect(workers[0].postMessage).toHaveBeenCalledWith({id: 1, document: copied});
  receive(1);
  await expect(pending).resolves.toBeInstanceOf(Uint8Array);
  Object.defineProperty(copied, "sheetOrder", {value: ["missing"]});
  await expect(exporter.exportDocument(copied)).rejects.toThrow();
  expect(workers[0].postMessage).toHaveBeenCalledTimes(1);
});
it.each(["post", "error", "decode", "timeout"])("rejects affected saves and recovers after a %s failure", async failure => {
  vi.useFakeTimers();
  const {workers, run, receive} = fixture(), first = run();
  const firstRejected = expect(first).rejects.toThrow();
  if (failure === "post") vi.mocked(workers[0].postMessage).mockImplementation(() => {throw Error("Clone failed");});
  const second = run(), secondRejected = expect(second).rejects.toThrow();
  if (failure === "error") workers[0].onerror!.call(workers[0], {message: "Failed", preventDefault: vi.fn()} as unknown as ErrorEvent);
  if (failure === "decode") workers[0].onmessageerror!.call(workers[0], {} as MessageEvent);
  if (failure === "timeout") await vi.advanceTimersByTimeAsync(60_000);
  await firstRejected; await secondRejected; expect(workers[0].terminate).toHaveBeenCalledOnce();
  const retry = run(); receive(3); await retry;
  expect(workers).toHaveLength(2); expect(vi.getTimerCount()).toBe(0);
});
it("settles unavailable and disposed serializers without leaving timers", async () => {
  vi.useFakeTimers();
  const {createWorker, exporter, run} = fixture(); createWorker.mockImplementationOnce(() => {throw Error("Unavailable");});
  await expect(run()).rejects.toThrow("Unavailable");
  const pending = run(), rejected = expect(pending).rejects.toThrow("disposed"); exporter.dispose(); await rejected;
  await expect(run()).rejects.toThrow("disposed"); expect(vi.getTimerCount()).toBe(0);
});

it("captures caller input before yielding and stops posting after disposal", async () => {
  vi.useFakeTimers();
  const {exporter, workers} = fixture();
  const runtime = createWorkbookRuntime({rows: 600, cols: 1}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: Array.from({length: 600}, (_, row) => ({row, col: 0, input: "retained"}))});
  const source = structuredClone(runtime.snapshot().document()); runtime.dispose();
  const cells = source.sheets["sheet-1"].cells;
  const pending = exporter.exportDocument(source), rejected = expect(pending).rejects.toThrow("disposed");
  Object.defineProperty(cells[400].data, "content", {value: {kind: "literal", input: "changed", value: "changed"}});
  await Promise.resolve();
  const posted = vi.mocked(workers[0].postMessage).mock.calls.map(([request]) => request);
  const input = posted.flatMap(request => request.kind === "append" ? request.records : []).find(record => record.row === 400);
  expect(input?.data.content.input).toBe("retained");
  exporter.dispose();
  const count = vi.mocked(workers[0].postMessage).mock.calls.length;
  await vi.runAllTimersAsync(); await rejected;
  expect(workers[0].postMessage).toHaveBeenCalledTimes(count);
  expect(vi.getTimerCount()).toBe(0);
});

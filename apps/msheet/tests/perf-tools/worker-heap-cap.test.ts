import {readFileSync} from "node:fs";
import {runInNewContext} from "node:vm";
import {expect, it} from "vitest";

const html = readFileSync(new URL("../perf-pages/worker-heap-cap.html", import.meta.url), "utf8");
const workerSource = html.match(/<script id="worker-source" type="text\/plain">([\s\S]*?)<\/script>/)![1]!;
const pageSource = html.match(/<script>([\s\S]*?)<\/script>/)![1]!;

it("reports the worker's last successful payload and allocation error without counting a failed chunk", () => {
  const messages: unknown[] = [], pending: (() => void)[] = [];
  let chunks = 0;
  const context = {onmessage: undefined as unknown as (event: unknown) => void,
    Array: class {
      constructor(length: number) {expect(length).toBe(2); if (chunks === 2) throw new RangeError("test heap limit"); chunks++;}
      fill(value: number) {expect(value).toBe(1.25); return this;}
    },
    postMessage(message: unknown) {messages.push(message);}, setTimeout(callback: () => void) {pending.push(callback);},
  };
  runInNewContext(workerSource, context);
  context.onmessage({data: {chunkBytes: 16}});
  pending.shift()!(); pending.shift()!();
  expect(messages).toEqual([
    {kind: "progress", bytes: 16}, {kind: "progress", bytes: 32}, {kind: "failed", bytes: 32, error: "RangeError: test heap limit"},
  ]);
  expect(pending).toHaveLength(0);
});

it("retains the default 2 GiB main payload, publishes combined bytes, persists progress and distinguishes an error from a confirmed death", async () => {
  const elements = {start: {disabled: false, onclick: undefined as unknown as () => Promise<void>},
    stop: {disabled: true, onclick: undefined as unknown as () => void}, result: {textContent: ""}, "worker-source": {textContent: workerSource}};
  const stored = new Map<string, string>(), arrays: number[] = [];
  let worker: WorkerStub | undefined;
  class WorkerStub {
    onmessage?: (event: {data: unknown}) => void;
    onerror?: (event: {message: string}) => void;
    constructor() {worker = this;}
    postMessage() {}
    terminate() {}
  }
  class TestURL extends URL {static createObjectURL() {return "blob:test";} static revokeObjectURL() {}}
  const context = {document: {getElementById: (id: keyof typeof elements) => elements[id]}, location: {search: "?chunkMiB=1024"},
    URLSearchParams, URL: TestURL, Blob, Worker: WorkerStub, console: {log() {}},
    Array: class {constructor(length: number) {arrays.push(length * 8);} fill() {return this;}},
    localStorage: {getItem: (key: string) => stored.get(key), setItem: (key: string, value: string) => stored.set(key, value)},
    setTimeout(callback: () => void, delay: number) {if (delay === 0) queueMicrotask(callback); return 1;}, clearTimeout() {},
  };
  runInNewContext(pageSource, context);
  await elements.start.onclick();
  expect(arrays).toEqual([1_073_741_824, 1_073_741_824]);
  expect(JSON.parse(elements.result.textContent).mainTargetBytes).toBe(2_147_483_648);
  worker!.onmessage!({data: {kind: "progress", bytes: 1_073_741_824}});
  expect(JSON.parse(elements.result.textContent).combinedBytesReached).toBe(3_221_225_472);
  worker!.onerror!({message: "test worker failure"});
  const failed = JSON.parse(elements.result.textContent);
  expect(failed.phase).toBe("worker-error");
  expect(failed.workerDied).toBe("unknown");
  expect(failed.tabDied).toBe(false);
  expect(failed.error).toBe("test worker failure");
  expect(stored.size).toBe(1);
  expect(JSON.parse(stored.get("msheet-worker-heap-cap-last-run")!).combinedBytesReached).toBe(3_221_225_472);
  elements.stop.onclick();
  expect(JSON.parse(elements.result.textContent).phase).toBe("stopped");
  expect(elements.start.disabled).toBe(false);
  expect(elements.stop.disabled).toBe(true);
});

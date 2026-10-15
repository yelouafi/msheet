import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter, NATIVE_WORKBOOK_MAX_DOCUMENT_BYTES, NATIVE_WORKBOOK_MAX_FILE_BYTES} from "../index";
import {readLimitedStream} from "../native-compression";
import {gzipNativeTestFile, readNativeTestFile} from "./helpers/native-test-file";

afterEach(() => vi.unstubAllGlobals());
const adapter = new RuntimeMsheetFormatAdapter({});
it.each(["plain JSON", "truncated gzip", "trailing junk", "wrong method"])("rejects %s as invalid-compression", async scenario => {
  const text = JSON.stringify({format: "msheet", version: 4, document: {}});
  const gzip = await gzipNativeTestFile(text);
  const bytes = scenario === "plain JSON" ? new TextEncoder().encode(text)
    : scenario === "truncated gzip" ? gzip.slice(0, -8)
    : scenario === "trailing junk" ? new Uint8Array([...gzip, 0x41, 0x42])
    : new Uint8Array([0x1f, 0x8b, 0x00]);
  await expect(adapter.import(bytes)).rejects.toMatchObject({code: "invalid-compression"});
});
it("checks all three magic bytes before interpreting decompressed text", async () => {
  // Isolate the admission check from the platform's own gzip validation.
  vi.stubGlobal("DecompressionStream", class extends TransformStream<Uint8Array, Uint8Array> {constructor() {super();}});
  await expect(adapter.import(new Uint8Array([0x1f, 0x8b, 0x00]))).rejects.toMatchObject({code: "invalid-compression"});
  await expect(adapter.import(new TextEncoder().encode("{}"))).rejects.toMatchObject({code: "invalid-compression"});
});
it("rejects gzip of non-JSON text and invalid UTF-8 as invalid-json", async () => {
  await expect(adapter.import(await gzipNativeTestFile("not JSON"))).rejects.toMatchObject({code: "invalid-json"});
  await expect(adapter.import(await gzipNativeTestFile(new Uint8Array([0xff])))).rejects.toMatchObject({code: "invalid-json"});
});
it("rejects invalid UTF-8 inside a valid quoted workbook name as invalid-json", async () => {
  const runtime = createWorkbookRuntime({settings: {workbookName: "Budget"}}, error => {throw error;});
  try {
    const document = runtime.snapshot().document();
    const text = await readNativeTestFile((await adapter.export(document)).bytes);
    const json = new TextEncoder().encode(text);
    const nameOffset = text.indexOf('"Budget"');
    expect(nameOffset).toBeGreaterThan(0);
    json[nameOffset + 1] = 0xff;
    await expect(adapter.import(await gzipNativeTestFile(json))).rejects.toMatchObject({code: "invalid-json"});
    expect(runtime.snapshot().document()).toEqual(document);
  } finally {runtime.dispose();}
});
it("rejects an export over the document cap before constructing CompressionStream", async () => {
  const runtime = createWorkbookRuntime({settings: {workbookName: "Budget"}}, error => {throw error;});
  try {
    const document = runtime.snapshot().document();
    vi.stubGlobal("CompressionStream", class {constructor() {throw new Error("Compression must not start.");}});
    await expect(new RuntimeMsheetFormatAdapter({maxDocumentBytes: 1}).export(document))
      .rejects.toMatchObject({code: "too-large"});
    expect(runtime.snapshot().document()).toEqual(document);
  } finally {runtime.dispose();}
});
it.each([{suffix: [0]}, {suffix: [0, 0]}, {suffix: [0x41, 0x42]}])("rejects exported gzip with suffix $suffix as invalid-compression", async ({suffix}) => {
  const runtime = createWorkbookRuntime({settings: {workbookName: "Budget"}}, error => {throw error;});
  try {
    const document = runtime.snapshot().document();
    const exported = await adapter.export(document);
    expect(exported.diagnostics).toEqual([]);
    expect((await adapter.import(exported.bytes)).document).toEqual(document);
    await expect(adapter.import(new Uint8Array([...exported.bytes, ...suffix])))
      .rejects.toMatchObject({code: "invalid-compression"});
    expect(runtime.snapshot().document()).toEqual(document);
  } finally {runtime.dispose();}
});
it("rejects a 16 MiB expanded document at the 1 MiB document cap", async () => {
  const bytes = await gzipNativeTestFile("\0".repeat(16 * 1024 * 1024));
  await expect(new RuntimeMsheetFormatAdapter({maxDocumentBytes: 1024 * 1024}).import(bytes)).rejects.toMatchObject({code: "too-large"});
});
it("rejects an endless stream as too-large before the test timeout and cancels it", async () => {
  let cancelled = false, source!: ReadableStreamDefaultController<Uint8Array>;
  const stream = new ReadableStream<Uint8Array>({start(controller) {source = controller;},
    async pull(controller) {await new Promise(resolve => setTimeout(resolve, 1)); controller.enqueue(new Uint8Array(1024));},
    cancel() {cancelled = true;}});
  let timer!: ReturnType<typeof setTimeout>;
  try {
    await expect(Promise.race([readLimitedStream(stream, 1024), new Promise((_, reject) => {
      timer = setTimeout(() => reject(new Error("Limited reader did not stop the endless stream.")), 250);
    })])).rejects.toMatchObject({code: "too-large"});
    expect(cancelled).toBe(true);
  } finally {clearTimeout(timer); if (!cancelled) source.error(new Error("Test cleanup"));}
}, 1000);
it("enforces the file cap before gzip admission", async () => {
  await expect(new RuntimeMsheetFormatAdapter({maxFileBytes: 2}).import(new Uint8Array([0, 0, 0])))
    .rejects.toMatchObject({code: "too-large"});
});
it("enforces export document and compressed file caps with incompressible text", async () => {
  expect(NATIVE_WORKBOOK_MAX_FILE_BYTES).toBe(67_108_864);
  expect(NATIVE_WORKBOOK_MAX_DOCUMENT_BYTES).toBe(268_435_456);
  const runtime = createWorkbookRuntime({}, error => {throw error;});
  try {
    // Deterministic pseudorandom printable text; repetition would mask the file cap.
    let seed = 12345, text = "";
    for (let i = 0; i < 8192; i++) {seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0; text += String.fromCharCode(33 + (seed >>> 16) % 90);}
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: text}]})).status).toBe("committed");
    const document = runtime.snapshot().document();
    const exported = await adapter.export(document);
    expect(Array.from(exported.bytes.slice(0, 3))).toEqual([0x1f, 0x8b, 0x08]);
    expect(exported.bytes.length).toBeGreaterThan(4096);
    expect(new TextEncoder().encode(await readNativeTestFile(exported.bytes)).length).toBeGreaterThan(8192);
    await expect(new RuntimeMsheetFormatAdapter({maxDocumentBytes: 8192}).export(document)).rejects.toMatchObject({code: "too-large"});
    await expect(new RuntimeMsheetFormatAdapter({maxFileBytes: 4096}).export(document)).rejects.toMatchObject({code: "too-large"});
    expect(runtime.snapshot().document()).toEqual(document);
  } finally {runtime.dispose();}
});

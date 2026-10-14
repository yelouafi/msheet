import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadPreparedWorkbookRuntime, type PreparedWorkbookLoad} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "../runtime-msheet-adapter";
import {encodeRuntimeMsheetFile} from "../export-runtime-msheet";
import {gzipNativeTestFile, readNativeTestFile} from "./helpers/native-test-file";

const onError = (error: unknown) => {throw error;};
it("serializes and adopts one complete preparation with the adapter's captured host functions", async () => {
  let evaluations = 0;
  const definition = {id: "probe", canonicalName: "PROBE", category: "test", impl: () => {evaluations++; return {kind: "number" as const, value: 7};}};
  const options = {formulaFunctionPacks: [{functions: [definition]}]};
  const source = createWorkbookRuntime(options, onError);
  await source.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=PROBE()"}, {row: 0, col: 1, input: "=A1+1"}]});
  const document = source.snapshot().document(), {bytes} = await new RuntimeMsheetFormatAdapter(options).export(document); source.dispose();
  const adapter = new RuntimeMsheetFormatAdapter(options);
  definition.impl = () => {throw Error("Re-read caller's function definition");};
  evaluations = 0;
  const load = await adapter.prepareImport(bytes);
  expect(evaluations).toBe(1);
  expect(load.diagnostics).toEqual([]);
  expect(load.report.changedCells).toBe(0);
  const canonical = await adapter.exportPrepared(load.prepared);
  const loaded = loadPreparedWorkbookRuntime(load.prepared, {}, onError);
  if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    expect(evaluations).toBe(1);
    expect(await readNativeTestFile(canonical.bytes)).toBe(await readNativeTestFile(bytes));
    expect(loaded.runtime.snapshot().document()).toEqual(document);
    await expect(adapter.exportPrepared(load.prepared)).rejects.toThrow("unused prepared workbook load");
    await expect(adapter.exportPrepared({} as PreparedWorkbookLoad)).rejects.toThrow("unused prepared workbook load");
  } finally {loaded.runtime.dispose();}
});

it("recomputes stale native results once and serializes canonical results", async () => {
  const source = createWorkbookRuntime({}, onError);
  await source.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=1+1"}]});
  const bytes = await encodeRuntimeMsheetFile(source.snapshot().document()); source.dispose();
  const text = await readNativeTestFile(bytes), stale = text.replace('"values":[2]', '"values":[99]');
  expect(stale).not.toBe(text);
  const altered = await gzipNativeTestFile(stale);
  await expect(new RuntimeMsheetFormatAdapter({}).prepareImport(altered)).rejects.toMatchObject({code: "invalid-document"});
  const adapter = new RuntimeMsheetFormatAdapter({resultAgreement: "recompute"}), load = await adapter.prepareImport(altered);
  expect(load.report.changedCells).toBe(1);
  const canonical = await adapter.exportPrepared(load.prepared);
  const strict = await new RuntimeMsheetFormatAdapter({}).import(canonical.bytes);
  expect(strict.document.results.cells["sheet-1"]).toEqual([{row: 0, col: 0, data: {value: {kind: "number", value: 2}}}]);
  const loaded = loadPreparedWorkbookRuntime(load.prepared, {}, onError);
  if (loaded.status !== "loaded") throw Error(loaded.message);
  try {expect(loaded.runtime.snapshot().document()).toEqual(strict.document);}
  finally {loaded.runtime.dispose();}
});

it("preserves native envelope, schema and byte-limit failures for prepared imports", async () => {
  const adapter = new RuntimeMsheetFormatAdapter({formulaFunctionPacks: FORMULA_FUNCTION_PACKS});
  await expect(adapter.prepareImport(new Uint8Array([255]))).rejects.toMatchObject({code: "invalid-compression"});
  for (const [value, code] of [[null, "invalid-envelope"], [{format: "other", version: 3}, "invalid-envelope"],
    [{format: "msheet", version: 2, document: {}}, "unsupported-version"],
    [{format: "msheet", version: 3, document: {}, extra: true}, "invalid-envelope"],
    [{format: "msheet", version: 3, document: {}}, "invalid-document"]] as const) {
    await expect(adapter.prepareImport(await gzipNativeTestFile(JSON.stringify(value)))).rejects.toMatchObject({code});
  }
  await expect(new RuntimeMsheetFormatAdapter({maxFileBytes: 1}).prepareImport(new Uint8Array(2))).rejects.toMatchObject({code: "too-large"});
  const source = createWorkbookRuntime({}, onError), bytes = await encodeRuntimeMsheetFile(source.snapshot().document()); source.dispose();
  await expect(new RuntimeMsheetFormatAdapter({maxDocumentBytes: 1}).prepareImport(bytes)).rejects.toMatchObject({code: "too-large"});
  const small = new RuntimeMsheetFormatAdapter({maxFileBytes: 1});
  const load = await adapter.prepareImport(bytes);
  await expect(small.exportPrepared(load.prepared)).rejects.toMatchObject({code: "too-large"});
  await expect(new RuntimeMsheetFormatAdapter({maxDocumentBytes: 1}).exportPrepared(load.prepared)).rejects.toMatchObject({code: "too-large"});
  // Failed serialization leaves the prepared state available for a valid retry.
  expect((await adapter.exportPrepared(load.prepared)).bytes.length).toBeGreaterThan(1);
  const loaded = loadPreparedWorkbookRuntime(load.prepared, {}, onError);
  if (loaded.status !== "loaded") throw Error(loaded.message);
  loaded.runtime.dispose();
});

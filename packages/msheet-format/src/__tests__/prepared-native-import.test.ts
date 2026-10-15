import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadPreparedWorkbookRuntime, type PreparedWorkbookLoad} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "../runtime-msheet-adapter";
import {decodeNativeDocumentV4} from "../native-document-v4";
import {encodeRuntimeMsheetFile} from "../export-runtime-msheet";
import {gzipNativeTestFile, readNativeTestFile} from "./helpers/native-test-file";

const onError = (error: unknown) => {throw error;};
it("serializes and adopts one complete preparation with the adapter's captured host functions", async () => {
  let evaluations = 0;
  const definition = {id: "probe", canonicalName: "PROBE", category: "test", impl: () => {evaluations++; return {kind: "number" as const, value: 7};}};
  const options = {formulaFunctionPacks: [{functions: [definition]}]};
  const source = createWorkbookRuntime(options, onError);
  await source.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=PROBE()"}, {row: 0, col: 1, input: "=A1+1"}]});
  const document = source.snapshot().document();
  expect(evaluations).toBe(1);
  const {bytes} = await new RuntimeMsheetFormatAdapter(options).export(document);
  expect(evaluations).toBe(1);
  source.dispose();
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

it("recalculates authored inputs without saved results or agreement work", async () => {
  const source = createWorkbookRuntime({}, onError);
  await source.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=1+1"}]});
  const bytes = await encodeRuntimeMsheetFile(source.snapshot().document()); source.dispose();
  const wire = JSON.parse(await readNativeTestFile(bytes));
  expect(wire.document.results).not.toHaveProperty("cells");
  const adapter = new RuntimeMsheetFormatAdapter({}), load = await adapter.prepareImport(bytes);
  await expect(adapter.export(decodeNativeDocumentV4(wire.document) as never)).rejects.toMatchObject({code: "invalid-document"});
  expect(load.report).toMatchObject({resultsCompared: false, changedCells: 0, changedPivots: 0, changedFilterRows: 0});
  const canonical = await adapter.exportPrepared(load.prepared);
  expect(await readNativeTestFile(canonical.bytes)).toBe(await readNativeTestFile(bytes));
  const loaded = loadPreparedWorkbookRuntime(load.prepared, {}, onError);
  if (loaded.status !== "loaded") throw Error(loaded.message);
  try {expect(loaded.runtime.snapshot().cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 2});}
  finally {loaded.runtime.dispose();}
  wire.document.results.cells = {};
  for (const resultAgreement of ["strict", "recompute"] as const)
    await expect(new RuntimeMsheetFormatAdapter({resultAgreement}).prepareImport(await gzipNativeTestFile(JSON.stringify(wire))))
      .rejects.toMatchObject({code: "invalid-document"});
});

it("preserves native envelope, schema and byte-limit failures for prepared imports", async () => {
  const adapter = new RuntimeMsheetFormatAdapter({formulaFunctionPacks: FORMULA_FUNCTION_PACKS});
  await expect(adapter.prepareImport(new Uint8Array([255]))).rejects.toMatchObject({code: "invalid-compression"});
  for (const [value, code] of [[null, "invalid-envelope"], [{format: "other", version: 4}, "invalid-envelope"],
    [{format: "msheet", version: 2, document: {}}, "unsupported-version"],
    [{format: "msheet", version: 4, document: {}, extra: true}, "invalid-envelope"],
    [{format: "msheet", version: 4, document: {}}, "invalid-document"]] as const) {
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

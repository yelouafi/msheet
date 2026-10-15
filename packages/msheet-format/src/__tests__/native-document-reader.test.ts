import {decodeNativeAuthoredForTest} from "./helpers/native-authored";
import {expect, it, vi} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, prepareWorkbookLoad, preparedWorkbookLoadReader, preparedWorkbookLoadDocument, loadPreparedWorkbookRuntime, validateWorkbookDocument} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "../runtime-msheet-adapter";
import {encodeNativeDocumentReader, encodeNativeDocumentV5} from "../native-document-v5";
import {readNativeTestFile} from "./helpers/native-test-file";
import * as documentExport from "../../../workbook-runtime/src/export-workbook-document";

const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
const onError = (error: unknown) => {throw error;};

it("encodes the exact v5 wire for radix boundaries, independent catalogs, errors, literals, spills and volatile inputs", async () => {
  const source = createWorkbookRuntime({rows: 300, cols: 32, ...options}, onError);
  try {
    expect((await source.execute({kind: "sheet.create", name: "Second"})).status).toBe("committed");
    for (const sheetId of ["sheet-2", "sheet-1"]) {
      const writes = [0, 1, 15, 16, 17, 63, 64, 255, 256].flatMap(row => [
        {row, col: 0, input: row === 0 ? "001.00" : String(row)}, {row, col: 1, input: `=A${row + 1}+1`}, {row, col: 16, input: `text${row}`},
      ]);
      writes.push({row: 2, col: 0, input: "=RAND()"}, {row: 2, col: 1, input: "=NOW()"}, {row: 3, col: 2, input: "={1,2}"},
        {row: 4, col: 0, input: "#REF!"}, {row: 4, col: 1, input: "=UNKNOWN()"}, {row: 5, col: 0, input: "=1/0"});
      expect((await source.execute({kind: "cells.write", sheetId, writes})).status).toBe("committed");
    }
    const expected = source.snapshot().document(), prepared = prepareWorkbookLoad(expected, options);
    if (prepared.status !== "prepared") throw Error(prepared.message);
    const reader = preparedWorkbookLoadReader(prepared.prepared), wire = encodeNativeDocumentReader(reader), expectedWire = encodeNativeDocumentV5(preparedWorkbookLoadDocument(prepared.prepared));
    expect(wire).not.toHaveProperty("errors");
    expect(wire).toEqual(expectedWire); expect(JSON.stringify(wire)).toBe(JSON.stringify(expectedWire));
    expect(encodeNativeDocumentReader(reader)).toEqual(wire);
    const unreadable = {*[Symbol.iterator](): Generator<never> {throw Error("Calculated values iterated");}};
    const noCalculatedReads = {...reader, document: {...reader.document, results: {...reader.document.results,
      cells: Object.fromEntries(Object.keys(reader.document.sheets).map(id => [id, unreadable]))}}};
    expect(encodeNativeDocumentReader(noCalculatedReads)).toEqual(wire);
    const noAuthoredReads = {...reader, document: {...reader.document,
      sheets: Object.fromEntries(Object.entries(reader.document.sheets).map(([id, sheet]) => [id, {...sheet, cells: unreadable}]))}};
    expect(encodeNativeDocumentReader(noAuthoredReads)).toEqual(wire);
    expect(decodeNativeAuthoredForTest(wire).authored.sheets).toEqual(expected.sheets);
    const {bytes} = await new RuntimeMsheetFormatAdapter(options).exportPrepared(prepared.prepared);
    const exported = JSON.parse(await readNativeTestFile(bytes)); expect(exported.document).toEqual(wire);
    const loaded = loadPreparedWorkbookRuntime(prepared.prepared, {}, onError);
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {expect(loaded.runtime.snapshot().document()).toEqual(expected);} finally {loaded.runtime.dispose();}
  } finally {source.dispose();}
});

it("exports strict documents and prepared loads without constructing full document cell arrays", async () => {
  const source = createWorkbookRuntime({rows: 300, cols: 2}, onError);
  try {
    expect((await source.execute({kind: "cells.write", sheetId: "sheet-1", writes: Array.from({length: 200}, (_, row) => [
      {row, col: 0, input: String(row)}, {row, col: 1, input: `=A${row + 1}+1`},
    ]).flat()})).status).toBe("committed");
    const document = source.snapshot().document(), validated = validateWorkbookDocument(document);
    if (validated.status !== "validated") throw Error(validated.message);
    const expected = JSON.stringify(encodeNativeDocumentV5(validated.document));
    const spy = vi.spyOn(documentExport, "exportWorkbookDocument").mockImplementation(() => {throw Error("Full document materialized");});
    try {
      const adapter = new RuntimeMsheetFormatAdapter({}), exported = await adapter.export(document);
      expect(exported.diagnostics).toEqual([]);
      expect(JSON.stringify(JSON.parse(await readNativeTestFile(exported.bytes)).document)).toBe(expected);
      const load = await adapter.prepareImport(exported.bytes), canonical = await adapter.exportPrepared(load.prepared);
      expect(JSON.stringify(JSON.parse(await readNativeTestFile(canonical.bytes)).document)).toBe(expected);
      const loaded = loadPreparedWorkbookRuntime(load.prepared, {}, onError);
      if (loaded.status !== "loaded") throw Error(loaded.message);
      try {expect(loaded.runtime.snapshot().cell("sheet-1", {row: 199, col: 1})?.value).toEqual({kind: "number", value: 200});}
      finally {loaded.runtime.dispose();}
    } finally {spy.mockRestore();}
  } finally {source.dispose();}
});

import {decodeNativeAuthoredForTest} from "./helpers/native-authored";
import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookDocument} from "@msheet/workbook-runtime";
import {encodeNativeDocumentV5} from "../native-document-v5";
import {gzipNativeTestFile} from "./helpers/native-test-file";
import {RuntimeMsheetFormatAdapter} from "../runtime-msheet-adapter";

async function catalogDocument() {
  const runtime = createWorkbookRuntime({rows: 10, cols: 3}, error => {throw error;});
  try {
    expect((await runtime.execute({kind: "sheet.create", name: "Second"})).status).toBe("committed");
    for (const [sheetId, input, formula] of [["sheet-1", "#VALUE!", "=MISSING()"], ["sheet-2", "#REF!", "=1/0"]]) {
      expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
        {row: 4, col: 0, input}, {row: 1, col: 2, input: formula},
      ]})).status).toBe("committed");
    }
    const document = runtime.snapshot().document();
    // Catalog order intentionally differs from both the sheet order and the
    // result catalog. The codec canonicalizes each authored list into runtime traversal order.
    return {...document, sheets: {"sheet-2": {...document.sheets["sheet-2"], cells: [...document.sheets["sheet-2"].cells].sort((a, b) => b.row - a.row)},
      "sheet-1": {...document.sheets["sheet-1"], cells: [...document.sheets["sheet-1"].cells].sort((a, b) => b.row - a.row)}},
    results: {...document.results, cells: {"sheet-1": document.results.cells["sheet-1"], "sheet-2": document.results.cells["sheet-2"]},
      formulaEvaluations: {"sheet-2": document.results.formulaEvaluations["sheet-2"], "sheet-1": document.results.formulaEvaluations["sheet-1"]}}};
  } finally {runtime.dispose();}
}

it("preserves typed errors and independent multi-sheet catalogs with canonical authored ordering", async () => {
  const document = await catalogDocument(), wire = encodeNativeDocumentV5(document);
  expect(Object.keys(wire.sheets)).toEqual(["sheet-2", "sheet-1"]);
  expect(Object.keys(wire.results.spillClaims)).toEqual(["sheet-1", "sheet-2"]);
  expect(Object.keys(wire.results.formulaEvaluations)).toEqual(["sheet-2", "sheet-1"]);
  expect((wire.sheets["sheet-2"] as {cells: {pages: unknown[]}}).cells.pages).toHaveLength(2);
  expect(wire).not.toHaveProperty("errors");
  expect(decodeNativeAuthoredForTest(wire).authored.sheets["sheet-2"].cells.map(cell => cell.row)).toEqual([1, 4]);
  expect(decodeNativeAuthoredForTest(wire).authored.sheets["sheet-2"].cells[1].data.content).toEqual({kind: "literal", input: "#REF!", value: {kind: "error", type: "#REF!"}});
  const adapter = new RuntimeMsheetFormatAdapter({resultAgreement: "strict"});
  const exported = await adapter.export(document), imported = await adapter.import(exported.bytes);
  expect(exported.diagnostics).toEqual([]); expect(imported.diagnostics).toEqual([]);
  const loaded = loadWorkbookRuntime(imported.document, {resultAgreement: "strict"}, error => {throw error;});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(loaded.message);
  try {expect(loaded.runtime.snapshot().document()).toEqual(imported.document);}
  finally {loaded.runtime.dispose();}
});

it.each(["missing results", "extra results", "missing evaluations", "extra evaluations", "duplicate authored", "duplicate evaluations", "orphan evaluations"])(
  "rejects %s after releasing sheet-local maps on encoding and decoding", async scenario => {
    const document = JSON.parse(JSON.stringify(await catalogDocument()));
    if (scenario === "missing results") delete document.results.cells["sheet-2"];
    if (scenario === "extra results") document.results.cells.other = [];
    if (scenario === "missing evaluations") delete document.results.formulaEvaluations["sheet-2"];
    if (scenario === "extra evaluations") document.results.formulaEvaluations.other = [];
    if (scenario === "duplicate authored") document.sheets["sheet-2"].cells.push(document.sheets["sheet-2"].cells[0]);
    if (scenario === "duplicate evaluations") document.results.formulaEvaluations["sheet-2"].push(document.results.formulaEvaluations["sheet-2"][0]);
    if (scenario === "orphan evaluations") document.results.formulaEvaluations["sheet-2"][0].row = 7;
    await expect(new RuntimeMsheetFormatAdapter({}).export(document as WorkbookDocument)).rejects.toMatchObject({code: "invalid-document"});

    const wire = encodeNativeDocumentV5(await catalogDocument());
    const resultCells = wire.results.spillClaims as Record<string, unknown>;
    const evaluations = wire.results.formulaEvaluations as Record<string, {runs: number[]; indices: number[]}>;
    if (scenario === "missing results") delete resultCells["sheet-2"];
    if (scenario === "extra results") resultCells.other = resultCells["sheet-2"];
    if (scenario === "missing evaluations") delete evaluations["sheet-2"];
    if (scenario === "extra evaluations") evaluations.other = evaluations["sheet-2"];
    if (scenario === "duplicate authored") {
      const cells = (wire.sheets["sheet-2"] as {cells: {pages: unknown[]}}).cells;
      cells.pages.push(structuredClone(cells.pages[0]));
    }
    if (scenario === "duplicate evaluations") {const columns = evaluations["sheet-2"]; columns.runs.push(...columns.runs); columns.indices.push(columns.indices[0]);}
    if (scenario === "orphan evaluations") evaluations["sheet-2"].runs[0] = 7;
    await expect(new RuntimeMsheetFormatAdapter({}).import(await gzipNativeTestFile(JSON.stringify({format: "msheet", version: 5, document: wire})))).rejects.toMatchObject({code: "invalid-document"});
  });

it.each(["authored", "evaluation"])("rejects malformed unused %s intern entries eagerly", async kind => {
  const wire = encodeNativeDocumentV5(await catalogDocument());
  if (kind === "authored") (wire.sheets["sheet-2"] as {cells: {templates: unknown[]}}).cells.templates.push({root: [4, 999], nodes: [], numbers: 0, texts: 0});
  if (kind === "evaluation") (wire.results.formulaEvaluations["sheet-2"] as {pairs: unknown[]}).pairs.push({timeZoneOffsetMinutes: 0, time: "invalid", randomSeed: 1});
  expect(() => decodeNativeAuthoredForTest(wire)).toThrowError(expect.objectContaining({code: "invalid-document"}));
});

it.each(["authored", "evaluation"])("rejects extra fields on %s record wrappers before encoding", async kind => {
  const document = JSON.parse(JSON.stringify(await catalogDocument()));
  const records = kind === "authored" ? document.sheets["sheet-2"].cells : document.results.formulaEvaluations["sheet-2"];
  expect(records).toHaveLength(kind === "evaluation" ? 1 : 2);
  records[0].extra = true;
  expect(() => encodeNativeDocumentV5(document)).toThrowError(expect.objectContaining({code: "invalid-document"}));
});

it("detaches evaluation records from their sibling and the original wire intern", async () => {
  const document = JSON.parse(JSON.stringify(await catalogDocument()));
  document.sheets["sheet-2"].cells.push({row: 8, col: 1, data: {content: {kind: "formula", formula: "=2"}}});
  document.results.formulaEvaluations["sheet-2"].push({...document.results.formulaEvaluations["sheet-2"][0], row: 8, col: 1});
  const wire = encodeNativeDocumentV5(document), columns = wire.results.formulaEvaluations["sheet-2"] as {pairs: {time: number; randomSeed: number}[]; indices: number[]};
  expect(columns.pairs).toHaveLength(1); expect(columns.indices).toEqual([0, 0]);
  const original = {...columns.pairs[0]}, decoded = decodeNativeAuthoredForTest(wire);
  const evaluations = decoded.replay.formulaEvaluations["sheet-2"] as unknown as {data: {time: number; randomSeed: number}}[];
  expect(evaluations).toHaveLength(2);
  evaluations[0].data.time = -99;
  expect(evaluations[1].data).toEqual(original); expect(columns.pairs[0]).toEqual(original);
  columns.pairs[0].randomSeed = -88;
  expect(evaluations[0].data).toEqual({...original, time: -99}); expect(evaluations[1].data).toEqual(original);
});

import {afterEach, beforeEach, expect, it, vi} from "vitest";
import {ErrorType} from "@msheet/core/errors";
import {loadWorkbookRuntime, prepareWorkbookLoad, preparedWorkbookLoadDocument, type WorkbookDocument} from "@msheet/workbook-runtime";
import {decodeNativeDocumentV5, encodeNativeDocumentV5} from "../native-document-v5";
import {RuntimeMsheetFormatAdapter} from "../runtime-msheet-adapter";
import {readCorpusFile} from "./helpers/corpus-files.mjs";
import {gzipNativeTestFile} from "./helpers/native-test-file";
import {CORPUS_WORKBOOKS} from "./helpers/corpus-workbooks";

type Mutable<T> = {-readonly [K in keyof T]: Mutable<T[K]>};
const number = (value: number) => ({kind: "number" as const, value});
async function olderCorpus(name: string) {
  const workbook = CORPUS_WORKBOOKS.find(workbook => workbook.name === name);
  if (!workbook) throw new Error(`Missing corpus workbook ${name}`);
  const envelope = JSON.parse(await readCorpusFile(name, "msheet"));
  const replay = prepareWorkbookLoad(decodeNativeDocumentV5(envelope.document), workbook.options);
  if (replay.status !== "prepared") throw Error(replay.message);
  const document: Mutable<WorkbookDocument> = JSON.parse(JSON.stringify(preparedWorkbookLoadDocument(replay.prepared)));
  document.results.evaluation.calculationSemantics = 1;
  return {workbook, envelope, document};
}
async function importVariant(variant: Awaited<ReturnType<typeof olderCorpus>>) {
  const bytes = await gzipNativeTestFile(JSON.stringify({...variant.envelope, document: encodeNativeDocumentV5(variant.document)}));
  const imported = await new RuntimeMsheetFormatAdapter({...variant.workbook.options, resultAgreement: "recompute"}).import(bytes);
  expect(imported.diagnostics).toEqual([]);
  const loaded = loadWorkbookRuntime(imported.document, variant.workbook.options, error => {throw error;});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw new Error(loaded.message);
  return loaded.runtime;
}
beforeEach(() => vi.stubEnv("TZ", "UTC"));
afterEach(() => {vi.restoreAllMocks(); vi.useRealTimers(); vi.unstubAllEnvs();});

it("E6 imports the pivots corpus at stamp 1 with its perturbed manual sourceSnapshot and derived total", async () => {
  const variant = await olderCorpus("pivots");
  expect(Object.keys(variant.document.results.pivots)).toEqual(["pivot-1", "pivot-2"]);
  const capture = variant.document.results.pivots["pivot-2"].sourceSnapshot;
  expect(capture.source.refreshPolicy).toBe("manual");
  expect(capture.records).toHaveLength(4);
  expect(capture.records[0].column_3).toEqual(number(10));
  capture.records[0].column_3 = number(70);
  const runtime = await importVariant(variant);
  try {
    const opened = runtime.snapshot(), pivots = opened.document().results.pivots;
    expect(Object.keys(pivots)).toEqual(["pivot-1", "pivot-2"]);
    expect(pivots["pivot-2"].sourceSnapshot).toEqual(capture);
    expect(pivots["pivot-2"].result.cells).toHaveLength(1);
    expect(pivots["pivot-2"].result.cells[0].value).toEqual(number(260)); // Saved 70 + 30 + 60 + 100.
    expect(pivots["pivot-2"].layout.cells).toHaveLength(4);
    expect(opened.cell("sheet-3", {row: 1, col: 1})?.value).toEqual(number(260));
    expect(opened.cell("sheet-1", {row: 1, col: 4})?.value).toEqual(number(260)); // E2 GETPIVOTDATA.
    expect(opened.cell("sheet-1", {row: 1, col: 2})?.value).toEqual(number(30)); // C2 is the live source, not 70.
    expect(pivots["pivot-1"].result.cells).toHaveLength(6);
    expect(opened.cell("sheet-1", {row: 0, col: 4})?.value).toEqual(number(120));
  } finally {runtime.dispose();}
});

it("E7 imports the volatile-limits corpus at stamp 1 using perturbed RAND, NOW and TODAY inputs", async () => {
  const variant = await olderCorpus("volatile-limits");
  const evaluations = variant.document.results.formulaEvaluations["sheet-1"];
  expect(evaluations).toHaveLength(7);
  for (const [row, data] of [
    [0, {timeZoneOffsetMinutes: 0, time: 1704196800000, randomSeed: 42}],
    [3, {timeZoneOffsetMinutes: 0, time: 1704196800000, randomSeed: 43}],
    [4, {timeZoneOffsetMinutes: 0, time: 1704304800000, randomSeed: 44}],
  ] as const) {
    const matches = evaluations.filter(cell => cell.row === row && cell.col === 0);
    expect(matches).toHaveLength(1);
    matches[0].data = {...data};
  }
  const runtime = await importVariant(variant);
  try {
    const opened = runtime.snapshot();
    expect(opened.document().results.formulaEvaluations["sheet-1"]).toEqual(evaluations);
    expect(opened.document().results.cells["sheet-1"]).toHaveLength(13);
    // Independent unsigned arithmetic in Python: seed 42 / A1's owner stream gives 3860116136 / 2^32.
    expect(opened.cell("sheet-1", {row: 0, col: 0})?.value).toEqual(number(0.8987533245235682));
    // Gregorian days from 1899-12-30: 2024-01-02 noon = 45293.5; 2024-01-03 18:00 truncates to 45294.
    expect(opened.cell("sheet-1", {row: 3, col: 0})?.value).toEqual(number(45293.5));
    expect(opened.cell("sheet-1", {row: 4, col: 0})?.value).toEqual(number(45294));
    expect(opened.cell("sheet-1", {row: 0, col: 7})?.value).toEqual({kind: "error", type: "#CALC!"});
  } finally {runtime.dispose();}
});

it("E8 imports spills-cycles at stamp 1 honouring D7's perturbed claim on E7 over newcomer E6", async () => {
  const variant = await olderCorpus("spills-cycles");
  const cells = variant.document.results.cells["sheet-1"];
  expect(cells).toHaveLength(40);
  const at = (row: number, col: number) => {
    const matches = cells.filter(cell => cell.row === row && cell.col === col);
    expect(matches).toHaveLength(1);
    return matches[0];
  };
  expect(at(5, 4).data).toEqual({value: number(10), spill: {kind: "anchor", height: 2, width: 1}});
  expect(at(6, 3).data).toEqual({value: {kind: "error", type: "#SPILL!"}});
  expect(at(6, 4).data).toEqual({value: number(20), spill: {kind: "child", anchor: {row: 5, col: 4}}});
  // Save the alternative live history: D7 already held E7 when E6 arrived.
  at(5, 4).data = {value: {kind: "error", type: ErrorType.SPILL}};
  at(6, 3).data = {value: number(1), spill: {kind: "anchor", height: 1, width: 2}};
  at(6, 4).data = {value: number(2), spill: {kind: "child", anchor: {row: 6, col: 3}}};
  const runtime = await importVariant(variant);
  try {
    // Q2: retained claims are inputs. This intentionally differs from fresh newcomers (E6 wins E7).
    expect(runtime.snapshot().document().results.cells["sheet-1"]).toEqual(cells);
    expect(runtime.snapshot().cell("sheet-1", {row: 5, col: 4})?.value).toEqual({kind: "error", type: "#SPILL!"});
    expect(runtime.snapshot().cell("sheet-1", {row: 6, col: 3})?.value).toEqual(number(1));
    expect(runtime.snapshot().cell("sheet-1", {row: 6, col: 4})?.value).toEqual(number(2));
  } finally {runtime.dispose();}
});

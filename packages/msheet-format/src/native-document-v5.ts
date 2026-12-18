import {packAuthoredCellPages, authoredPageFormulaCoordinates, type AuthoredCellPages, type WorkbookRecalculationInput, type WorkbookSnapshot, type WorkbookDocumentReader, type WorkbookDocumentRecords, type WorkbookDocumentCell} from "@msheet/workbook-runtime";
import {appendRun, array, assertJson, decodeRuns, fresh, InternTable, internEntry, invalidWire, keys, object} from "./cell-columns";

type RecordCell = {row: number; col: number; data: Record<string, unknown>};
/** Metadata key order is independent of command construction versus decoding.
 * Column arrays stay untouched; this never walks calculated values. */
function canonicalMetadata<T>(input: T): T {
  if (!input || typeof input !== "object") return input;
  if (Array.isArray(input)) return input.map(canonicalMetadata) as T;
  return Object.fromEntries(Object.entries(input).sort(([left], [right]) => left < right ? -1 : left > right ? 1 : 0)
    .map(([key, value]) => [key, canonicalMetadata(value)])) as T;
}
function evaluationPair(cell: RecordCell) {
  keys(cell.data, ["time", "randomSeed", "timeZoneOffsetMinutes"]);
  if (typeof cell.data.time !== "number" || !Number.isFinite(cell.data.time) || typeof cell.data.randomSeed !== "number" || !Number.isFinite(cell.data.randomSeed) || !Number.isFinite(cell.data.timeZoneOffsetMinutes))
    invalidWire("Invalid native formula evaluation pair.");
}

function checkedEvaluations(pages: AuthoredCellPages, evaluations: Iterable<RecordCell>, compare: WorkbookDocumentReader["compareCoordinates"]): Iterable<RecordCell> {
  const formulas = authoredPageFormulaCoordinates(pages).sort(compare);
  return {*[Symbol.iterator]() {
    let index = 0;
    for (const cell of evaluations) {
      if (index >= formulas.length || compare(formulas[index++], cell) !== 0) invalidWire("Native formula evaluation has no unique formula.");
      evaluationPair(cell); yield cell;
    }
    if (index !== formulas.length) invalidWire("Native formula is missing its evaluation.");
  }};
}
function recordStream(input: unknown, allowUndefined = false): Iterable<RecordCell> {
  return {*[Symbol.iterator]() {
    for (const value of input as Iterable<RecordCell>) {
      const record = object(value); keys(record, ["row", "col", "data"]);
      assertJson(record.data, undefined, allowUndefined); object(record.data); yield value;
    }
  }};
}
/** Native v5 shares detached authored pages (including literal text runs) with runtime storage. Calculation
 * results remain absent; all retained v5 semantic replay inputs remain exact. */
export function encodeNativeDocumentV5(document: ReturnType<WorkbookSnapshot["document"]>) {
  const {sheets, results, ...workbook} = document;
  const {cells, pivots: _pivots, formulaEvaluations: _evaluations, ...metadata} = results;
  assertJson(workbook); assertJson(metadata);
  const spillClaims = Object.fromEntries(Object.entries(cells).map(([id, values]) => [id,
    values.flatMap(cell => cell.data.spill?.kind === "anchor"
      ? [{row: cell.row, col: cell.col, data: {height: cell.data.spill.height, width: cell.data.spill.width}}] : [])]));
  // Full-document callers already have materialized authored graphs. Prepared
  // readers below project the actual packed payload without this packing step.
  return finishEncoding(planEncodeDocument(document, id => packAuthoredCellPages(recordStream(sheets[id].cells, true) as unknown as Iterable<WorkbookDocumentCell>), spillClaims,
    (a, b) => compareCoordinates(a, b)));
}
function compareRadixKeys(left: number, right: number): number {
  if (left === right) return 0;
  for (let place = 1; place <= 2 ** 52; place *= 16) {
    const difference = Math.floor(left / place) % 16 - Math.floor(right / place) % 16;
    if (difference) return difference;
  }
  return 0;
}
const compareCoordinates = (a: {row: number; col: number}, b: {row: number; col: number}) => compareRadixKeys(a.row, b.row) || compareRadixKeys(a.col, b.col);

export function encodeNativeDocumentReader(reader: WorkbookDocumentReader) {
  return finishEncoding(planEncodeNativeDocumentReader(reader));
}
function* planEncodeDocument(document: WorkbookDocumentRecords, pages: (id: string) => AuthoredCellPages,
  spillClaims: Readonly<Record<string, Iterable<{row: number; col: number; data: {height: number; width: number}}>>>, compare: WorkbookDocumentReader["compareCoordinates"]) {
  const {sheets, results, ...workbook} = document;
  const {cells: _cells, pivots: _pivots, formulaEvaluations: _evaluations, ...metadata} = results;
  assertJson(workbook); assertJson(metadata);
  const encodedSheets: Record<string, unknown> = Object.create(null), encodedEvaluations: Record<string, unknown> = Object.create(null);
  for (const [id, sheet] of Object.entries(sheets)) {
    yield;
    if (!Object.hasOwn(spillClaims, id) || !Object.hasOwn(results.formulaEvaluations, id)) invalidWire("Native sheet is missing replay columns.");
    const {cells: _cells, ...metadata} = sheet; assertJson(metadata);
    const authoredPages = pages(id); assertJson(authoredPages);
    encodedSheets[id] = {...canonicalMetadata(metadata), cells: authoredPages};
  }
  for (const [id, cells] of Object.entries(results.formulaEvaluations)) {
    yield;
    if (!Object.hasOwn(sheets, id)) invalidWire("Native evaluations have no sheet.");
    const evaluations = checkedEvaluations((encodedSheets[id] as {cells: AuthoredCellPages}).cells, recordStream(cells), compare);
    const pairs = new InternTable<Record<string, unknown>>(), runs: number[] = [], indices: number[] = [];
    let previous: RecordCell | undefined;
    for (const cell of evaluations) {
      appendRun(runs, cell, previous); previous = cell; indices.push(pairs.add(cell.data));
      if (indices.length % 1024 === 0) yield;
    }
    encodedEvaluations[id] = {runs, pairs: pairs.entries, indices};
  }
  const pivots = Object.fromEntries(Object.entries(results.pivots ?? {}).map(([id, pivot]) => [id, {
    sourceSnapshot: pivot.sourceSnapshot, definitionSnapshot: pivot.definitionSnapshot, locale: pivot.locale,
    sourceRevision: pivot.sourceRevision, resultRevision: pivot.resultRevision,
  }]));
  const claims = Object.fromEntries(Object.entries(spillClaims).map(([id, cells]) => [id, Array.from(cells)]));
  assertJson(pivots); assertJson(claims);
  return {workbook: canonicalMetadata(workbook), sheets: encodedSheets, results: {...canonicalMetadata(metadata), spillClaims: claims, pivots: canonicalMetadata(pivots), formulaEvaluations: encodedEvaluations}};
}

/** Native owns envelope/replay compression. Runtime owns page schema and all
 * authored and cross-owner validation, completed before prepared publication. */
export function decodeNativeDocumentV5(input: unknown): WorkbookRecalculationInput {
  assertJson(input);
  const wire = object(input); keys(wire, ["workbook", "sheets", "results"]);
  const workbook = object(wire.workbook);
  if (Object.hasOwn(workbook, "sheets") || Object.hasOwn(workbook, "results")) invalidWire("Invalid native workbook residual.");
  const results = object(wire.results);
  keys(results, ["evaluation", "formulaEvaluations", "spillClaims", "pivots", ...(Object.hasOwn(results, "automaticRows") ? ["automaticRows"] : [])]);
  const sheets: Record<string, unknown> = Object.create(null), formulaEvaluations: Record<string, unknown> = Object.create(null);
  for (const [id, value] of Object.entries(object(wire.sheets))) {
    const sheet = object(value), {cells, ...metadata} = sheet;
    sheets[id] = {...fresh(metadata), cells};
  }
  for (const [id, value] of Object.entries(object(results.formulaEvaluations))) {
    if (!Object.hasOwn(sheets, id)) invalidWire("Native evaluations have no sheet.");
    const columns = object(value); keys(columns, ["runs", "pairs", "indices"]);
    const pairs = array(columns.pairs).map(value => {
      const pair = object(value); evaluationPair({row: 0, col: 0, data: pair}); return pair;
    });
    const indices = array(columns.indices), coords = decodeRuns(columns.runs, [indices.length]);
    formulaEvaluations[id] = Array.from(coords, (coord, index) => ({...coord, data: internEntry(pairs, indices[index])}));
  }
  for (const id of Object.keys(sheets)) if (!Object.hasOwn(formulaEvaluations, id)) invalidWire("Native sheet is missing replay columns.");
  const {formulaEvaluations: _evaluations, ...metadata} = results;
  return {kind: "authored-recalculation", authored: {...fresh(workbook), sheets},
    replay: {...fresh(metadata), formulaEvaluations}} as unknown as WorkbookRecalculationInput;
}

export function* planEncodeNativeDocumentReader(reader: WorkbookDocumentReader) {
  return yield* planEncodeDocument(reader.document, reader.authoredPages, reader.spillClaims, reader.compareCoordinates);
}
function finishEncoding<T>(plan: Generator<void, T, unknown>): T {
  let step = plan.next(); while (!step.done) step = plan.next();
  return step.value;
}

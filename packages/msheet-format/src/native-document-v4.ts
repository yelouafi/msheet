import type {WorkbookRecalculationInput, WorkbookSnapshot, WorkbookDocumentReader, WorkbookDocumentRecords} from "@msheet/workbook-runtime";
import {appendRun, array, assertJson, decodeErrors, decodeRuns, decodeValue, fresh,
  InternTable, internEntry, invalidWire, keys, object, ValueColumns} from "./cell-columns";

type RecordCell = {row: number; col: number; data: Record<string, unknown>};
interface CellColumns {
  runs: number[];
  residuals: Record<string, unknown>[];
  indices: number[];
  values: unknown[];
  inputs: [number, string][];
}
/** Metadata key order is independent of command construction versus decoding.
 * Column arrays stay untouched; this never walks calculated values. */
function canonicalMetadata<T>(input: T): T {
  if (!input || typeof input !== "object") return input;
  if (Array.isArray(input)) return input.map(canonicalMetadata) as T;
  return Object.fromEntries(Object.entries(input).sort(([left], [right]) => left < right ? -1 : left > right ? 1 : 0)
    .map(([key, value]) => [key, canonicalMetadata(value)])) as T;
}
function deriveInput(value: unknown): string {
  if (value === null) return "";
  if (typeof value === "string") return value;
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  const record = object(value);
  return record.kind === "number" ? String(record.value) : String(record.type);
}
function coordinateKey(cell: {row: number; col: number}) {return `${cell.row},${cell.col}`;}
function records(input: unknown): readonly RecordCell[] {
  const result = array(input);
  for (const value of result) {
    const record = object(value); keys(record, ["row", "col", "data"]);
    object(record.data);
  }
  return result as unknown as readonly RecordCell[];
}
function recordStream(input: unknown): Iterable<RecordCell> {
  return {*[Symbol.iterator]() {
    for (const value of input as Iterable<RecordCell>) {
      const record = object(value); keys(record, ["row", "col", "data"]);
      assertJson(record.data); object(record.data); yield value;
    }
  }};
}
function encodeCells(cells: Iterable<RecordCell>, values: ValueColumns): CellColumns {
  const residuals = new InternTable<Record<string, unknown>>();
  const result: CellColumns = {runs: [], residuals: residuals.entries, indices: [], values: [], inputs: []};
  let previous: RecordCell | undefined, index = 0;
  for (const cell of cells) {
    appendRun(result.runs, cell, previous); previous = cell;
    const {content, ...rest} = cell.data;
    const {value, input, formula, ...residualContent} = object(content);
    if (residualContent.kind === "literal") {
      if (typeof input !== "string" || formula !== undefined) invalidWire("Invalid native literal content.");
      result.values.push(values.encode(value));
      if (input !== deriveInput(value)) result.inputs.push([index, input]);
    } else if (residualContent.kind === "formula") {
      if (typeof formula !== "string" || value !== undefined || input !== undefined) invalidWire("Invalid native formula content.");
      result.values.push(formula);
    } else invalidWire("Invalid native content kind.");
    result.indices.push(residuals.add(canonicalMetadata({...rest, content: residualContent})));
    index++;
  }
  return result;
}

/** Reuse already encoded columns for cross-list checks. Runtime records are
 * decoded once; the cursors keep only one logical coordinate at a time. */
function* authoredColumns(columns: CellColumns) {
  let index = 0;
  for (const coord of decodeRuns(columns.runs, [columns.indices.length, columns.values.length])) {
    const content = object(columns.residuals[columns.indices[index]].content);
    yield {...coord, content, value: columns.values[index++]};
  }
}
function decodeCells(input: unknown, errors: ReturnType<typeof decodeErrors>): RecordCell[] {
  const columns = object(input); keys(columns, ["runs", "residuals", "indices", "values", "inputs"]);
  const residuals = array(columns.residuals).map(object), indices = array(columns.indices), values = array(columns.values);
  const coords = decodeRuns(columns.runs, [indices.length, values.length]);
  const inputs = new Map<number, string>();
  for (const entry of array(columns.inputs)) {
    const pair = array(entry);
    if (pair.length !== 2 || typeof pair[0] !== "number" || !Number.isSafeInteger(pair[0]) || pair[0] < 0 || pair[0] >= coords.length ||
        typeof pair[1] !== "string" || inputs.has(pair[0])) invalidWire("Invalid native input exception.");
    inputs.set(pair[0], pair[1]);
  }
  if (new Set(indices).size !== residuals.length) invalidWire("Unused native authored residual.");
  // Validate every intern entry before decoding the referenced authored cells.
  for (const residual of residuals) {
    const content = object(residual.content);
    if (!["literal", "formula"].includes(content.kind as string) || ["value", "input", "formula"].some(key => Object.hasOwn(content, key)))
      invalidWire("Invalid native authored residual.");
  }
  return Array.from(coords, (coord, index) => {
    const residual = internEntry(residuals, indices[index]);
    const content = object(residual.content);
    if (content.kind === "formula") {
      if (typeof values[index] !== "string" || inputs.has(index)) invalidWire("Invalid native formula payload.");
      return {...coord, data: {...residual, content: {...content, formula: values[index]}}};
    }
    const value = decodeValue(values[index], errors);
    return {...coord, data: {...residual, content: {...content, value, input: inputs.get(index) ?? deriveInput(value)}}};
  });
}
function evaluationPair(cell: RecordCell) {
  keys(cell.data, ["time", "randomSeed"]);
  if (typeof cell.data.time !== "number" || !Number.isFinite(cell.data.time) || typeof cell.data.randomSeed !== "number" || !Number.isFinite(cell.data.randomSeed))
    invalidWire("Invalid native formula evaluation pair.");
}
function checkEvaluations(cells: readonly RecordCell[], evaluations: readonly RecordCell[]) {
  const formulas = new Set<string>();
  for (const cell of cells) if (object(cell.data.content).kind === "formula") formulas.add(coordinateKey(cell));
  const seen = new Set<string>();
  for (const cell of evaluations) {
    const key = coordinateKey(cell);
    if (!formulas.has(key) || seen.has(key)) invalidWire("Native formula evaluation has no unique formula.");
    seen.add(key);
    evaluationPair(cell);
  }
  if (seen.size !== formulas.size) invalidWire("Native formula is missing its evaluation.");
}

function* checkedEvaluations(columns: CellColumns, evaluations: Iterable<RecordCell>, compare: WorkbookDocumentReader["compareCoordinates"]) {
  const formulas = (function* () {for (const cell of authoredColumns(columns)) if (cell.content.kind === "formula") yield cell;})();
  try {
    let next = formulas.next();
    for (const cell of evaluations) {
      if (next.done || compare(next.value, cell) !== 0) invalidWire("Native formula evaluation has no unique formula.");
      evaluationPair(cell); next = formulas.next(); yield cell;
    }
    if (!next.done) invalidWire("Native formula is missing its evaluation.");
  } finally {formulas.return(undefined);}
}

/** Native v4 stores authored columns and semantic replay inputs only. */
export function encodeNativeDocumentV4(document: ReturnType<WorkbookSnapshot["document"]>) {
  // Do not traverse calculated payloads: only the spill geometry is retained.
  const {cells, pivots: _pivots, ...metadata} = document.results;
  assertJson({...document, results: metadata});
  const spillClaims = Object.fromEntries(Object.entries(cells).map(([id, values]) => [id,
    values.flatMap(cell => cell.data.spill?.kind === "anchor"
      ? [{row: cell.row, col: cell.col, data: {height: cell.data.spill.height, width: cell.data.spill.width}}] : [])]));
  return encodeDocument(document, records, spillClaims,
    (_sheet, cells, evaluations) => checkEvaluations(cells as readonly RecordCell[], evaluations as readonly RecordCell[]),
    (_columns, cells) => cells);
}

/** Stream authored/evaluation records, reading claim extents from the runtime index. */
export function encodeNativeDocumentReader(reader: WorkbookDocumentReader) {
  const {sheets, results, ...workbook} = reader.document;
  const {cells: _cells, formulaEvaluations: _evaluations, pivots: _pivots, ...metadata} = results;
  assertJson(workbook); assertJson(metadata);
  return encodeDocument(reader.document, recordStream, reader.spillClaims,
    sheet => {const {cells: _cells, ...metadata} = sheet; assertJson(metadata);},
    (columns, cells) => checkedEvaluations(columns, cells, reader.compareCoordinates));
}

function encodeDocument(document: WorkbookDocumentRecords, read: (input: unknown) => Iterable<RecordCell>,
  spillClaims: Readonly<Record<string, Iterable<{row: number; col: number; data: {height: number; width: number}}>>>,
  check: (sheet: WorkbookDocumentRecords["sheets"][string], cells: Iterable<RecordCell>, evaluations: Iterable<RecordCell>) => void,
  evaluationRecords: (columns: CellColumns, cells: Iterable<RecordCell>) => Iterable<RecordCell>) {
  const {sheets, results, ...workbook} = document;
  const values = new ValueColumns();
  const encodedSheets: Record<string, unknown> = Object.create(null);
  const encodedEvaluations: Record<string, unknown> = Object.create(null);
  for (const [id, sheet] of Object.entries(sheets)) {
    const cells = read(sheet.cells), evaluations = read(results.formulaEvaluations[id]);
    check(sheet, cells, evaluations);
    if (!Object.hasOwn(spillClaims, id) || !Object.hasOwn(results.formulaEvaluations, id)) invalidWire("Native sheet is missing replay columns.");
    const {cells: _cells, ...metadata} = sheet;
    encodedSheets[id] = {...canonicalMetadata(metadata), cells: encodeCells(cells, values)};
  }
  for (const [id, cells] of Object.entries(results.formulaEvaluations)) {
    if (!Object.hasOwn(sheets, id)) invalidWire("Native evaluations have no sheet.");
    const evaluations = evaluationRecords((encodedSheets[id] as {cells: CellColumns}).cells, read(cells));
    const pairs = new InternTable<Record<string, unknown>>();
    const runs: number[] = [], indices: number[] = []; let previous: RecordCell | undefined;
    for (const cell of evaluations) {appendRun(runs, cell, previous); previous = cell; indices.push(pairs.add(cell.data));}
    encodedEvaluations[id] = {runs, pairs: pairs.entries, indices};
  }
  const pivots = Object.fromEntries(Object.entries(results.pivots ?? {}).map(([id, pivot]) => [id, {
    sourceSnapshot: pivot.sourceSnapshot, definitionSnapshot: pivot.definitionSnapshot, locale: pivot.locale,
    sourceRevision: pivot.sourceRevision, resultRevision: pivot.resultRevision,
  }]));
  const claims = Object.fromEntries(Object.entries(spillClaims).map(([id, cells]) => [id, Array.from(cells)]));
  assertJson(pivots); assertJson(claims);
  const {cells: _cells, pivots: _pivots, formulaEvaluations: _evaluations, ...metadata} = results;
  return {workbook: canonicalMetadata(workbook), sheets: encodedSheets, results: {...canonicalMetadata(metadata), spillClaims: claims, pivots: canonicalMetadata(pivots), formulaEvaluations: encodedEvaluations}, errors: values.errors.entries};
}

/** Structural decoding precedes the runtime-owned replay boundary validation. */
export function decodeNativeDocumentV4(input: unknown): WorkbookRecalculationInput {
  assertJson(input);
  const wire = object(input); keys(wire, ["workbook", "sheets", "results", "errors"]);
  const workbook = object(wire.workbook);
  if (Object.hasOwn(workbook, "sheets") || Object.hasOwn(workbook, "results")) invalidWire("Invalid native workbook residual.");
  const results = object(wire.results), errors = decodeErrors(wire.errors);
  keys(results, ["evaluation", "formulaEvaluations", "spillClaims", "pivots", "filteredRows", ...(Object.hasOwn(results, "automaticRows") ? ["automaticRows"] : [])]);
  const sheets: Record<string, unknown> = Object.create(null), formulaEvaluations: Record<string, unknown> = Object.create(null);
  const authoredCells = new Map<string, RecordCell[]>();
  for (const [id, value] of Object.entries(object(wire.sheets))) {
    const sheet = object(value), decoded = decodeCells(sheet.cells, errors);
    const {cells: _columns, ...metadata} = sheet;
    sheets[id] = {...fresh(metadata), cells: decoded};
    authoredCells.set(id, decoded);
  }
  for (const [id, value] of Object.entries(object(results.formulaEvaluations))) {
    const columns = object(value); keys(columns, ["runs", "pairs", "indices"]);
    const pairs = array(columns.pairs).map(value => {
      const pair = object(value); keys(pair, ["time", "randomSeed"]);
      if (typeof pair.time !== "number" || !Number.isFinite(pair.time) || typeof pair.randomSeed !== "number" || !Number.isFinite(pair.randomSeed)) invalidWire("Invalid native formula evaluation pair.");
      return pair;
    });
    const indices = array(columns.indices), coords = decodeRuns(columns.runs, [indices.length]);
    const evaluations = Array.from(coords, (coord, index) => ({...coord, data: internEntry(pairs, indices[index])}));
    const authored = authoredCells.get(id);
    if (!authored) invalidWire("Native evaluations have no sheet.");
    checkEvaluations(authored, evaluations);
    formulaEvaluations[id] = evaluations;
  }
  for (const [id, authored] of authoredCells) {
    if (!Object.hasOwn(formulaEvaluations, id)) invalidWire("Native sheet is missing replay columns.");
    checkEvaluations(authored, formulaEvaluations[id] as RecordCell[]);
  }
  const {formulaEvaluations: _evaluations, ...metadata} = results;
  return {kind: "authored-recalculation", authored: {...fresh(workbook), sheets},
    replay: {...fresh(metadata), formulaEvaluations}} as unknown as WorkbookRecalculationInput;
}

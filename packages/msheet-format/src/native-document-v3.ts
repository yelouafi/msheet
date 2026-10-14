import type {WorkbookDocument, WorkbookSnapshot, WorkbookDocumentReader, WorkbookDocumentRecords} from "@msheet/workbook-runtime";
import {appendRun, array, assertJson, decodeErrors, decodeRuns, decodeValue, equalJson, fresh,
  InternTable, internEntry, invalidWire, keys, object, ValueColumns} from "./cell-columns";

type RecordCell = {row: number; col: number; data: Record<string, unknown>};
interface CellColumns {
  runs: number[];
  residuals: Record<string, unknown>[];
  indices: number[];
  values: unknown[];
  inputs: [number, string][];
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
function authoredMap(cells: readonly RecordCell[]) {
  const result = new Map<string, Record<string, unknown>>();
  for (const cell of cells) {
    const key = coordinateKey(cell);
    if (result.has(key)) invalidWire("Duplicate native authored coordinate.");
    result.set(key, object(cell.data.content));
  }
  return result;
}
function encodeCells(cells: Iterable<RecordCell>, values: ValueColumns, authored?: (cell: RecordCell) => Record<string, unknown> | undefined): CellColumns {
  const residuals = new InternTable<Record<string, unknown>>();
  const result: CellColumns = {runs: [], residuals: residuals.entries, indices: [], values: [], inputs: []};
  let previous: RecordCell | undefined, index = 0;
  for (const cell of cells) {
    appendRun(result.runs, cell, previous); previous = cell;
    if (authored) {
      const {value, ...residual} = cell.data;
      const literal = authored(cell);
      // [] is a distinct same-as-authored-literal tag. Missing results have no row.
      result.values.push(literal?.kind === "literal" && equalJson(value, literal.value) ? [] : values.encode(value));
      result.indices.push(residuals.add(residual));
    } else {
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
      result.indices.push(residuals.add({...rest, content: residualContent}));
    }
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
function orderedAuthored(columns: CellColumns, values: ValueColumns, compare: WorkbookDocumentReader["compareCoordinates"]) {
  const iterator = authoredColumns(columns); let next = iterator.next();
  return {get(cell: RecordCell) {
    while (!next.done && compare(next.value, cell) < 0) next = iterator.next();
    return !next.done && compare(next.value, cell) === 0 && next.value.content.kind === "literal"
      ? {kind: "literal", value: decodeValue(next.value.value, values.errors.entries)} : undefined;
  }, close() {iterator.return(undefined);}};
}
function decodeCells(input: unknown, errors: ReturnType<typeof decodeErrors>, authored?: Map<string, Record<string, unknown>>): RecordCell[] {
  const columns = object(input); keys(columns, ["runs", "residuals", "indices", "values", "inputs"]);
  const residuals = array(columns.residuals).map(object), indices = array(columns.indices), values = array(columns.values);
  const coords = decodeRuns(columns.runs, [indices.length, values.length]);
  const inputs = new Map<number, string>();
  for (const entry of array(columns.inputs)) {
    const pair = array(entry);
    if (authored || pair.length !== 2 || typeof pair[0] !== "number" || !Number.isSafeInteger(pair[0]) || pair[0] < 0 || pair[0] >= coords.length ||
        typeof pair[1] !== "string" || inputs.has(pair[0])) invalidWire("Invalid native input exception.");
    inputs.set(pair[0], pair[1]);
  }
  // Validate even unused intern entries; removed payload fields cannot sneak in.
  for (const residual of residuals) {
    if (authored) {
      if (Object.hasOwn(residual, "value")) invalidWire("Invalid native result residual.");
    } else {
      const content = object(residual.content);
      if (!["literal", "formula"].includes(content.kind as string) || ["value", "input", "formula"].some(key => Object.hasOwn(content, key)))
        invalidWire("Invalid native authored residual.");
    }
  }
  return Array.from(coords, (coord, index) => {
    const residual = internEntry(residuals, indices[index]);
    if (authored) {
      const tag = values[index], literal = authored.get(coordinateKey(coord));
      let value: unknown;
      if (Array.isArray(tag) && tag.length === 0) {
        if (literal?.kind !== "literal") invalidWire("Native literal-cache tag has no authored literal.");
        value = fresh(literal.value);
      } else value = decodeValue(tag, errors);
      return {...coord, data: {...residual, value}};
    }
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

/** Map only the three cell record lists. All other document fields remain JSON. */
export function encodeNativeDocumentV3(document: ReturnType<WorkbookSnapshot["document"]>) {
  assertJson(document);
  return encodeDocument(document, records, (_sheet, cells, evaluations) => checkEvaluations(cells as readonly RecordCell[], evaluations as readonly RecordCell[]),
    cells => {const map = authoredMap(records(cells)); return {get: (cell: RecordCell) => map.get(coordinateKey(cell))};},
    (_columns, cells) => cells);
}

/** Encode the same v3 mapping from a fully validated runtime read capability. */
export function encodeNativeDocumentReader(reader: WorkbookDocumentReader) {
  const {sheets, results, ...workbook} = reader.document;
  const {cells: _cells, formulaEvaluations: _evaluations, ...metadata} = results;
  assertJson(workbook); assertJson(metadata);
  return encodeDocument(reader.document, recordStream,
    sheet => {const {cells: _cells, ...metadata} = sheet; assertJson(metadata);},
    (_cells, columns, values) => orderedAuthored(columns, values, reader.compareCoordinates),
    (columns, cells) => checkedEvaluations(columns, cells, reader.compareCoordinates));
}

type RecordLookup = {get(cell: RecordCell): Record<string, unknown> | undefined; close?(): void};
function encodeDocument(document: WorkbookDocumentRecords, read: (input: unknown) => Iterable<RecordCell>,
  check: (sheet: WorkbookDocumentRecords["sheets"][string], cells: Iterable<RecordCell>, evaluations: Iterable<RecordCell>) => void,
  lookup: (cells: unknown, columns: CellColumns, values: ValueColumns) => RecordLookup,
  evaluationRecords: (columns: CellColumns, cells: Iterable<RecordCell>) => Iterable<RecordCell>) {
  const {sheets, results, ...workbook} = document;
  const values = new ValueColumns();
  const encodedSheets: Record<string, unknown> = Object.create(null);
  const encodedResults: Record<string, unknown> = Object.create(null);
  const encodedEvaluations: Record<string, unknown> = Object.create(null);
  for (const [id, sheet] of Object.entries(sheets)) {
    const cells = read(sheet.cells), evaluations = read(results.formulaEvaluations[id]);
    check(sheet, cells, evaluations);
    if (!Object.hasOwn(results.cells, id) || !Object.hasOwn(results.formulaEvaluations, id)) invalidWire("Native sheet is missing result columns.");
    encodedSheets[id] = {...sheet, cells: encodeCells(cells, values)};
  }
  for (const [id, cells] of Object.entries(results.cells)) {
    if (!Object.hasOwn(sheets, id)) invalidWire("Native results have no sheet.");
    const authored = lookup(sheets[id].cells, (encodedSheets[id] as {cells: CellColumns}).cells, values);
    try {encodedResults[id] = encodeCells(read(cells), values, authored.get);}
    finally {authored.close?.();}
  }
  for (const [id, cells] of Object.entries(results.formulaEvaluations)) {
    if (!Object.hasOwn(sheets, id)) invalidWire("Native evaluations have no sheet.");
    const evaluations = evaluationRecords((encodedSheets[id] as {cells: CellColumns}).cells, read(cells));
    const pairs = new InternTable<Record<string, unknown>>();
    const runs: number[] = [], indices: number[] = []; let previous: RecordCell | undefined;
    for (const cell of evaluations) {appendRun(runs, cell, previous); previous = cell; indices.push(pairs.add(cell.data));}
    encodedEvaluations[id] = {runs, pairs: pairs.entries, indices};
  }
  return {workbook, sheets: encodedSheets, results: {...results, cells: encodedResults, formulaEvaluations: encodedEvaluations}, errors: values.errors.entries};
}

/** Structural validation precedes the adapter's mandatory semantic validation. */
export function decodeNativeDocumentV3(input: unknown): WorkbookDocument {
  assertJson(input);
  const wire = object(input); keys(wire, ["workbook", "sheets", "results", "errors"]);
  const workbook = object(wire.workbook);
  if (Object.hasOwn(workbook, "sheets") || Object.hasOwn(workbook, "results")) invalidWire("Invalid native workbook residual.");
  const results = object(wire.results), errors = decodeErrors(wire.errors);
  const sheets: Record<string, unknown> = Object.create(null), cells: Record<string, unknown> = Object.create(null), formulaEvaluations: Record<string, unknown> = Object.create(null);
  const authoredCells = new Map<string, RecordCell[]>();
  for (const [id, value] of Object.entries(object(wire.sheets))) {
    const sheet = object(value), decoded = decodeCells(sheet.cells, errors);
    const {cells: _columns, ...metadata} = sheet;
    sheets[id] = {...fresh(metadata), cells: decoded};
    authoredCells.set(id, decoded);
  }
  for (const [id, value] of Object.entries(object(results.cells))) {
    const authored = authoredCells.get(id);
    if (!authored) invalidWire("Native results have no sheet.");
    cells[id] = decodeCells(value, errors, authoredMap(authored));
  }
  for (const [id, value] of Object.entries(object(results.formulaEvaluations))) {
    const columns = object(value); keys(columns, ["runs", "pairs", "indices"]);
    const pairs = array(columns.pairs).map(value => {
      const pair = object(value); keys(pair, ["time", "randomSeed"]);
      if (typeof pair.time !== "number" || typeof pair.randomSeed !== "number") invalidWire("Invalid native formula evaluation pair.");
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
    if (!Object.hasOwn(cells, id) || !Object.hasOwn(formulaEvaluations, id)) invalidWire("Native sheet is missing result columns.");
    checkEvaluations(authored, formulaEvaluations[id] as RecordCell[]);
  }
  const {cells: _cells, formulaEvaluations: _evaluations, ...resultMetadata} = results;
  return {...fresh(workbook), sheets, results: {...fresh(resultMetadata), cells, formulaEvaluations}} as unknown as WorkbookDocument;
}

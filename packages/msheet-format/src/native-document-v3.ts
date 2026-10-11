import type {WorkbookDocument, WorkbookSnapshot} from "@msheet/workbook-runtime";
import {array, assertJson, decodeErrors, decodeRuns, decodeValue, encodeRuns, equalJson, fresh,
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
function records(input: unknown): RecordCell[] {
  return array(input).map(value => {
    const record = object(value); keys(record, ["row", "col", "data"]);
    return {...record, data: object(record.data)} as RecordCell;
  });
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
function encodeCells(cells: RecordCell[], values: ValueColumns, authored?: Map<string, Record<string, unknown>>): CellColumns {
  const residuals = new InternTable<Record<string, unknown>>();
  const result: CellColumns = {runs: encodeRuns(cells), residuals: residuals.entries, indices: [], values: [], inputs: []};
  for (const [index, cell] of cells.entries()) {
    if (authored) {
      const {value, ...residual} = cell.data;
      const literal = authored.get(coordinateKey(cell));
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
  }
  return result;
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
  return coords.map((coord, index) => {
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
function checkEvaluations(cells: RecordCell[], evaluations: RecordCell[]) {
  const formulas = new Set(cells.filter(cell => object(cell.data.content).kind === "formula").map(coordinateKey));
  const seen = new Set<string>();
  for (const cell of evaluations) {
    const key = coordinateKey(cell);
    if (!formulas.has(key) || seen.has(key)) invalidWire("Native formula evaluation has no unique formula.");
    seen.add(key);
    keys(cell.data, ["time", "randomSeed"]);
    if (typeof cell.data.time !== "number" || !Number.isFinite(cell.data.time) || typeof cell.data.randomSeed !== "number" || !Number.isFinite(cell.data.randomSeed))
      invalidWire("Invalid native formula evaluation pair.");
  }
  if (seen.size !== formulas.size) invalidWire("Native formula is missing its evaluation.");
}

/** Map only the three cell record lists. All other document fields remain JSON. */
export function encodeNativeDocumentV3(document: ReturnType<WorkbookSnapshot["document"]>) {
  assertJson(document);
  const {sheets, results, ...workbook} = document;
  const values = new ValueColumns();
  const encodedSheets: Record<string, unknown> = Object.create(null);
  const encodedResults: Record<string, unknown> = Object.create(null);
  const encodedEvaluations: Record<string, unknown> = Object.create(null);
  const maps = new Map<string, Map<string, Record<string, unknown>>>();
  for (const [id, sheet] of Object.entries(sheets)) {
    const cells = records(sheet.cells), evaluations = records(results.formulaEvaluations[id]);
    checkEvaluations(cells, evaluations);
    if (!Object.hasOwn(results.cells, id)) invalidWire("Native sheet is missing result columns.");
    maps.set(id, authoredMap(cells));
    encodedSheets[id] = {...sheet, cells: encodeCells(cells, values)};
  }
  for (const [id, cells] of Object.entries(results.cells)) {
    const authored = maps.get(id);
    if (!authored) invalidWire("Native results have no sheet.");
    encodedResults[id] = encodeCells(records(cells), values, authored);
  }
  for (const [id, cells] of Object.entries(results.formulaEvaluations)) {
    if (!maps.has(id)) invalidWire("Native evaluations have no sheet.");
    const evaluations = records(cells), pairs = new InternTable<Record<string, unknown>>();
    encodedEvaluations[id] = {runs: encodeRuns(evaluations), pairs: pairs.entries, indices: evaluations.map(cell => pairs.add(cell.data))};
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
  const maps = new Map<string, Map<string, Record<string, unknown>>>();
  const authoredCells = new Map<string, RecordCell[]>();
  for (const [id, value] of Object.entries(object(wire.sheets))) {
    const sheet = object(value), decoded = decodeCells(sheet.cells, errors);
    const {cells: _columns, ...metadata} = sheet;
    sheets[id] = {...fresh(metadata), cells: decoded};
    authoredCells.set(id, decoded); maps.set(id, authoredMap(decoded));
  }
  for (const [id, value] of Object.entries(object(results.cells))) {
    const authored = maps.get(id);
    if (!authored) invalidWire("Native results have no sheet.");
    cells[id] = decodeCells(value, errors, authored);
  }
  for (const [id, value] of Object.entries(object(results.formulaEvaluations))) {
    const columns = object(value); keys(columns, ["runs", "pairs", "indices"]);
    const pairs = array(columns.pairs).map(value => {
      const pair = object(value); keys(pair, ["time", "randomSeed"]);
      if (typeof pair.time !== "number" || typeof pair.randomSeed !== "number") invalidWire("Invalid native formula evaluation pair.");
      return pair;
    });
    const indices = array(columns.indices), coords = decodeRuns(columns.runs, [indices.length]);
    const evaluations = coords.map((coord, index) => ({...coord, data: internEntry(pairs, indices[index])}));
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

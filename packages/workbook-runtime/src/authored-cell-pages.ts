import type {WorkbookDocumentCell} from "./workbook-document";
import type {AuthoredCell} from "./model/workbook";
import type {CalculationBudget} from "./model/calculation-limits";
import {validateDocumentFormula, validateDocumentSourceFields} from "./model/document-content";
import {validateDocumentError, validateDocumentNumeric} from "./model/document-value";
import {readDocumentRecord} from "./model/document-record";
import {decodeDocumentAuthoredCell} from "./features/document-authored-cells";
import {PackedGraphCodec, packedGraphStringIsFixed, type Field, type Template, type PackedGraph} from "./internal/packed-graph";
import {PackedCellCodec} from "./internal/packed-cell-codec";
import {cellDirectory, createCellStoreRoot, type CellBlock} from "./internal/cell-store-root";
import {adoptCellBlock, blockValues, consumeBlockPayload, hasBlockOffset} from "./internal/cell-store-block";
import {compareRadixKeys, type CellStore} from "./internal/cell-store";
import {assertIndex, numericEntriesInRange, planChangeNumeric, type NumericChange, type NumericTree} from "./internal/numeric-tree";
import {ownData, type Immutable} from "./internal/owned-data";

/** Detached, data-only 64-row column pages. Numeric/text starts are explicit
 * whenever slot shapes differ in size; uniform slots use arithmetic offsets.
 * The final starts channel includes object starts used by ordinary graph reads. */
export type AuthoredGraphPage = readonly [col: number, band: number, low: number, high: number,
  templates: number | readonly number[], numbers: readonly number[], texts: readonly string[], starts: readonly number[]];
export type AuthoredRecordPage = readonly [col: number, band: number, low: number, high: number, records: readonly Immutable<AuthoredCell>[]];
export interface AuthoredCellPages {
  readonly version: 1;
  readonly templates: readonly Template[];
  readonly pages: readonly (AuthoredGraphPage | AuthoredRecordPage)[];
}
const graphs = new PackedGraphCodec<AuthoredCell>(false);
function invalid(): never {throw new TypeError("Invalid authored cell page.");}
function uint(value: unknown, max = Number.MAX_SAFE_INTEGER): value is number {
  return typeof value === "number" && Number.isSafeInteger(value) && value >= 0 && value <= max;
}
function list(value: unknown): unknown[] {
  if (!Array.isArray(value)) invalid();
  for (let index = 0; index < value.length; index++) {
    const field = Object.getOwnPropertyDescriptor(value, String(index)); if (!field || !("value" in field)) invalid();
  }
  return value;
}
function canonicalRecord<T>(input: T): T {
  if (!input || typeof input !== "object") return input;
  if (Array.isArray(input)) return input.map(canonicalRecord) as T;
  return Object.fromEntries(Object.entries(input).sort(([a], [b]) => a < b ? -1 : a > b ? 1 : 0)
    .map(([key, value]) => [key, canonicalRecord(value)])) as T;
}
function containsUndefined(input: unknown): boolean {
  if (input === undefined) return true;
  return !!input && typeof input === "object" && Object.values(input).some(containsUndefined);
}
function population(mask: number): number {
  let count = 0; for (let index = 0; index < 32; index++) count += (mask >>> index) & 1; return count;
}

/** Canonical graph topology and channel order without expanding a cell graph.
 * Sorting properties also reconciles command construction and document decoding. */
function canonicalTemplate(source: Template) {
  const nodes: {length: number; fields: (readonly [string, Field])[]}[] = [];
  const ids = new Map<number, number>(), numbers: number[] = [], texts: number[] = [];
  function field(shape: Field): Field {
    if (shape[0] === 2) {const id = numbers.length; numbers.push(shape[1]); return [2, id];}
    if (shape[0] === 3) {const id = texts.length; texts.push(shape[1]); return [3, id];}
    if (shape[0] !== 4) return shape;
    const retained = ids.get(shape[1]); if (retained !== undefined) return [4, retained];
    const id = nodes.length, original = source.nodes[shape[1]];
    ids.set(shape[1], id); nodes.push({length: original.length, fields: []});
    nodes[id].fields = [...original.fields].sort(([a], [b]) => a < b ? -1 : a > b ? 1 : 0).map(([key, shape]) => [key, field(shape)]);
    return [4, id];
  }
  const root = field(source.root);
  return {template: {root, nodes, numbers: numbers.length, texts: texts.length}, numbers, texts};
}

/** One canonical emitter shared by actual private blocks and ordinary document
 * groups. It retains detached DTOs and shape plans, never input packs/records. */
function createPageProjection() {
  const templates: Template[] = [], ids = new Map<string, number>();
  const plans = new Map<Template, ReturnType<typeof canonicalTemplate> & {id: number}>();
  const pages: (AuthoredGraphPage | AuthoredRecordPage)[] = [];
  return {
    add(col: number, band: number, low: number, high: number, pack?: PackedGraph<AuthoredCell>, records?: readonly Immutable<AuthoredCell>[]) {
      if (!pack) {
        if (!containsUndefined(records)) {pages.push([col, band, low, high, records!.map(canonicalRecord)]); return;}
        // JSON cannot retain own undefined properties. Rare reference pages
        // reuse graph wire, then return to reference storage on import.
        pack = graphs.pack(records!);
      }
      const numbers: number[] = [], texts: string[] = [], starts: number[] = [], templateIds: number[] = [];
      let numberStart = 0, textStart = 0, objectStart = 0;
      for (let slot = 0; slot < pack.count; slot++) {
        const source = Array.isArray(pack.templates) ? pack.templates[slot] : pack.templates as Template;
        let plan = plans.get(source);
        if (!plan) {
          const canonical = canonicalTemplate(source), key = JSON.stringify(canonical.template); let id = ids.get(key);
          if (id === undefined) {id = templates.length; ids.set(key, id); templates.push(canonical.template);}
          plan = {...canonical, id}; plans.set(source, plan);
        }
        templateIds.push(plan.id); starts.push(numbers.length, texts.length, objectStart);
        const ns = pack.starts ? pack.starts[slot * 3] : numberStart, ts = pack.starts ? pack.starts[slot * 3 + 1] : textStart;
        for (const index of plan.numbers) numbers.push(pack.numbers[ns + index]);
        for (const index of plan.texts) texts.push(pack.texts[ts + index]);
        numberStart += source.numbers; textStart += source.texts; objectStart += source.nodes.length;
      }
      const uniform = templateIds.every(id => id === templateIds[0]);
      const first = templates[templateIds[0]], uniformSizes = templateIds.every(id => {
        const template = templates[id]; return template.numbers === first.numbers && template.texts === first.texts && template.nodes.length === first.nodes.length;
      });
      pages.push([col, band, low, high, uniform ? templateIds[0] : templateIds, numbers, texts, uniformSizes ? [] : starts]);
    },
    finish(): AuthoredCellPages {return {version: 1, templates, pages};},
  };
}

/** Private store projection; no graph reads/captures/repacking for packed blocks. */
export function projectAuthoredCellPages(store: CellStore<AuthoredCell>): AuthoredCellPages {
  const projection = createPageProjection();
  for (const [col, bands] of numericEntriesInRange(cellDirectory(store), 0, Number.MAX_SAFE_INTEGER))
    for (const [band, block] of numericEntriesInRange<CellBlock<AuthoredCell>>(bands as NumericTree<CellBlock<AuthoredCell>>, 0, Number.MAX_SAFE_INTEGER)) {
      const pack = consumeBlockPayload(block, 0, payload => payload.packedGraph);
      projection.add(col, band, block.low, block.high, pack, pack ? undefined : [...blockValues(block)]);
    }
  return projection.finish();
}

/** Ordinary snapshots/workers keep their full document contract. Group borrowed
 * records directly into pages, owning at most one group before capture. There
 * is no temporary runtime store/directory or additional full expanded copy. */
export function packAuthoredCellPages(cells: Iterable<WorkbookDocumentCell>): AuthoredCellPages {
  const columns = new Map<number, Map<number, {low: number; high: number; slots: Immutable<AuthoredCell>[]}>>();
  for (const {row, col, data} of cells) {
    assertIndex(row); assertIndex(col);
    let bands = columns.get(col); if (!bands) {bands = new Map(); columns.set(col, bands);}
    const band = Math.floor(row / 64), offset = row % 64;
    let page = bands.get(band); if (!page) {page = {low: 0, high: 0, slots: []}; bands.set(band, page);}
    if (hasBlockOffset(page, offset)) throw new TypeError("Duplicate document cell coordinate.");
    if (offset < 32) page.low = (page.low | (1 << offset)) >>> 0;
    else page.high = (page.high | (1 << (offset - 32))) >>> 0;
    page.slots[offset] = data;
  }
  const projection = createPageProjection();
  try {
    for (const [col, bands] of [...columns].sort(([a], [b]) => compareRadixKeys(a, b)))
      for (const [band, page] of [...bands].sort(([a], [b]) => compareRadixKeys(a, b))) {
        const records: Immutable<AuthoredCell>[] = [];
        for (let offset = 0; offset < 64; offset++) if (hasBlockOffset(page, offset)) records.push(ownData(page.slots[offset]));
        projection.add(col, band, page.low, page.high, records.length >= 8 ? graphs.pack(records) : undefined, records);
        page.slots.length = 0;
      }
    return projection.finish();
  } finally {columns.clear();}
}

function decodeTemplate(input: unknown): Template {
  const record = readDocumentRecord(input, ["root", "nodes", "numbers", "texts"]);
  const nodes = list(record.nodes);
  if (!uint(record.numbers, 0xffffffff) || !uint(record.texts, 0xffffffff)) invalid();
  const numberIds = new Set<number>(), textIds = new Set<number>(), reached = new Set<number>(), visiting = new Set<number>();
  function field(input: unknown): void {
    const shape = list(input), tag = shape[0];
    if (tag === 0 && shape.length === 1) return;
    if (shape.length !== 2) invalid();
    if (tag === 1 && (shape[1] === null || typeof shape[1] === "string" || typeof shape[1] === "boolean")) return;
    if (tag === 2 && uint(shape[1], (record.numbers as number) - 1)) {if (numberIds.has(shape[1])) invalid(); numberIds.add(shape[1]); return;}
    if (tag === 3 && uint(shape[1], (record.texts as number) - 1)) {if (textIds.has(shape[1])) invalid(); textIds.add(shape[1]); return;}
    if (tag !== 4 || !uint(shape[1], nodes.length - 1)) invalid();
    const id = shape[1]; if (visiting.has(id) || visiting.size >= 64) invalid(); if (reached.has(id)) return;
    visiting.add(id); reached.add(id);
    const node = readDocumentRecord(nodes[id], ["length", "fields"]);
    if (node.length !== -1 && !uint(node.length, 0xffffffff)) invalid();
    const keys = new Set<string>();
    for (const entry of list(node.fields)) {
      const pair = list(entry);
      if (pair.length !== 2 || typeof pair[0] !== "string" || keys.has(pair[0]) || pair[0] === "__proto__") invalid();
      if (node.length !== -1 && (!/^(0|[1-9][0-9]*)$/.test(pair[0]) || !uint(Number(pair[0]), (node.length as number) - 1))) invalid();
      const shape = list(pair[1]);
      // Other placements can represent the same string but would re-encode
      // differently after an ordinary document capture. Producers share this
      // exact codec policy; reject noncanonical tags before interpretation.
      if (shape[0] === 1 && typeof shape[1] === "string" && !packedGraphStringIsFixed(pair[0])
        || shape[0] === 3 && packedGraphStringIsFixed(pair[0])) invalid();
      keys.add(pair[0]); field(shape);
    }
    visiting.delete(id);
  }
  field(record.root);
  if (reached.size !== nodes.length || numberIds.size !== record.numbers || textIds.size !== record.texts) invalid();
  return ownData(record) as unknown as Template;
}

/** True only for exact ordinary authored trees. All rich/aliased shapes take
 * the bounded complete decoder, never a partial permissive validator. */
function ordinaryTemplate(template: Template): boolean {
  const seen = new Set<number>();
  function record(path: readonly string[], required: readonly string[], optional: readonly string[] = []): boolean {
    let shape = template.root;
    for (const key of path) {
      if (shape[0] !== 4) return false;
      const field = template.nodes[shape[1]].fields.find(([name]) => name === key); if (!field) return false; shape = field[1];
    }
    if (shape[0] !== 4 || seen.has(shape[1])) return false; seen.add(shape[1]);
    const node = template.nodes[shape[1]], keys = node.fields.map(([key]) => key);
    return node.length === -1 && required.every(key => keys.includes(key)) && keys.every(key => required.includes(key) || optional.includes(key));
  }
  const pack: PackedGraph<AuthoredCell> = {templates: template, count: 1, numbers: [], texts: []};
  if (!record([], ["content"])) return false;
  const kind = graphs.field(pack, 0, ["content", "kind"]);
  if (kind === "formula") return record(["content"], ["kind", "formula"]) && template.nodes.length === seen.size;
  // Runs are deliberately excluded: their pages require the complete content decoder.
  if (kind !== "literal" || !record(["content"], ["kind", "input", "value"], ["source"])) return false;
  const value = graphs.field(pack, 0, ["content", "value"]);
  if (typeof value === "symbol") {
    const kind = graphs.field(pack, 0, ["content", "value", "kind"]);
    if (kind === "number" ? !record(["content", "value"], ["kind", "value"])
      : kind === "error" ? !record(["content", "value"], ["kind", "type"], ["message"]) : true) return false;
  }
  const sourceShape = template.nodes.find(node => node.fields.some(([key]) => key === "source"))?.fields.find(([key]) => key === "source")?.[1];
  if (sourceShape?.[0] === 0) return false;
  const messageShape = template.nodes.find(node => node.fields.some(([key]) => key === "message"))?.fields.find(([key]) => key === "message")?.[1];
  if (messageShape?.[0] === 0) return false;
  const source = graphs.field(pack, 0, ["content", "source"]);
  if (typeof source === "symbol") {
    const kind = graphs.field(pack, 0, ["content", "source", "kind"]);
    const keys = kind === "number" ? ["kind", "fractionDigits", "isPercent"] : kind === "temporal" ? ["kind", "temporalKind"] : ["kind"];
    if (!record(["content", "source"], keys)) return false;
  }
  return template.nodes.length === seen.size;
}
const paths = ownData({
  kind: ["content", "kind"], formula: ["content", "formula"], input: ["content", "input"], value: ["content", "value"],
  valueKind: ["content", "value", "kind"], number: ["content", "value", "value"], errorType: ["content", "value", "type"], message: ["content", "value", "message"],
  source: ["content", "source"], sourceKind: ["content", "source", "kind"], fractionDigits: ["content", "source", "fractionDigits"],
  isPercent: ["content", "source", "isPercent"], temporalKind: ["content", "source", "temporalKind"],
});
function validateOrdinary(pack: PackedGraph<AuthoredCell>, slot: number): void {
  const read = (key: keyof typeof paths) => graphs.field(pack, slot, paths[key]);
  if (read("kind") === "formula") {validateDocumentFormula(read("formula")); return;}
  if (typeof read("input") !== "string") throw new TypeError("Invalid document literal content.");
  const value = read("value"), valueKind = typeof value === "symbol" ? read("valueKind") : typeof value;
  if (valueKind === "number") validateDocumentNumeric(read("number"));
  else if (valueKind === "error") validateDocumentError(read("errorType"), read("message"));
  else if (value !== null && typeof value !== "boolean" && typeof value !== "string") throw new TypeError("Invalid document cell value.");
  const source = read("source");
  if (source !== undefined) {
    if (typeof source !== "symbol") throw new TypeError("Document literal source does not match its value or has invalid metadata.");
    validateDocumentSourceFields(read("sourceKind"), valueKind, read("fractionDigits"), read("isPercent"), read("temporalKind"));
  }
}

/** Structural validation completes before any graph interpretation. Input
 * channels are copied once; only owned channels reach private sealed blocks. */
export function* planAuthoredCellPages(input: unknown, grid: {readonly rows: number; readonly cols: number}, budget: CalculationBudget): Generator<void, CellStore<AuthoredCell>> {
  const wire = readDocumentRecord(input, ["version", "templates", "pages"]);
  if (wire.version !== 1) invalid();
  const templates = list(wire.templates).map(decodeTemplate), used = new Set<number>();
  const pages = list(wire.pages), coordinates = new Set<string>();
  const validated: {col: number; band: number; low: number; high: number; count: number; pack?: PackedGraph<AuthoredCell>; records?: unknown[]}[] = [];
  const columns = new Map<number, NumericChange<CellBlock<AuthoredCell>>[]>();
  try {
    for (const input of pages) {
      const page = list(input); if (page.length !== 5 && page.length !== 8) invalid();
      const [col, band, low, high] = page;
      if (!uint(col, grid.cols - 1) || !uint(band, Math.floor((grid.rows - 1) / 64)) || !uint(low, 0xffffffff) || !uint(high, 0xffffffff)) invalid();
      const key = `${col},${band}`; if (coordinates.has(key)) invalid(); coordinates.add(key);
      const count = population(low) + population(high); if (!count) invalid();
      for (let offset = 0; offset < 64; offset++) if (hasBlockOffset({low, high}, offset) && (!Number.isSafeInteger(band * 64 + offset) || band * 64 + offset >= grid.rows)) invalid();
      budget.charge("maxMaterializedCells", count);
      if (page.length === 5) {
        const records = list(page[4]); if (count >= 8 || records.length !== count) invalid();
        validated.push({col, band, low, high, count, records});
      } else {
          const ids = typeof page[4] === "number" ? Array(count).fill(page[4]) : list(page[4]);
        if (ids.length !== count || ids.some(id => !uint(id, templates.length - 1))) invalid();
        const shapes = ids.map(id => {used.add(id as number); return templates[id as number];});
        const numbers = list(page[5]), texts = list(page[6]), starts = list(page[7]);
        if (numbers.some(value => typeof value !== "number" || !Number.isFinite(value)) || texts.some(value => typeof value !== "string")) invalid();
        const first = shapes[0], uniform = shapes.every(shape => shape.numbers === first.numbers && shape.texts === first.texts && shape.nodes.length === first.nodes.length);
        if (starts.length !== 0 && starts.length !== count * 3 || !uniform && !starts.length) invalid();
        let ns = 0, ts = 0, os = 0;
        for (let slot = 0; slot < count; slot++) {
          if (starts.length && (starts[slot * 3] !== ns || starts[slot * 3 + 1] !== ts || starts[slot * 3 + 2] !== os)) invalid();
          ns += shapes[slot].numbers; ts += shapes[slot].texts; os += shapes[slot].nodes.length;
          if (Math.max(ns, ts, os) > 0xffffffff) invalid();
        }
        if (numbers.length !== ns || texts.length !== ts) invalid();
        const ownedNumbers = new Float64Array(numbers as number[]);
        for (let index = 0; index < ownedNumbers.length; index++) if (Object.is(ownedNumbers[index], -0)) ownedNumbers[index] = 0;
        const pack: PackedGraph<AuthoredCell> = {templates: typeof page[4] === "number" ? first : shapes,
          count, numbers: ownedNumbers, texts: ownData(texts) as readonly string[], ...(starts.length ? {starts: new Uint32Array(starts as number[])} : {})};
        validated.push({col, band, low, high, count, pack});
      }
      yield;
    }
    if (used.size !== templates.length) invalid();
    const codec = new PackedCellCodec<AuthoredCell>(), ordinary = new Map(templates.map(template => [template, ordinaryTemplate(template)]));
    for (const page of validated) {
      let payload;
      if (page.pack) {
        let fast = page.count >= 8;
        for (let slot = 0; slot < page.count; slot++) {
          const template = Array.isArray(page.pack.templates) ? page.pack.templates[slot] : page.pack.templates as Template;
          if (!ordinary.get(template)) {fast = false; break;}
        }
        if (fast) {for (let slot = 0; slot < page.count; slot++) {budget.charge("maxCellReads", 1); validateOrdinary(page.pack, slot);} payload = codec.adopt(page.pack);}
        else payload = codec.pack(Array.from({length: page.count}, (_, slot) => {budget.charge("maxCellReads", 1); return decodeDocumentAuthoredCell(graphs.read(page.pack!, slot, false), budget);}));
      } else payload = codec.pack(page.records!.map(record => {budget.charge("maxCellReads", 1); return decodeDocumentAuthoredCell(record, budget);}));
      const block = payload.references ? ownData({low: page.low, high: page.high, values: payload.references}) : adoptCellBlock(page.low, page.high, payload);
      let bands = columns.get(page.col); if (!bands) {bands = []; columns.set(page.col, bands);} bands.push({key: page.band, present: true, value: block});
      yield;
    }
    const directory: NumericChange<NumericTree<CellBlock<AuthoredCell>>>[] = [];
    for (const [col, bands] of columns) directory.push({key: col, present: true, value: yield* planChangeNumeric(null, bands)});
    return createCellStoreRoot(yield* planChangeNumeric(null, directory), codec);
  } finally {columns.clear(); validated.length = 0; coordinates.clear();}
}

/** Coordinates only, for serialization's formula/evaluation agreement check.
 * Page inputs here are produced by the runtime projection, never external data. */
export function authoredPageFormulaCoordinates(wire: AuthoredCellPages): {row: number; col: number}[] {
  const coordinates: {row: number; col: number}[] = [];
  for (const page of wire.pages) {
    const [col, band, low, high] = page;
    const pack: PackedGraph<AuthoredCell> | undefined = page.length === 8 ? {
      count: population(low) + population(high), templates: typeof page[4] === "number" ? wire.templates[page[4]] : page[4].map(id => wire.templates[id]),
      numbers: page[5], texts: page[6], ...(page[7].length ? {starts: new Uint32Array(page[7])} : {}),
    } : undefined;
    let slot = 0;
    for (let offset = 0; offset < 64; offset++) if (hasBlockOffset({low, high}, offset)) {
      const kind = pack ? graphs.field(pack, slot, ["content", "kind"]) : (page[4] as readonly Immutable<AuthoredCell>[])[slot].content?.kind;
      if (kind === "formula") coordinates.push({row: band * 64 + offset, col}); slot++;
    }
  }
  return coordinates;
}

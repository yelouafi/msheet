import type {CalculationDependencies, CalculationRangeRead} from "../model/calculation-dependencies";
import {ownData, type Immutable} from "./owned-data";

export type ReadKind = "values" | "inputs" | "occupancy";
export interface ReadOwner {readonly sheetId: string; readonly row: number; readonly col: number}
export interface TraceSegment {readonly kind: "trace-segment"}
export interface TraceToken {readonly kind: "dependency-trace"}
export interface ReadLocator {readonly segment: TraceSegment; readonly slot: number}
export interface TraceEntry extends CalculationRangeRead {readonly owner: ReadOwner; readonly kind: ReadKind}
const kinds = ["values", "inputs", "occupancy"] as const;
interface SegmentData {
  readonly coordinates: Float64Array;
  readonly owners: Float64Array;
  readonly sheets: readonly string[];
  readonly ownerSheets: readonly string[];
  readonly selectors: Uint8Array;
  readonly ownerSelectors: Uint8Array;
  readonly kinds: Uint8Array;
  readonly aliases: Uint32Array;
}
interface TraceSpan {readonly segment: TraceSegment; readonly start: number; readonly length: number}
interface TraceData {
  readonly ownerSheet: string; readonly ownerRow: number; readonly ownerCol: number;
  readonly spans: TraceSpan | readonly TraceSpan[];
  readonly metadata: Pick<Immutable<CalculationDependencies>, "visibility" | "tables" | "functions" | "names">;
}
const segments = new WeakMap<object, SegmentData>();
const traces = new WeakMap<object, TraceData>();
const logical = new WeakMap<object, WeakRef<Immutable<CalculationDependencies>>>();
const captured = new WeakMap<object, TraceToken>();
export function isDependencyCapability(value: object): boolean {return segments.has(value) || traces.has(value);}
const sameOwner = (a: TraceData, b: ReadOwner) => a.ownerSheet === b.sheetId && a.ownerRow === b.row && a.ownerCol === b.col;
const emptyMetadata = ownData({visibility: [], tables: [], functions: [], names: []});
const spansOf = (data: TraceData): readonly TraceSpan[] => Array.isArray(data.spans) ? data.spans : [data.spans as TraceSpan];

/** Exact-length sealed channels. No source records, owner objects or other
 * segments are retained by a segment; reverse locators pin only this payload. */
function sealSegment(entries: readonly TraceEntry[], aliasIds?: readonly number[]): TraceSegment {
  const count = entries.length, coordinates = new Float64Array(count * 4), owners = new Float64Array(count * 2);
  const sheets: string[] = [], ownerSheets: string[] = [], selectors = new Uint8Array(count), ownerSelectors = new Uint8Array(count), tags = new Uint8Array(count);
  const selector = (dictionary: string[], value: string) => {let index = dictionary.indexOf(value); if (index < 0) {index = dictionary.length; dictionary.push(value);} return index;};
  for (let slot = 0; slot < count; slot++) {
    const entry = entries[slot];
    coordinates.set([entry.top, entry.left, entry.bottom, entry.right], slot * 4);
    owners.set([entry.owner.row, entry.owner.col], slot * 2);
    selectors[slot] = selector(sheets, entry.sheet); ownerSelectors[slot] = selector(ownerSheets, entry.owner.sheetId); tags[slot] = kinds.indexOf(entry.kind);
  }
  const aliases = Uint32Array.from(aliasIds ?? entries.map((_, index) => index));
  const token = ownData({kind: "trace-segment" as const});
  segments.set(token, {coordinates, owners, sheets: Object.freeze(sheets), ownerSheets: Object.freeze(ownerSheets), selectors, ownerSelectors, kinds: tags, aliases});
  return token;
}
export function locatorEntry(locator: ReadLocator): TraceEntry {
  const data = segments.get(locator.segment)!, slot = locator.slot, offset = slot * 4;
  return {sheet: data.sheets[data.selectors[slot]], top: data.coordinates[offset], left: data.coordinates[offset + 1], bottom: data.coordinates[offset + 2], right: data.coordinates[offset + 3],
    owner: {sheetId: data.ownerSheets[data.ownerSelectors[slot]], row: data.owners[slot * 2], col: data.owners[slot * 2 + 1]}, kind: kinds[data.kinds[slot]]};
}
export function entryLocator(entry: TraceEntry): ReadLocator {return {segment: sealSegment([entry]), slot: 0};}

function sameRecords(left: readonly object[], right: readonly object[]): boolean {
  if (left === right) return true;
  if (left.length !== right.length) return false;
  return left.every((value, index) => {
    const other = right[index]; if (value === other) return true;
    const keys = Object.keys(value);
    return keys.length === Object.keys(other).length && keys.every(key => Object.hasOwn(other, key)
      && (value as Record<string, unknown>)[key] === (other as Record<string, unknown>)[key]);
  });
}

/** Associate one owned logical observation with its sealed descriptor. Codecs
 * and reverse-index construction borrow this same descriptor. The cache is weak
 * in the observation; a descriptor never retains its expanded logical read. */
export function captureDependencies(reads: Immutable<CalculationDependencies>, owner?: ReadOwner, previous?: Immutable<CalculationDependencies>): TraceToken {
  const existing = captured.get(reads);
  if (existing && (!owner || sameOwner(traces.get(existing)!, owner))) return existing;
  return captureDependencyBatch([{reads, owner: owner ?? {sheetId: "", row: 0, col: 0}, previous}])[0];
}
/** Resolve immutable reuse before any fresh range channels are allocated. */
function retainedTrace(reads: Immutable<CalculationDependencies>, owner: ReadOwner, previous?: Immutable<CalculationDependencies>): TraceToken | undefined {
  const existing = captured.get(reads);
  if (existing && sameOwner(traces.get(existing)!, owner)) return existing;
  const old = previous && captured.get(previous), oldData = old && traces.get(old);
  if (!oldData || !sameOwner(oldData, owner) || !kinds.every(kind => sameRecords(reads[kind], previous![kind]))) return undefined;
  if ((["visibility", "tables", "functions", "names"] as const).every(kind => sameRecords(reads[kind], previous![kind]))) {
    captured.set(reads, old!); return old;
  }
  return registerTrace(reads, owner, spansOf(oldData));
}

function registerTrace(reads: Immutable<CalculationDependencies>, owner: ReadOwner, spans: readonly TraceSpan[]): TraceToken {
  const token = ownData({kind: "dependency-trace" as const});
  traces.set(token, {ownerSheet: owner.sheetId, ownerRow: owner.row, ownerCol: owner.col, spans: spans.length === 1 ? spans[0] : Object.freeze(spans),
    metadata: !reads.visibility.length && !reads.tables.length && !reads.functions.length && !reads.names.length ? emptyMetadata
      : ownData({visibility: reads.visibility, tables: reads.tables, functions: reads.functions, names: reads.names})});
  captured.set(reads, token);
  return token;
}
/** A stable metadata pass seals bounded batches before existing cell writes.
 * Changed owners share only fresh segments, never a cross-command draft arena.
 * Equal ranges retain old spans; initial owners also feed the reverse builder. */
export function captureDependencyBatch(batch: readonly {reads: Immutable<CalculationDependencies>; owner: ReadOwner; previous?: Immutable<CalculationDependencies>}[]): readonly TraceToken[] {
  const spans = batch.map(() => [] as TraceSpan[]), tokens: TraceToken[] = [];
  let entries: TraceEntry[] = [], aliasIds: number[] = [];
  let chunks: {owner: number; start: number; length: number}[] = [];
  const flush = () => {
    if (!entries.length) return;
    const segment = sealSegment(entries, aliasIds);
    for (const chunk of chunks) spans[chunk.owner].push({segment, start: chunk.start, length: chunk.length});
    entries = []; aliasIds = []; chunks = [];
  };
  for (let index = 0; index < batch.length; index++) {
    const {reads, owner, previous} = batch[index];
    const retained = retainedTrace(reads, owner, previous);
    if (retained) {tokens[index] = retained; continue;}
    const aliases = new Map<object, number>();
    for (const kind of kinds) for (const range of reads[kind]) {
      let id = aliases.get(range); if (id === undefined) {id = aliases.size; aliases.set(range, id);}
      const last = chunks[chunks.length - 1];
      if (last?.owner === index) last.length++; else chunks.push({owner: index, start: entries.length, length: 1});
      entries.push({...range, owner, kind}); aliasIds.push(id);
      if (entries.length === 256) flush();
    }
  }
  flush();
  return batch.map(({reads, owner}, index) => tokens[index] ?? registerTrace(reads, owner, spans[index]));
}

export function readDependencies(token: TraceToken, remember = true): Immutable<CalculationDependencies> {
  const retained = remember ? logical.get(token)?.deref() : undefined;
  if (retained) return retained;
  const data = traces.get(token)!, values: CalculationRangeRead[] = [], inputs: CalculationRangeRead[] = [], occupancy: CalculationRangeRead[] = [];
  const ranges = {values, inputs, occupancy}, aliases = new Map<number, CalculationRangeRead>();
  for (const locator of traceLocators(token)) {
    const {owner: _owner, kind, ...range} = locatorEntry(locator), id = segments.get(locator.segment)!.aliases[locator.slot];
    let shared = aliases.get(id); if (!shared) {shared = range; aliases.set(id, shared);} ranges[kind].push(shared);
  }
  const result = ownData({...data.metadata, values, inputs, occupancy});
  captured.set(result, token);
  if (remember) logical.set(token, new WeakRef(result));
  return result;
}
export function* traceLocators(token: TraceToken): Generator<ReadLocator> {
  for (const span of spansOf(traces.get(token)!)) for (let slot = span.start; slot < span.start + span.length; slot++) yield {segment: span.segment, slot};
}
/** Private census: scalars and opaque identities only, never writable views. */
export function dependencyTraceSegments(reads: Immutable<CalculationDependencies>): readonly {segment: TraceSegment; count: number; bytes: number; dictionaries: number}[] {
  const token = captured.get(reads); if (!token) return [];
  return spansOf(traces.get(token)!).map(({segment}) => {
    const data = segments.get(segment)!;
    return {segment, count: data.kinds.length, bytes: data.coordinates.byteLength + data.owners.byteLength + data.selectors.byteLength + data.ownerSelectors.byteLength + data.kinds.byteLength + data.aliases.byteLength,
      dictionaries: data.sheets.length + data.ownerSheets.length};
  });
}

export function compareLocators(a: ReadLocator, b: ReadLocator): number {
  const x = segments.get(a.segment)!, y = segments.get(b.segment)!, i = a.slot, j = b.slot;
  for (const field of [0, 1, 2, 3]) {const difference = x.coordinates[i * 4 + field] - y.coordinates[j * 4 + field]; if (difference) return difference;}
  const xs = x.ownerSheets[x.ownerSelectors[i]], ys = y.ownerSheets[y.ownerSelectors[j]];
  return (xs < ys ? -1 : xs > ys ? 1 : 0) || x.owners[i * 2] - y.owners[j * 2] || x.owners[i * 2 + 1] - y.owners[j * 2 + 1]
    || (kinds[x.kinds[i]] < kinds[y.kinds[j]] ? -1 : kinds[x.kinds[i]] > kinds[y.kinds[j]] ? 1 : 0);
}
export function locatorCoordinate(locator: ReadLocator, field: number): number {return segments.get(locator.segment)!.coordinates[locator.slot * 4 + field];}

export function locatorSheet(locator: ReadLocator): string {const data = segments.get(locator.segment)!; return data.sheets[data.selectors[locator.slot]];}

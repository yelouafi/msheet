import type {CalculationDependencies, CalculationRangeRead} from "../model/calculation-dependencies";
import {ownData, type Immutable} from "./owned-data";
import type {NumericDependencyRanges} from "./numeric-dependency-ranges";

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
  readonly metadata: DependencyMetadata;
}
export type DependencyMetadata = Pick<Immutable<CalculationDependencies>, "visibility" | "tables" | "functions" | "names">;
export interface NumericDependencyObservation {
  numericRanges(kind: ReadKind): Pick<NumericDependencyRanges, "length" | "matches" | "forEach"> | undefined;
  finishMetadata(previous?: DependencyMetadata): DependencyMetadata;
  aliasId?(kind: ReadKind, index: number): number;
}
const segments = new WeakMap<object, SegmentData>();
const traces = new WeakMap<object, TraceData>();
const logical = new WeakMap<object, WeakRef<Immutable<CalculationDependencies>>>();
const captured = new WeakMap<object, TraceToken>();
export function isDependencyCapability(value: object): boolean {return segments.has(value) || traces.has(value);}
const sameOwner = (a: TraceData, b: ReadOwner) => a.ownerSheet === b.sheetId && a.ownerRow === b.row && a.ownerCol === b.col;
export const emptyDependencyMetadata: DependencyMetadata = ownData({visibility: [], tables: [], functions: [], names: []});
const spansOf = (data: TraceData): readonly TraceSpan[] => Array.isArray(data.spans) ? data.spans : [data.spans as TraceSpan];

export function locatorEntry(locator: ReadLocator): TraceEntry {
  const data = segments.get(locator.segment)!, slot = locator.slot, offset = slot * 4;
  return {sheet: data.sheets[data.selectors[slot]], top: data.coordinates[offset], left: data.coordinates[offset + 1], bottom: data.coordinates[offset + 2], right: data.coordinates[offset + 3],
    owner: {sheetId: data.ownerSheets[data.ownerSelectors[slot]], row: data.owners[slot * 2], col: data.owners[slot * 2 + 1]}, kind: kinds[data.kinds[slot]]};
}
export function entryLocator(entry: TraceEntry): ReadLocator {
  const [token] = captureNumericDependencyBatch([{owner: entry.owner, reads: {
    numericRanges: kind => kind === entry.kind ? {length: 1, matches: () => false,
      forEach: visit => visit(entry.sheet, entry.top, entry.left, entry.bottom, entry.right, 0)} : undefined,
    finishMetadata: () => emptyDependencyMetadata,
  }}]);
  return traceLocators(token).next().value!;
}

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
/** A stable metadata pass seals bounded batches before existing cell writes.
 * Changed owners share only fresh segments, never a cross-command draft arena.
 * Equal ranges retain old spans; initial owners also feed the reverse builder. */
export function captureDependencyBatch(batch: readonly {reads: Immutable<CalculationDependencies>; owner: ReadOwner; previous?: Immutable<CalculationDependencies>}[]): readonly TraceToken[] {
  // Logical compatibility callers borrow their arrays through a cursor. Their
  // cross-channel object aliases remain distinct from collector deduplication.
  const numeric = batch.map(({reads, owner, previous}) => {
    const aliases = new Map<object, number>();
    const existing = captured.get(reads);
    const observation: NumericDependencyObservation = {
      numericRanges: kind => ({length: reads[kind].length,
        matches: (index, sheet, top, left, bottom, right) => {
          const value = reads[kind][index];
          return !!value && value.sheet === sheet && value.top === top && value.left === left && value.bottom === bottom && value.right === right;
        },
        forEach: visit => reads[kind].forEach((r, index) => visit(r.sheet, r.top, r.left, r.bottom, r.right, index)),
      }),
      finishMetadata: () => !reads.visibility.length && !reads.tables.length && !reads.functions.length && !reads.names.length ? emptyDependencyMetadata
        : ownData({visibility: reads.visibility, tables: reads.tables, functions: reads.functions, names: reads.names}),
      aliasId: (kind, index) => {const range = reads[kind][index]; let id = aliases.get(range);
        if (id === undefined) {id = aliases.size; aliases.set(range, id);} return id;},
    };
    return {reads: observation, owner, previous: existing && sameOwner(traces.get(existing)!, owner) ? existing : previous && captured.get(previous)};
  });
  const tokens = captureNumericDependencyBatch(numeric);
  batch.forEach(({reads}, index) => captured.set(reads, tokens[index])); return tokens;
}

export function dependencyMetadata(token: TraceToken): DependencyMetadata {return traces.get(token)!.metadata;}
export function sameDependencyRanges(left: TraceToken, right: TraceToken): boolean {
  return traces.get(left)!.spans === traces.get(right)!.spans;
}

function matchesNumericRanges(reads: NumericDependencyObservation, data: TraceData): boolean {
  const offsets = [0, 0, 0];
  for (const span of spansOf(data)) {
    const segment = segments.get(span.segment)!;
    for (let slot = span.start; slot < span.start + span.length; slot++) {
      const kind = segment.kinds[slot], ranges = reads.numericRanges(kinds[kind]), offset = slot * 4;
      if (!ranges?.matches(offsets[kind]++, segment.sheets[segment.selectors[slot]], segment.coordinates[offset], segment.coordinates[offset + 1],
        segment.coordinates[offset + 2], segment.coordinates[offset + 3])) return false;
    }
  }
  return kinds.every((kind, index) => offsets[index] === (reads.numericRanges(kind)?.length ?? 0));
}

/** Resolve no-ops before reserving fresh batch capacity. Stable owners must not
 * fragment a later changed owner's shared segment or allocate staging buffers. */
export function reuseNumericDependencyTrace(reads: NumericDependencyObservation, owner: ReadOwner, previous?: TraceToken): TraceToken | undefined {
  const old = previous && traces.get(previous);
  if (!old || !sameOwner(old, owner) || !matchesNumericRanges(reads, old)) return undefined;
  const metadata = reads.finishMetadata(old.metadata);
  if (metadata === old.metadata || (["visibility", "tables", "functions", "names"] as const).every(kind => sameRecords(metadata[kind], old.metadata[kind]))) return previous;
  const token = ownData({kind: "dependency-trace" as const});
  traces.set(token, {...old, metadata}); return token;
}

/** Numeric observations enter exact shared channels directly. Neither prior
 * logical traces nor fresh range/entry graphs are materialized by this path. */
export function captureNumericDependencyBatch(batch: readonly {reads: NumericDependencyObservation; owner: ReadOwner; previous?: TraceToken}[]): readonly TraceToken[] {
  const spans = batch.map(() => [] as TraceSpan[]), tokens: TraceToken[] = [], metadata: DependencyMetadata[] = [];
  const allocate = () => ({coordinates: new Float64Array(256 * 4), owners: new Float64Array(256 * 2),
    selectors: new Uint8Array(256), ownerSelectors: new Uint8Array(256), kinds: new Uint8Array(256), aliases: new Uint32Array(256)});
  let count = 0, buffers: ReturnType<typeof allocate> | undefined;
  let sheets: string[] = [], ownerSheets: string[] = [], chunks: {owner: number; start: number; length: number}[] = [];
  const selector = (dictionary: string[], value: string) => {let i = dictionary.indexOf(value); if (i < 0) {i = dictionary.length; dictionary.push(value);} return i;};
  const flush = () => {
    if (!count) return;
    const segment = ownData({kind: "trace-segment" as const}), data = buffers!;
    segments.set(segment, {coordinates: data.coordinates.slice(0, count * 4), owners: data.owners.slice(0, count * 2),
      selectors: data.selectors.slice(0, count), ownerSelectors: data.ownerSelectors.slice(0, count), kinds: data.kinds.slice(0, count), aliases: data.aliases.slice(0, count),
      sheets: Object.freeze(sheets), ownerSheets: Object.freeze(ownerSheets)});
    for (const chunk of chunks) spans[chunk.owner].push({segment, start: chunk.start, length: chunk.length});
    count = 0; sheets = []; ownerSheets = []; chunks = [];
  };
  for (let index = 0; index < batch.length; index++) {
    const {reads, owner, previous} = batch[index], old = previous && traces.get(previous);
    const reused = reuseNumericDependencyTrace(reads, owner, previous);
    if (reused) {tokens[index] = reused; continue;}
    metadata[index] = reads.finishMetadata(old?.metadata);
    let alias = 0;
    for (let kind = 0; kind < kinds.length; kind++) reads.numericRanges(kinds[kind])?.forEach((sheet, top, left, bottom, right, readIndex) => {
      const last = chunks[chunks.length - 1];
      if (last?.owner === index) last.length++; else chunks.push({owner: index, start: count, length: 1});
      const offset = count * 4, data = buffers ??= allocate();
      data.coordinates[offset] = top; data.coordinates[offset + 1] = left; data.coordinates[offset + 2] = bottom; data.coordinates[offset + 3] = right;
      data.owners[count * 2] = owner.row; data.owners[count * 2 + 1] = owner.col;
      data.selectors[count] = selector(sheets, sheet); data.ownerSelectors[count] = selector(ownerSheets, owner.sheetId);
      data.kinds[count] = kind; data.aliases[count] = reads.aliasId?.(kinds[kind], readIndex) ?? alias++; count++;
      if (count === 256) flush();
    });
  }
  flush();
  return batch.map(({owner}, index) => {
    if (tokens[index]) return tokens[index];
    const token = ownData({kind: "dependency-trace" as const}), ownerSpans = spans[index];
    traces.set(token, {ownerSheet: owner.sheetId, ownerRow: owner.row, ownerCol: owner.col,
      spans: ownerSpans.length === 1 ? ownerSpans[0] : Object.freeze(ownerSpans), metadata: metadata[index]});
    return token;
  });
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
export function locatorKind(locator: ReadLocator): ReadKind {return kinds[segments.get(locator.segment)!.kinds[locator.slot]];}

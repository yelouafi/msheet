import {ownData, type Immutable} from './owned-data';
import {equalData} from './equal-data';

type Field = readonly [0] | readonly [1, null | boolean | string] | readonly [2, number] | readonly [3, number] | readonly [4, number];
interface NodeShape {readonly length: number; readonly fields: readonly (readonly [string, Field])[]}
interface Template {readonly root: Field; readonly nodes: readonly NodeShape[]; readonly numbers: number; readonly texts: number}
export interface GraphCapture<Value> {readonly template: Template; readonly numbers: readonly number[]; readonly texts: readonly string[]; readonly bridges?: ReadonlyMap<number, WeakRef<object>>; readonly valueType?: Immutable<Value>}
export interface PackedGraph<Value> {
  readonly templates: Template | readonly Template[];
  readonly count: number;
  readonly numbers: Float64Array | readonly number[];
  readonly texts: readonly string[];
  readonly starts?: Uint32Array;
  readonly identities?: readonly (WeakRef<object> | undefined)[];
  readonly valueType?: Immutable<Value>;
}
const noTexts = ownData([] as string[]);
function templateAt<Value>(pack: PackedGraph<Value>, slot: number): Template {
  return Array.isArray(pack.templates) ? pack.templates[slot] : pack.templates as Template;
}
function startsAt<Value>(pack: PackedGraph<Value>, slot: number): readonly [number, number, number] {
  if (pack.starts) return [pack.starts[slot * 3], pack.starts[slot * 3 + 1], pack.starts[slot * 3 + 2]];
  const first = templateAt(pack, 0);
  return [slot * first.numbers, slot * first.texts, slot * first.nodes.length];
}
class IdentityBase {constructor(value: object) {return value;}}
class ObservedIdentity extends IdentityBase {
  #weak?: WeakRef<object>;
  #id?: number;
  static #nextId = 0;
  static add(value: object): void {if (!(#weak in value)) new ObservedIdentity(value);}
  static reference(value: object): WeakRef<object> | undefined {
    if (!(#weak in value)) return undefined;
    return (value as ObservedIdentity).#weak ??= new WeakRef(value);
  }
  static id(value: object): number {
    this.add(value);
    return (value as ObservedIdentity).#id ??= this.#nextId++;
  }
}
const cachedNodes = new WeakMap<object, (WeakRef<object> | undefined)[]>();
const fixedStrings = new Set(['kind', 'type', 'op', 'functionId', 'sourceName', 'name', 'qualifier', 'sheet', 'tableName', 'area', 'temporalKind', 'errorType']);
function observeGraph(value: unknown): void {
  const pending = value && typeof value === 'object' ? [value] : [];
  const visited = new Set<object>();
  while (pending.length) {
    const next = pending.pop()!;
    if (visited.has(next)) continue;
    visited.add(next); ObservedIdentity.add(next);
    for (const entry of Object.values(next)) if (entry && typeof entry === 'object') pending.push(entry);
  }
}
function weakObject(value: object): WeakRef<object> {
  ObservedIdentity.add(value); return ObservedIdentity.reference(value)!;
}

/** A bounded structure pool. Published packs retain their templates; the pool
 * never owns an expanded value or a function environment. */
export class PackedGraphCodec<Value> {
  readonly #templates = new Map<string, Template>();
  readonly #internCells: boolean;
  readonly #intern = new Map<string, WeakRef<object>>();
  constructor(internCells = true) {this.#internCells = internCells;}
  equals(left: Immutable<Value>, right: Immutable<Value>): boolean {
    if (Object.is(left, right)) return true;
    if (!equalData(left, right)) return false;
    const before = this.capture(left), after = this.capture(right);
    return equalData(before.template, after.template)
      && before.numbers.every((value, index) => Object.is(value, after.numbers[index]))
      && before.texts.every((value, index) => value === after.texts[index]);
  }
  observe(value: Immutable<Value>): void {
    observeGraph(value);
  }
  close(): void {this.#templates.clear(); this.#intern.clear();}
  capture(value: Immutable<Value>): GraphCapture<Value> {
    const numbers: number[] = [], texts: string[] = [], nodes: NodeShape[] = [];
    let bridges: Map<number, WeakRef<object>> | undefined;
    const memo = new Map<object, number>();
    function field(value: unknown, key = ''): Field {
      if (value === undefined) return [0];
      if (typeof value === 'number') {const index = numbers.length; numbers.push(value); return [2, index];}
      if (typeof value === 'string' && !fixedStrings.has(key)) {const index = texts.length; texts.push(value); return [3, index];}
      if (value === null || typeof value === 'string' || typeof value === 'boolean') return [1, value];
      if (!value || typeof value !== 'object') throw TypeError('Packed graph requires owned data.');
      const existing = memo.get(value); if (existing !== undefined) return [4, existing];
      const index = nodes.length; memo.set(value, index);
      const reference = ObservedIdentity.reference(value);
      if (reference) (bridges ??= new Map()).set(index, reference);
      const node: {length: number; fields: [string, Field][]} = {length: Array.isArray(value) ? value.length : -1, fields: []};
      nodes.push(node);
      for (const name of Object.keys(value)) node.fields.push([name, field((value as Record<string, unknown>)[name], name)]);
      return [4, index];
    }
    const root = field(value);
    const shape = {root, nodes, numbers: numbers.length, texts: texts.length};
    const key = JSON.stringify(shape);
    let template = this.#templates.get(key);
    if (!template) {
      template = ownData(shape);
      if (this.#templates.size === 128) this.#templates.delete(this.#templates.keys().next().value!);
      this.#templates.set(key, template);
    }
    return {template, numbers, texts, ...(bridges ? {bridges} : {})};
  }
  pack(values: readonly Immutable<Value>[]): PackedGraph<Value> {return this.packCaptured(values.map(value => this.capture(value)));}
  packCaptured(captures: readonly GraphCapture<Value>[]): PackedGraph<Value> {
    if (!captures.length) throw Error('Cannot pack an empty cell block.');
    const first = captures[0].template;
    const uniform = captures.every(capture => capture.template === first);
    const uniformSizes = captures.every(({template}) => template.numbers === first.numbers && template.texts === first.texts && template.nodes.length === first.nodes.length);
    const starts = uniformSizes ? undefined : new Uint32Array(captures.length * 3);
    let numberCount = 0, textCount = 0, objectCount = 0;
    for (const [index, capture] of captures.entries()) {
      if (starts) {starts[index * 3] = numberCount; starts[index * 3 + 1] = textCount; starts[index * 3 + 2] = objectCount;}
      numberCount += capture.numbers.length; textCount += capture.texts.length; objectCount += capture.template.nodes.length;
      if (Math.max(numberCount, textCount, objectCount) > 0xffffffff) throw RangeError('Packed block is too large.');
    }
    const numbers: Float64Array | number[] = numberCount > 8 ? new Float64Array(numberCount) : new Array(numberCount);
    const texts: string[] = [], identities: (WeakRef<object> | undefined)[] = [];
    let numberStart = 0, objectStart = 0;
    for (const capture of captures) {
      if (numbers instanceof Float64Array) numbers.set(capture.numbers, numberStart);
      else for (let index = 0; index < capture.numbers.length; index++) numbers[numberStart + index] = capture.numbers[index];
      for (const text of capture.texts) texts.push(text);
      for (const [node, weak] of capture.bridges ?? []) identities[objectStart + node] = weak;
      numberStart += capture.numbers.length; objectStart += capture.template.nodes.length;
    }
    return {templates: uniform ? first : captures.map(capture => capture.template), count: captures.length,
      numbers: numbers instanceof Float64Array ? numbers : ownData(numbers), texts: texts.length ? texts : noTexts,
      ...(starts ? {starts} : {}), ...(identities.length ? {identities} : {})};
  }
  read(pack: PackedGraph<Value>, slot: number, remember = true): Immutable<Value> {
    const template = templateAt(pack, slot), memo = new Map<number, object>(), used = new Map<object, number>(), nextIntern = new Map<string, object>();
    const [numberStart, textStart, objectStart] = startsAt(pack, slot);
    let cache = remember ? cachedNodes.get(pack) : undefined;
    if (!cache) {
      cache = pack.identities ? (remember ? pack.identities as (WeakRef<object> | undefined)[] : [...pack.identities]) : [];
      if (remember) cachedNodes.set(pack, cache);
    }
    const nodes = cache, codec = this;
    // Bridged parents can hide live descendants. Reserve all node identities
    // before cross-cell interning so distinct node IDs never collapse.
    for (let index = 0; index < template.nodes.length; index++) {
      const live = (nodes[objectStart + index])?.deref();
      if (live) used.set(live, index);
    }
    function field(shape: Field): unknown {
      switch (shape[0]) {
        case 0: return undefined;
        case 1: return shape[1];
        case 2: return pack.numbers[numberStart + shape[1]];
        case 3: return pack.texts[textStart + shape[1]];
        case 4: return node(shape[1]);
      }
    }
    function node(index: number): object {
      const previous = memo.get(index); if (previous) return previous;
      const weak = nodes[objectStart + index];
      const bridge = weak?.deref();
      if (bridge) {memo.set(index, bridge); used.set(bridge, index); nodes[objectStart + index] = weak; return bridge;}
      const shape = template.nodes[index];
      const draft: Record<string, unknown> | unknown[] = shape.length < 0 ? Object.create(null) : new Array(shape.length);
      for (const [key, value] of shape.fields) Object.defineProperty(draft, key, {value: field(value), enumerable: true, configurable: true, writable: true});
      let owned = ownData(draft) as object;
      if (remember && codec.#internCells) {
        const key = codec.#keyFor(owned), candidate = codec.#intern.get(key)?.deref();
        if (candidate && (!used.has(candidate) || used.get(candidate) === index)) owned = candidate;
        if (!nextIntern.has(key)) nextIntern.set(key, owned);
      }
      if (remember) nodes[objectStart + index] = weakObject(owned);
      used.set(owned, index); memo.set(index, owned); return owned;
    }
    const value = field(template.root) as Immutable<Value>;
    for (const [key, value] of nextIntern) {
      if (this.#intern.size === 128 && !this.#intern.has(key)) this.#intern.delete(this.#intern.keys().next().value!);
      this.#intern.set(key, weakObject(value));
    }
    return value;
  }
  #keyFor(value: object): string {
    const leaf = (value: unknown): unknown => {
      if (value === undefined) return ['undefined'];
      if (value === null) return ['null'];
      if (typeof value === 'object') {
        return ['object', ObservedIdentity.id(value)];
      }
      if (typeof value === 'number') return ['number', Object.is(value, -0) ? '-0' : Number.isNaN(value) ? 'NaN' : value === Infinity ? '+Infinity' : value === -Infinity ? '-Infinity' : value];
      return [typeof value, value];
    };
    return JSON.stringify([Array.isArray(value) ? value.length : -1, Object.keys(value).map(key => [key, leaf((value as Record<string, unknown>)[key])])]);
  }
}

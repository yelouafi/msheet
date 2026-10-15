import {ownData, type Immutable} from './owned-data';
import {equalData} from './equal-data';
import {objectField, type ScalarField} from './cell-field';

export type Field = readonly [0] | readonly [1, null | boolean | string] | readonly [2, number] | readonly [3, number] | readonly [4, number];
export interface NodeShape {readonly length: number; readonly fields: readonly (readonly [string, Field])[]}
export interface Template {readonly root: Field; readonly nodes: readonly NodeShape[]; readonly numbers: number; readonly texts: number}
export type GraphFieldProjection = readonly {readonly key: string; readonly path: readonly string[]}[];
interface ProjectionShape {readonly template: Template; readonly numbers: readonly (number | {readonly value: number})[]; readonly texts: readonly number[]; readonly nodes: ReadonlyMap<number, number>}
const projections = new WeakMap<Template, WeakMap<object, ProjectionShape>>();
type PathField = Field | readonly [5, number];
const absentField = Object.freeze([0] as const);
const fieldPaths = new WeakMap<Template, WeakMap<object, PathField>>();
function pathField(template: Template, path: readonly string[]): PathField {
  const frozen = Object.isFrozen(path);
  let cache = frozen ? fieldPaths.get(template) : undefined;
  const retained = cache?.get(path); if (retained) return retained;
  let shape: PathField = template.root;
  for (let index = 0; index < path.length; index++) {
    if (shape[0] !== 4) {shape = absentField; break;}
    const node: NodeShape = template.nodes[shape[1]], key = path[index];
    if (key === 'length' && node.length >= 0) {shape = index === path.length - 1 ? [5, node.length] : absentField; break;}
    shape = absentField;
    for (const entry of node.fields) if (entry[0] === key) {shape = entry[1]; break;}
  }
  if (frozen) {
    if (!cache) {cache = new WeakMap(); fieldPaths.set(template, cache);}
    cache.set(path, shape);
  }
  return shape;
}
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

/** Borrow parameter channels for a synchronous private consumer. No decoded
 * graph, identity cache or copied parameter arrays are needed. */
export function packedGraphParameters<Value>(pack: PackedGraph<Value>, slot: number) {
  const [numberStart, textStart] = startsAt(pack, slot);
  return {numbers: pack.numbers, texts: pack.texts, numberStart, textStart};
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
/** Canonical string tag policy shared with the authored-page schema. */
export function packedGraphStringIsFixed(key: string): boolean {return fixedStrings.has(key);}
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
  readonly #recent: Template[] = [];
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
  close(): void {this.#templates.clear(); this.#recent.length = 0; this.#intern.clear();}
  #template(shape: Template): Template {
    const key = JSON.stringify(shape);
    let template = this.#templates.get(key);
    if (!template) {
      template = ownData(shape);
      if (this.#templates.size === 128) {
        const first = this.#templates.keys().next().value!, removed = this.#templates.get(first)!;
        this.#templates.delete(first);
        const recent = this.#recent.indexOf(removed); if (recent !== -1) this.#recent.splice(recent, 1);
      }
      this.#templates.set(key, template);
    }
    if (!this.#recent.includes(template)) {this.#recent.unshift(template); if (this.#recent.length > 4) this.#recent.pop();}
    return template;
  }
  #match(value: Immutable<Value>, template: Template): GraphCapture<Value> | undefined {
    const numbers = new Array<number>(template.numbers), texts = new Array<string>(template.texts);
    const objects: object[] = [], ids = new Map<object, number>();
    let bridges: Map<number, WeakRef<object>> | undefined;
    function field(value: unknown, shape: Field): boolean {
      switch (shape[0]) {
        case 0: return value === undefined;
        case 1: return Object.is(value, shape[1]);
        case 2: if (typeof value !== 'number') return false; numbers[shape[1]] = value; return true;
        case 3: if (typeof value !== 'string') return false; texts[shape[1]] = value; return true;
        case 4: {
          if (!value || typeof value !== 'object') return false;
          const index = shape[1], previous = ids.get(value);
          if (previous !== undefined) return previous === index;
          if (objects[index] !== undefined) return false;
          const node = template.nodes[index], keys = Object.keys(value);
          if ((Array.isArray(value) ? value.length : -1) !== node.length || keys.length !== node.fields.length) return false;
          ids.set(value, index); objects[index] = value;
          const reference = ObservedIdentity.reference(value);
          if (reference) (bridges ??= new Map()).set(index, reference);
          for (let key = 0; key < keys.length; key++) {
            const [name, shape] = node.fields[key];
            if (keys[key] !== name || !field((value as Record<string, unknown>)[name], shape)) return false;
          }
          return true;
        }
      }
    }
    return field(value, template.root) ? {template, numbers, texts, ...(bridges ? {bridges} : {})} : undefined;
  }
  capture(value: Immutable<Value>): GraphCapture<Value> {
    for (const template of this.#recent) {
      const capture = this.#match(value, template);
      if (capture) return capture;
    }
    const numbers: number[] = [], texts: string[] = [], nodes: NodeShape[] = [];
    let bridges: Map<number, WeakRef<object>> | undefined;
    const memo = new Map<object, number>();
    function field(value: unknown, key = ''): Field {
      if (value === undefined) return [0];
      if (typeof value === 'number') {const index = numbers.length; numbers.push(value); return [2, index];}
      if (typeof value === 'string' && !packedGraphStringIsFixed(key)) {const index = texts.length; texts.push(value); return [3, index];}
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
    const template = this.#template(shape);
    return {template, numbers, texts, ...(bridges ? {bridges} : {})};
  }
  pack(values: readonly Immutable<Value>[]): PackedGraph<Value> {return this.packCaptured(values.map(value => this.capture(value)));}
  /** Copy one slot's exact parameters without expanding its graph or retaining
   * a view onto an obsolete block's backing buffers. */
  extract(pack: PackedGraph<Value>, slot: number): GraphCapture<Value> {
    if (!Number.isSafeInteger(slot) || slot < 0 || slot >= pack.count) throw RangeError('Invalid packed graph slot.');
    const template = templateAt(pack, slot), [numberStart, textStart, objectStart] = startsAt(pack, slot);
    const identities = cachedNodes.get(pack) ?? pack.identities;
    let bridges: Map<number, WeakRef<object>> | undefined;
    for (let index = 0; index < template.nodes.length; index++) {
      const reference = identities?.[objectStart + index];
      if (reference) (bridges ??= new Map()).set(index, reference);
    }
    return {template, numbers: Array.from(pack.numbers.slice(numberStart, numberStart + template.numbers)),
      texts: pack.texts.slice(textStart, textStart + template.texts), ...(bridges ? {bridges} : {})};
  }
  /** Copy selected subgraphs into a new record. Cached plans contain only
   * immutable shapes and channel indexes, never source packs or values. */
  project<Next>(pack: PackedGraph<Value>, slot: number, fields: GraphFieldProjection): GraphCapture<Next> {
    fields = ownData(fields);
    const source = templateAt(pack, slot);
    let cache = projections.get(source); if (!cache) {cache = new WeakMap(); projections.set(source, cache);}
    let projected = cache.get(fields);
    if (!projected) {
      const nodes: NodeShape[] = [{length: -1, fields: []}], ids = new Map<number, number>(), numbers: (number | {value: number})[] = [], texts: number[] = [];
      function copy(shape: Field): Field {
        if (shape[0] === 2) {const index = numbers.length; numbers.push(shape[1]); return [2, index];}
        if (shape[0] === 3) {const index = texts.length; texts.push(shape[1]); return [3, index];}
        if (shape[0] !== 4) return shape;
        const retained = ids.get(shape[1]); if (retained !== undefined) return [4, retained];
        const index = nodes.length; ids.set(shape[1], index); nodes.push({length: -1, fields: []});
        const original = source.nodes[shape[1]];
        nodes[index] = {length: original.length, fields: original.fields.map(([key, value]) => [key, copy(value)] as const)};
        return [4, index];
      }
      const rootFields: [string, Field][] = [], keys = new Set<string>();
      for (const {key, path} of fields) {
        if (keys.has(key)) throw TypeError('Duplicate projection field.'); keys.add(key);
        const shape = pathField(source, path);
        if (shape[0] === 5) {const index = numbers.length; numbers.push({value: shape[1]}); rootFields.push([key, [2, index]]);}
        else rootFields.push([key, copy(shape)]);
      }
      nodes[0] = {length: -1, fields: rootFields};
      projected = {template: this.#template({root: [4, 0], nodes, numbers: numbers.length, texts: texts.length}), numbers, texts, nodes: ids};
      cache.set(fields, projected);
    }
    const [numberStart, textStart, objectStart] = startsAt(pack, slot), identities = cachedNodes.get(pack) ?? pack.identities;
    let bridges: Map<number, WeakRef<object>> | undefined;
    for (const [original, index] of projected.nodes) {
      const reference = identities?.[objectStart + original]; if (reference) (bridges ??= new Map()).set(index, reference);
    }
    return {template: projected.template, numbers: projected.numbers.map(index => typeof index === 'number' ? pack.numbers[numberStart + index] : index.value),
      texts: projected.texts.map(index => pack.texts[textStart + index]), ...(bridges ? {bridges} : {})};
  }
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
    return this.#read(pack, slot, remember);
  }
  /** Private drafts can read a captured slot without copying its channels into
   * a temporary pack or populating the published graph identity cache. */
  readCaptured(capture: GraphCapture<Value>): Immutable<Value> {
    const identities: (WeakRef<object> | undefined)[] = [];
    for (const [index, reference] of capture.bridges ?? []) identities[index] = reference;
    return this.#read({templates: capture.template, count: 1, numbers: capture.numbers, texts: capture.texts,
      ...(identities.length ? {identities} : {})}, 0, false);
  }
  /** Inspect only template fields and scalar channels; never expand or cache a
   * graph. Own array length agrees with reference-backed data traversal. */
  field(pack: PackedGraph<Value>, slot: number, path: readonly string[]): ScalarField {
    const shape = pathField(templateAt(pack, slot), path);
    switch (shape[0]) {
      case 0: return undefined;
      case 1: return shape[1];
      case 2: return pack.numbers[(pack.starts ? pack.starts[slot * 3] : slot * templateAt(pack, 0).numbers) + shape[1]];
      case 3: return pack.texts[(pack.starts ? pack.starts[slot * 3 + 1] : slot * templateAt(pack, 0).texts) + shape[1]];
      case 4: return objectField;
      case 5: return shape[1];
    }
  }
  hasOnlyFields(pack: PackedGraph<Value>, slot: number, path: readonly string[], allowed: readonly string[], exact = false): boolean {
    const template = templateAt(pack, slot);
    const shape = pathField(template, path);
    return shape[0] === 4 && (!exact || template.nodes[shape[1]].length === -1 && template.nodes[shape[1]].fields.length === allowed.length)
      && template.nodes[shape[1]].fields.every(([key]) => allowed.includes(key));
  }
  /** Decode a fresh root containing only selected fields. Nested aliases stay
   * exact, but an observed full root must never bypass the field selection. */
  selectFields(pack: PackedGraph<Value>, slot: number, keys: readonly string[]): Readonly<Record<string, unknown>> {
    const root = templateAt(pack, slot).root;
    if (root[0] !== 4 || templateAt(pack, slot).nodes[root[1]].length >= 0) throw TypeError('Expected a packed record root.');
    return this.#read(pack, slot, false, new Set(keys)) as Readonly<Record<string, unknown>>;
  }
  #read(pack: PackedGraph<Value>, slot: number, remember: boolean, selected?: ReadonlySet<string>): Immutable<Value> {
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
      const selectedRoot = selected !== undefined && template.root[0] === 4 && index === template.root[1];
      const weak = nodes[objectStart + index];
      const bridge = selectedRoot ? undefined : weak?.deref();
      if (bridge) {memo.set(index, bridge); used.set(bridge, index); nodes[objectStart + index] = weak; return bridge;}
      const shape = template.nodes[index];
      const draft: Record<string, unknown> | unknown[] = shape.length < 0 ? Object.create(null)
        : Object.setPrototypeOf(new Array(shape.length), null);
      for (const [key, value] of shape.fields) if (!selectedRoot || selected!.has(key))
        (draft as Record<string, unknown>)[key] = field(value);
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

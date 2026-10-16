import type {CalculationDependencies, CalculationRangeRead} from "../model/calculation-dependencies";
import {ownData, type Immutable} from "./owned-data";
import {captureDependencies, compareLocators, entryLocator, locatorCoordinate, locatorEntry, locatorSheet, locatorKind, sameDependencyRanges, traceLocators,
  type ReadLocator, type TraceEntry, type TraceSegment, type TraceToken} from "./dependency-trace";
export type {ReadKind} from "./dependency-trace";
export type ReadIndexEntry = TraceEntry;
export interface ReadIndexNode {readonly kind: "read-index-page"}
export type ReadIndexTree = ReadIndexNode | null;
export type ReadIndex = Readonly<Record<string, ReadIndexTree>>;
interface Bounds {top: number; bottom: number; left: number; right: number}
interface Leaf extends Bounds {readonly leaf: true; readonly segments: readonly TraceSegment[]; readonly selectors: Uint32Array; readonly slots: Uint32Array; readonly prefixBottom: Float64Array}
interface Branch extends Bounds {readonly leaf: false; readonly children: readonly ReadIndexNode[]; readonly first: ReadLocator}
type Page = Leaf | Branch;
const pages = new WeakMap<object, Page>();
export function isReadIndexPage(value: object): boolean {return pages.has(value);}
const data = (root: ReadIndexNode) => pages.get(root)!;
const count = (page: Page) => page.leaf ? page.slots.length : page.children.length;
const locatorAt = (page: Leaf, slot: number): ReadLocator => ({segment: page.segments[page.selectors[slot]], slot: page.slots[slot]});
const first = (root: ReadIndexNode): ReadLocator => {const page = data(root); return page.leaf ? locatorAt(page, 0) : page.first;};
function bounds(entries: readonly Bounds[]): Bounds {
  let top = Infinity, bottom = -Infinity, left = Infinity, right = -Infinity;
  for (const entry of entries) {top = Math.min(top, entry.top); bottom = Math.max(bottom, entry.bottom); left = Math.min(left, entry.left); right = Math.max(right, entry.right);}
  return {top, bottom, left, right};
}
function sealLeaf(entries: readonly ReadLocator[]): ReadIndexNode {
  const segments: TraceSegment[] = [], selectors = new Uint32Array(entries.length), slots = new Uint32Array(entries.length), prefixBottom = new Float64Array(entries.length);
  let top = Infinity, bottom = -Infinity, left = Infinity, right = -Infinity;
  for (let index = 0; index < entries.length; index++) {
    const locator = entries[index]; let selector = segments.indexOf(locator.segment);
    if (selector < 0) {selector = segments.length; segments.push(locator.segment);}
    selectors[index] = selector; slots[index] = locator.slot;
    top = Math.min(top, locatorCoordinate(locator, 0)); bottom = Math.max(bottom, locatorCoordinate(locator, 2));
    left = Math.min(left, locatorCoordinate(locator, 1)); right = Math.max(right, locatorCoordinate(locator, 3)); prefixBottom[index] = bottom;
  }
  const token = ownData({kind: "read-index-page" as const});
  pages.set(token, {leaf: true, segments: Object.freeze(segments), selectors, slots, prefixBottom, top, bottom, left, right});
  return token;
}
function sealBranch(children: readonly ReadIndexNode[]): ReadIndexNode {
  const token = ownData({kind: "read-index-page" as const});
  pages.set(token, {leaf: false, children: Object.freeze([...children]), first: first(children[0]), ...bounds(children.map(data))});
  return token;
}
const overlaps = (page: Bounds, range: CalculationRangeRead) => page.top <= range.bottom && page.bottom >= range.top && page.left <= range.right && page.right >= range.left;

/** Comparator-order traversal; inclusive pruning never assumes point reads. A
 * leaf prefix maximum skips the nonintersecting row tail of sorted intervals. */
export function* intersectingReads(root: ReadIndexTree, range: CalculationRangeRead, onVisit?: () => void): Generator<Immutable<ReadIndexEntry>> {
  const stack = root ? [root] : [];
  while (stack.length) {
    const page = data(stack.pop()!); onVisit?.();
    if (!overlaps(page, range)) continue;
    if (!page.leaf) {for (let i = page.children.length - 1; i >= 0; i--) stack.push(page.children[i]); continue;}
    let low = 0, high = page.slots.length;
    while (low < high) {const middle = (low + high) >>> 1; if (page.prefixBottom[middle] < range.top) low = middle + 1; else high = middle;}
    for (let i = low; i < page.slots.length; i++) {
      const locator = locatorAt(page, i);
      if (locatorCoordinate(locator, 0) > range.bottom) break;
      if (locatorCoordinate(locator, 2) >= range.top && locatorCoordinate(locator, 1) <= range.right && locatorCoordinate(locator, 3) >= range.left) yield ownData(locatorEntry(locator));
    }
  }
}
function entries(token: TraceToken | undefined): Map<string, ReadLocator> {
  const result = new Map<string, ReadLocator>();
  if (token) for (const locator of traceLocators(token)) {
    result.set(JSON.stringify([locatorKind(locator), locatorSheet(locator), locatorCoordinate(locator, 0), locatorCoordinate(locator, 1),
      locatorCoordinate(locator, 2), locatorCoordinate(locator, 3)]), locator);
  }
  return result;
}
function cancellable<T>(plan: Generator<void, T>, cleanup: () => void): Generator<void, T> {
  const stop = plan.return.bind(plan), fail = plan.throw.bind(plan);
  plan.return = value => {try {return stop(value);} finally {cleanup();}};
  plan.throw = error => {try {return fail(error);} finally {cleanup();}};
  return plan;
}
/** Balanced page partitions: redistribute short tails instead of retaining an
 * underfull final page. The root alone may have fewer than the minimum. */
function partitions(length: number, maximum: number): number[] {
  const count = Math.ceil(length / maximum), size = Math.floor(length / count), extra = length % count;
  return Array.from({length: count}, (_, index) => size + (index < extra ? 1 : 0));
}
export class InitialReadIndexBuilder {
  #base: ReadIndex | undefined;
  readonly #groups = new Map<string, ReadLocator[]>();
  #closed = false;
  #plan?: Generator<void, ReadIndex>;
  constructor(base: ReadIndex) {this.#base = base;}
  update(owner: ReadIndexEntry["owner"], before: Immutable<CalculationDependencies> | undefined, after: Immutable<CalculationDependencies> | undefined): void {
    if (this.#closed) throw Error("Initial read index is closed.");
    if (before !== undefined) throw Error("Initial read index requires absent previous traces.");
    if (after) this.addTrace(captureDependencies(after, owner));
  }
  /** Only the sealed initial dependency projection supplies this capability. */
  addTrace(token: TraceToken): void {
    if (this.#closed) throw Error("Initial read index is closed.");
    for (const locator of traceLocators(token)) {
      const sheet = locatorSheet(locator);
      let group = this.#groups.get(sheet); if (!group) {group = []; this.#groups.set(sheet, group);} group.push(locator);
    }
  }

  planFinish(): Generator<void, ReadIndex> {
    if (this.#closed) throw Error("Initial read index is closed."); this.#closed = true;
    const base = this.#base!; this.#base = undefined;
    return this.#plan = planInitial(base, this.#groups, () => {this.#plan = undefined;});
  }
  discard(): void {
    this.#closed = true; this.#base = undefined;
    const plan = this.#plan; this.#plan = undefined; plan?.return({}); this.#groups.clear();
  }
}
function planInitial(base: ReadIndex, groups: Map<string, ReadLocator[]>, close: () => void): Generator<void, ReadIndex> {
  let source: ReadLocator[] = [], target: ReadLocator[] = [], level: ReadIndexNode[] = [], nextLevel: ReadIndexNode[] = [];
  let next: Record<string, ReadIndexTree> | undefined;
  const cleanup = () => {source.length = 0; target.length = 0; level.length = 0; nextLevel.length = 0; groups.clear(); next = undefined; base = {}; close();};
  const plan = (function* () {
    try {
      if (!groups.size) return base;
      next = Object.assign(Object.create(null), base); let work = 0;
      for (const [sheet, group] of groups) {
        source = group; target = new Array(source.length);
        for (let width = 1; width < source.length; width *= 2) {
          for (let start = 0; start < source.length; start += width * 2) {
            const middle = Math.min(start + width, source.length), end = Math.min(start + width * 2, source.length);
            let left = start, right = middle;
            for (let index = start; index < end; index++) {
              target[index] = right === end || left < middle && compareLocators(source[left], source[right]) <= 0 ? source[left++] : source[right++];
              if (++work % 128 === 0) yield;
            }
          }
          [source, target] = [target, source];
        }
        let count = 0;
        for (let i = 0; i < source.length; i++) {const locator = source[i]; if (count && compareLocators(source[count - 1], locator) === 0) source[count - 1] = locator; else source[count++] = locator; if (++work % 128 === 0) yield;}
        source.length = count; target.length = 0;
        let start = 0;
        for (const size of partitions(count, 256)) {level.push(sealLeaf(source.slice(start, start + size))); start += size; work += size; if (work >= 128) {work %= 128; yield;}}
        source.length = 0;
        while (level.length > 1) {
          let offset = 0;
          for (const size of partitions(level.length, 64)) {nextLevel.push(sealBranch(level.slice(offset, offset + size))); offset += size; work += size; if (work >= 128) {work %= 128; yield;}}
          level.length = 0; [level, nextLevel] = [nextLevel, level];
        }
        next![sheet] = level[0]; level.length = 0; groups.delete(sheet);
      }
      return ownData(next!);
    } finally {cleanup();}
  })();
  return cancellable(plan, cleanup);
}

type Edit = "insert" | "remove" | "replace";
const sameLocator = (a: ReadLocator, b: ReadLocator) => a.segment === b.segment && a.slot === b.slot;
type Working = ReadIndexNode | Draft;
interface Draft {leaf: boolean; entries: ReadLocator[]; children: Working[]; top: number; bottom: number; left: number; right: number; first: ReadLocator}
/** Private page drafts share touched paths within a batch. Every published page
 * is copied at most when its path or bounded sibling is edited. */
export class ReadIndexEditor {
  #base: ReadIndex | undefined;
  readonly #roots = new Map<string, Working | null>();
  readonly #drafts = new WeakSet<object>();
  #closed = false;
  #plan?: Generator<void, ReadIndex>;
  constructor(base: ReadIndex) {this.#base = base;}
  #isDraft(root: Working): root is Draft {return this.#drafts.has(root);}
  #first(root: Working): ReadLocator {return this.#isDraft(root) ? root.first : first(root);}
  #size(root: Working): number {return this.#isDraft(root) ? root.leaf ? root.entries.length : root.children.length : count(data(root));}
  #leaf(root: Working): boolean {return this.#isDraft(root) ? root.leaf : data(root).leaf;}
  #mutable(root: Working): Draft {
    if (this.#isDraft(root)) return root;
    const page = data(root);
    return this.#draft(page.leaf, page.leaf ? Array.from({length: page.slots.length}, (_, i) => locatorAt(page, i)) : [], page.leaf ? [] : [...page.children]);
  }
  #draft(leaf: boolean, entries: ReadLocator[], children: Working[]): Draft {
    const draft: Draft = {leaf, entries, children, top: 0, bottom: 0, left: 0, right: 0, first: undefined!}; this.#drafts.add(draft); return this.#refresh(draft);
  }
  #refresh(root: Draft): Draft {
    root.first = root.leaf ? root.entries[0] : root.children.length ? this.#first(root.children[0]) : undefined!;
    Object.assign(root, bounds(root.leaf ? root.entries.map(locator => ({top: locatorCoordinate(locator, 0), left: locatorCoordinate(locator, 1), bottom: locatorCoordinate(locator, 2), right: locatorCoordinate(locator, 3)}))
      : root.children.map(child => this.#isDraft(child) ? child : data(child)))); return root;
  }
  #edit(root: Working, locator: ReadLocator, edit: Edit): {roots: Working[]; changed: boolean} {
    if (this.#leaf(root)) {
      const page = this.#isDraft(root) ? undefined : data(root) as Leaf;
      const length = this.#size(root), get = (i: number) => page ? locatorAt(page, i) : (root as Draft).entries[i];
      let low = 0, high = length;
      while (low < high) {const middle = (low + high) >>> 1; if (compareLocators(get(middle), locator) < 0) low = middle + 1; else high = middle;}
      const exists = low < length && compareLocators(get(low), locator) === 0;
      if (edit === "insert" ? exists : !exists || edit === "replace" && sameLocator(get(low), locator)) return {roots: [root], changed: false};
      const draft = this.#mutable(root);
      // Equal comparator keys can still name a newly sealed trace segment.
      // Replacement must refresh every ancestor, including its first locator.
      if (edit === "replace") draft.entries[low] = locator;
      else if (edit === "insert") draft.entries.splice(low, 0, locator); else draft.entries.splice(low, 1);
      this.#refresh(draft);
      if (draft.entries.length <= 256) return {roots: [draft], changed: true};
      const right = this.#draft(true, draft.entries.splice(128), []); this.#refresh(draft); return {roots: [draft, right], changed: true};
    }
    const children = this.#isDraft(root) ? root.children : (data(root) as Branch).children;
    let low = 1, high = children.length;
    while (low < high) {const middle = (low + high) >>> 1; if (compareLocators(this.#first(children[middle]), locator) <= 0) low = middle + 1; else high = middle;}
    const index = low - 1, result = this.#edit(children[index], locator, edit);
    if (!result.changed) return {roots: [root], changed: false};
    const draft = this.#mutable(root); draft.children.splice(index, 1, ...result.roots);
    if (edit === "remove" && this.#size(draft.children[index]) < (this.#leaf(draft.children[index]) ? 128 : 32) && draft.children.length > 1) {
      const start = index ? index - 1 : 0, a = this.#mutable(draft.children[start]), b = this.#mutable(draft.children[start + 1]);
      const maximum = a.leaf ? 256 : 64, joined = a.leaf ? [...a.entries, ...b.entries] : [...a.children, ...b.children];
      if (joined.length <= maximum) {
        if (a.leaf) a.entries = joined as ReadLocator[]; else a.children = joined as Working[];
        this.#refresh(a); draft.children.splice(start, 2, a);
      } else {
        const middle = Math.floor(joined.length / 2);
        if (a.leaf) {a.entries = joined.slice(0, middle) as ReadLocator[]; b.entries = joined.slice(middle) as ReadLocator[];}
        else {a.children = joined.slice(0, middle) as Working[]; b.children = joined.slice(middle) as Working[];}
        this.#refresh(a); this.#refresh(b); draft.children.splice(start, 2, a, b);
      }
    }
    this.#refresh(draft);
    if (draft.children.length <= 64) return {roots: [draft], changed: true};
    const right = this.#draft(false, [], draft.children.splice(32)); this.#refresh(draft); return {roots: [draft, right], changed: true};
  }
  #change(sheet: string, locator: ReadLocator, edit: Edit): void {
    const root = this.#roots.has(sheet) ? this.#roots.get(sheet)! : this.#base![sheet] ?? null;
    if (!root) {if (edit === "insert") this.#roots.set(sheet, this.#draft(true, [locator], [])); return;}
    const result = this.#edit(root, locator, edit); if (!result.changed) return;
    let next = result.roots.length > 1 ? this.#draft(false, [], result.roots) : result.roots[0];
    while (this.#isDraft(next) && !next.leaf && next.children.length === 1) next = next.children[0];
    this.#roots.set(sheet, this.#size(next) ? next : null);
  }
  update(owner: ReadIndexEntry["owner"], before: Immutable<CalculationDependencies> | undefined, after: Immutable<CalculationDependencies> | undefined): void {
    if (this.#closed) throw Error("Read index editor is closed."); if (before === after) return;
    this.updateTrace(before && captureDependencies(before, owner), after && captureDependencies(after, owner, before));
  }
  updateTrace(before: TraceToken | undefined, after: TraceToken | undefined): void {
    if (this.#closed) throw Error("Read index editor is closed.");
    if (before === after || before && after && sameDependencyRanges(before, after)) return;
    const oldEntries = entries(before), newEntries = entries(after);
    for (const [key, locator] of oldEntries) if (!newEntries.has(key)) this.#change(locatorSheet(locator), locator, "remove");
    for (const [key, locator] of newEntries) {
      const previous = oldEntries.get(key);
      if (!previous) this.#change(locatorSheet(locator), locator, "insert");
      else if (!sameLocator(previous, locator)) this.#change(locatorSheet(locator), locator, "replace");
    }
  }
  /** Point operations also exercise the same persistent page editor. */
  change(entry: ReadIndexEntry, inserting: boolean): void {if (this.#closed) throw Error("Read index editor is closed."); this.#change(entry.sheet, entryLocator(entry), inserting ? "insert" : "remove");}
  planFinish(): Generator<void, ReadIndex> {
    if (this.#closed) throw Error("Read index editor is closed."); this.#closed = true;
    let base = this.#base!; this.#base = undefined;
    const roots = this.#roots, drafts = this.#drafts;
    const pending: {root: Working; visited: boolean}[] = [], sealed = new Map<Draft, ReadIndexNode>();
    let next: Record<string, ReadIndexTree> | undefined;
    const cleanup = () => {roots.clear(); pending.length = 0; sealed.clear(); next = undefined; base = {}; this.#plan = undefined;};
    const plan = (function* () {
      try {
        if (!roots.size) return base;
        next = Object.assign(Object.create(null), base); let work = 0;
        for (const [sheet, root] of roots) {
          if (root) pending.push({root, visited: false});
          while (pending.length) {
            const current = pending.pop()!;
            if (!drafts.has(current.root)) continue;
            const draft = current.root as Draft;
            if (!current.visited && !draft.leaf) {pending.push({root: draft, visited: true}); for (const child of draft.children) pending.push({root: child, visited: false});}
            else sealed.set(draft, draft.leaf ? sealLeaf(draft.entries) : sealBranch(draft.children.map(child => drafts.has(child) ? sealed.get(child as Draft)! : child as ReadIndexNode)));
            work += draft.leaf ? draft.entries.length : draft.children.length;
            if (work >= 128) {work %= 128; yield;}
          }
          if (root) next![sheet] = drafts.has(root) ? sealed.get(root as Draft)! : root as ReadIndexNode; else delete next![sheet];
          sealed.clear(); roots.delete(sheet);
        }
        return ownData(next!);
      } finally {cleanup();}
    })();
    return this.#plan = cancellable(plan, cleanup);
  }
  discard(): void {this.#closed = true; this.#base = undefined; const plan = this.#plan; this.#plan = undefined; plan?.return({}); this.#roots.clear();}
}
function finish(editor: ReadIndexEditor): ReadIndex {const plan = editor.planFinish(); let step = plan.next(); while (!step.done) step = plan.next(); return step.value;}
export function insertRead(root: ReadIndexTree, entry: ReadIndexEntry): ReadIndexTree {const editor = new ReadIndexEditor({[entry.sheet]: root}); editor.change(entry, true); return finish(editor)[entry.sheet] ?? null;}
export function removeRead(root: ReadIndexTree, entry: ReadIndexEntry): ReadIndexTree {const editor = new ReadIndexEditor({[entry.sheet]: root}); editor.change(entry, false); return finish(editor)[entry.sheet] ?? null;}
export function updateReadIndex(index: ReadIndex, owner: ReadIndexEntry["owner"], before: Immutable<CalculationDependencies> | undefined, after: Immutable<CalculationDependencies> | undefined): ReadIndex {
  const editor = new ReadIndexEditor(index); editor.update(owner, before, after); return finish(editor);
}
/** Private census/invariant reader. Buffers and mutable page payloads never escape. */
export function* readIndexPages(root: ReadIndexTree): Generator<{page: ReadIndexNode; leaf: boolean; count: number; depth: number; segments: number; segmentTokens: readonly TraceSegment[]; bytes: number; bounds: Bounds}> {
  const pending = root ? [{root, depth: 0}] : [];
  while (pending.length) {const {root: page, depth} = pending.pop()!, value = data(page);
    yield {page, leaf: value.leaf, count: count(value), depth, segments: value.leaf ? value.segments.length : 0,
      segmentTokens: value.leaf ? [...value.segments] : [],
      bytes: value.leaf ? value.selectors.byteLength + value.slots.byteLength + value.prefixBottom.byteLength : 0,
      bounds: {top: value.top, bottom: value.bottom, left: value.left, right: value.right}};
    if (!value.leaf) for (const root of value.children) pending.push({root, depth: depth + 1});
  }
}

import type { CalculationDependencies, CalculationRangeRead } from "../model/calculation-dependencies";
import { ownData, type Immutable } from "./owned-data";

export type ReadKind = "values" | "inputs" | "occupancy";
export interface ReadIndexEntry extends CalculationRangeRead {
  readonly owner: { readonly sheetId: string; readonly row: number; readonly col: number };
  readonly kind: ReadKind;
}
export interface ReadIndexNode {
  readonly entry: ReadIndexEntry;
  readonly height: number;
  readonly maximumBottom: number;
  readonly minimumLeft: number;
  readonly maximumRight: number;
  readonly left: ReadIndexTree;
  readonly right: ReadIndexTree;
}
export type ReadIndexTree = Immutable<ReadIndexNode> | null;
export type ReadIndex = Readonly<Record<string, ReadIndexTree>>;
const height = (node: ReadIndexTree) => node?.height ?? 0;
const compareText = (a: string, b: string) => a < b ? -1 : a > b ? 1 : 0;
function compare(a: ReadIndexEntry, b: ReadIndexEntry): number {
  return a.top - b.top || a.left - b.left || a.bottom - b.bottom || a.right - b.right
    || compareText(a.owner.sheetId, b.owner.sheetId) || a.owner.row - b.owner.row || a.owner.col - b.owner.col || compareText(a.kind, b.kind);
}
function node(entry: ReadIndexEntry, left: ReadIndexTree, right: ReadIndexTree): Immutable<ReadIndexNode> {
  return ownData({ entry, left, right, height: 1 + Math.max(height(left), height(right)),
    maximumBottom: Math.max(entry.bottom, left?.maximumBottom ?? -Infinity, right?.maximumBottom ?? -Infinity),
    minimumLeft: Math.min(entry.left, left?.minimumLeft ?? Infinity, right?.minimumLeft ?? Infinity),
    maximumRight: Math.max(entry.right, left?.maximumRight ?? -Infinity, right?.maximumRight ?? -Infinity) });
}
function rotateLeft(root: Immutable<ReadIndexNode>): Immutable<ReadIndexNode> {
  const right = root.right!;
  return node(right.entry, node(root.entry, root.left, right.left), right.right);
}
function rotateRight(root: Immutable<ReadIndexNode>): Immutable<ReadIndexNode> {
  const left = root.left!;
  return node(left.entry, left.left, node(root.entry, left.right, root.right));
}
function balance(root: Immutable<ReadIndexNode>): Immutable<ReadIndexNode> {
  if (height(root.left) > height(root.right) + 1) {
    if (height(root.left!.right) > height(root.left!.left)) root = node(root.entry, rotateLeft(root.left!), root.right);
    return rotateRight(root);
  }
  if (height(root.right) > height(root.left) + 1) {
    if (height(root.right!.left) > height(root.right!.right)) root = node(root.entry, root.left, rotateRight(root.right!));
    return rotateLeft(root);
  }
  return root;
}

export function insertRead(root: ReadIndexTree, entry: ReadIndexEntry): ReadIndexTree {
  if (!root) return node(entry, null, null);
  const order = compare(entry, root.entry);
  if (!order) return root;
  if (order < 0) {
    const left = insertRead(root.left, entry);
    return left === root.left ? root : balance(node(root.entry, left, root.right));
  }
  const right = insertRead(root.right, entry);
  return right === root.right ? root : balance(node(root.entry, root.left, right));
}
export function removeRead(root: ReadIndexTree, entry: ReadIndexEntry): ReadIndexTree {
  if (!root) return root;
  const order = compare(entry, root.entry);
  if (order < 0) {
    const left = removeRead(root.left, entry);
    return left === root.left ? root : balance(node(root.entry, left, root.right));
  }
  if (order > 0) {
    const right = removeRead(root.right, entry);
    return right === root.right ? root : balance(node(root.entry, root.left, right));
  }
  if (!root.left) return root.right;
  if (!root.right) return root.left;
  let successor = root.right;
  while (successor.left) successor = successor.left;
  return balance(node(successor.entry, root.left, removeRead(root.right, successor.entry)));
}
export function* intersectingReads(root: ReadIndexTree, range: CalculationRangeRead, onVisit?: () => void): Generator<ReadIndexEntry> {
  const stack = root ? [root] : [];
  while (stack.length) {
    const current = stack.pop()!;
    onVisit?.();
    if (current.maximumBottom < range.top || current.minimumLeft > range.right || current.maximumRight < range.left) continue;
    if (current.left) stack.push(current.left);
    if (current.entry.top > range.bottom) continue;
    const entry = current.entry;
    if (entry.bottom >= range.top && entry.left <= range.right && entry.right >= range.left) yield entry;
    if (current.right) stack.push(current.right);
  }
}

function traceEntries(owner: ReadIndexEntry["owner"], reads: Immutable<CalculationDependencies> | undefined) {
  const result = new Map<string, ReadIndexEntry>();
  if (reads) for (const kind of ["values", "inputs", "occupancy"] as const) for (const range of reads[kind]) {
    result.set(JSON.stringify([kind, range.sheet, range.top, range.left, range.bottom, range.right]), { ...range, owner, kind });
  }
  return result;
}

/** One stable initial projection supplies each owner once. Actual traces are
 * sorted and sealed directly, without incremental AVL edits or draft nodes. */
export class InitialReadIndexBuilder {
  readonly #groups = new Map<string, Immutable<ReadIndexEntry>[]>();
  #closed = false;
  #plan?: Generator<void, ReadIndex>;
  constructor(readonly base: ReadIndex) {}

  update(owner: ReadIndexEntry["owner"], before: Immutable<CalculationDependencies> | undefined,
    after: Immutable<CalculationDependencies> | undefined): void {
    if (this.#closed) throw Error("Initial read index is closed.");
    if (before !== undefined) throw Error("Initial read index requires absent previous traces.");
    if (!after) return;
    let capturedOwner: Immutable<ReadIndexEntry["owner"]> | undefined;
    for (const kind of ["values", "inputs", "occupancy"] as const) for (const range of after[kind]) {
      let entries = this.#groups.get(range.sheet);
      if (!entries) {entries = []; this.#groups.set(range.sheet, entries);}
      entries.push(ownData({...range, owner: capturedOwner ??= ownData(owner), kind}));
    }
  }

  planFinish(): Generator<void, ReadIndex> {
    if (this.#closed) throw Error("Initial read index is closed.");
    this.#closed = true;
    return this.#plan = planInitialReadIndex(this.base, this.#groups, () => {this.#plan = undefined;});
  }

  discard(): void {
    this.#closed = true;
    const plan = this.#plan;
    this.#plan = undefined;
    plan?.return(this.base);
    this.#groups.clear();
  }
}

function planInitialReadIndex(base: ReadIndex, groups: Map<string, Immutable<ReadIndexEntry>[]>, close: () => void): Generator<void, ReadIndex> {
  type Frame = {start: number; end: number; stage: number; left: ReadIndexTree; right: ReadIndexTree};
  let source: Immutable<ReadIndexEntry>[] = [], target: Immutable<ReadIndexEntry>[] = [];
  const frames: Frame[] = [];
  const cleanup = () => {source.length = 0; target.length = 0; frames.length = 0; groups.clear(); close();};
  const plan = (function* () {
    try {
      if (!groups.size) return base;
      const next: Record<string, ReadIndexTree> = Object.assign(Object.create(null), base);
      let work = 0;
      for (const [sheet, entries] of groups) {
        source = entries; target = new Array(entries.length);
        // Stable bottom-up merge sort. Every copied entry is a checkpoint unit,
        // including tails, so a large merge never hides an unbounded loop.
        for (let width = 1; width < source.length; width *= 2) {
          for (let start = 0; start < source.length; start += width * 2) {
            const middle = Math.min(start + width, source.length), end = Math.min(start + width * 2, source.length);
            let left = start, right = middle;
            for (let index = start; index < end; index++) {
              target[index] = right === end || left < middle && compare(source[left], source[right]) <= 0 ? source[left++] : source[right++];
              if (++work % 128 === 0) yield;
            }
          }
          [source, target] = [target, source];
        }
        // traceEntries keeps the last duplicate within each kind and owner.
        // The shared comparator includes every part of that identity.
        let count = 0;
        for (let index = 0; index < source.length; index++) {
          const entry = source[index];
          if (count && compare(source[count - 1], entry) === 0) source[count - 1] = entry;
          else source[count++] = entry;
          if (++work % 128 === 0) yield;
        }
        source.length = count; target.length = 0;
        frames.push({start: 0, end: count, stage: 0, left: null, right: null});
        while (frames.length) {
          const frame = frames[frames.length - 1], middle = Math.floor((frame.start + frame.end) / 2);
          if (frame.stage++ === 0) {
            if (frame.start < middle) frames.push({start: frame.start, end: middle, stage: 0, left: null, right: null});
          } else if (frame.stage === 2) {
            if (middle + 1 < frame.end) frames.push({start: middle + 1, end: frame.end, stage: 0, left: null, right: null});
          } else {
            const tree = node(source[middle], frame.left, frame.right);
            source[middle] = undefined as never;
            frames.pop();
            const parent = frames[frames.length - 1];
            if (!parent) next[sheet] = tree;
            else if (parent.stage === 1) parent.left = tree;
            else parent.right = tree;
          }
          if (++work % 128 === 0) yield;
        }
        source.length = 0; groups.delete(sheet);
      }
      return ownData(next);
    } finally {cleanup();}
  })();
  // Unstarted generators do not enter finally on return/throw.
  const stop = plan.return.bind(plan), fail = plan.throw.bind(plan);
  plan.return = value => {try {return stop(value);} finally {cleanup();}};
  plan.throw = error => {try {return fail(error);} finally {cleanup();}};
  return plan;
}

/** Apply one formula's actual trace delta while preserving untouched subtrees. */
export function updateReadIndex(index: ReadIndex, owner: ReadIndexEntry["owner"], before: Immutable<CalculationDependencies> | undefined,
  after: Immutable<CalculationDependencies> | undefined): ReadIndex {
  if (before === after) return index;
  const oldEntries = traceEntries(owner, before), newEntries = traceEntries(owner, after);
  let next: Record<string, ReadIndexTree> | undefined;
  for (const [source, target, change] of [[oldEntries, newEntries, removeRead], [newEntries, oldEntries, insertRead]] as const) {
    for (const [key, entry] of source) {
      if (target.has(key)) continue;
      next ??= { ...index };
      const tree = Object.hasOwn(next, entry.sheet) ? next[entry.sheet] : null;
      const updated = change(tree, entry);
      if (updated) next[entry.sheet] = updated;
      else delete next[entry.sheet];
    }
  }
  return next ? ownData(next) : index;
}


type WorkingTree = ReadIndexTree | WorkingNode;
interface WorkingNode {
  entry: Immutable<ReadIndexEntry>;
  height: number;
  maximumBottom: number;
  minimumLeft: number;
  maximumRight: number;
  left: WorkingTree;
  right: WorkingTree;
}

/** One calculation's private AVL edits. Published nodes are copied only when
 * their path changes; subsequent edits reuse those copies. Finish freezes the
 * reachable drafts bottom-up, retaining every untouched published subtree. */
export class ReadIndexEditor {
  readonly #base: ReadIndex;
  readonly #roots = new Map<string, WorkingTree>();
  readonly #drafts = new WeakSet<object>();
  #closed = false;
  constructor(base: ReadIndex) {this.#base = base;}

  #mutable(root: NonNullable<WorkingTree>): WorkingNode {
    if (this.#drafts.has(root)) return root as WorkingNode;
    const draft = {...root};
    this.#drafts.add(draft);
    return draft;
  }
  #refresh(root: WorkingNode): WorkingNode {
    root.height = 1 + Math.max(root.left?.height ?? 0, root.right?.height ?? 0);
    root.maximumBottom = Math.max(root.entry.bottom, root.left?.maximumBottom ?? -Infinity, root.right?.maximumBottom ?? -Infinity);
    root.minimumLeft = Math.min(root.entry.left, root.left?.minimumLeft ?? Infinity, root.right?.minimumLeft ?? Infinity);
    root.maximumRight = Math.max(root.entry.right, root.left?.maximumRight ?? -Infinity, root.right?.maximumRight ?? -Infinity);
    return root;
  }
  #rotateLeft(root: WorkingNode): WorkingNode {
    const right = this.#mutable(root.right!);
    root.right = right.left;
    right.left = this.#refresh(root);
    return this.#refresh(right);
  }
  #rotateRight(root: WorkingNode): WorkingNode {
    const left = this.#mutable(root.left!);
    root.left = left.right;
    left.right = this.#refresh(root);
    return this.#refresh(left);
  }
  #balance(root: WorkingNode): WorkingNode {
    this.#refresh(root);
    if ((root.left?.height ?? 0) > (root.right?.height ?? 0) + 1) {
      if ((root.left!.right?.height ?? 0) > (root.left!.left?.height ?? 0)) root.left = this.#rotateLeft(this.#mutable(root.left!));
      return this.#rotateRight(root);
    }
    if ((root.right?.height ?? 0) > (root.left?.height ?? 0) + 1) {
      if ((root.right!.left?.height ?? 0) > (root.right!.right?.height ?? 0)) root.right = this.#rotateRight(this.#mutable(root.right!));
      return this.#rotateLeft(root);
    }
    return root;
  }
  #insert(root: WorkingTree, entry: Immutable<ReadIndexEntry>): WorkingTree {
    if (!root) {
      const draft: WorkingNode = {entry, left: null, right: null, height: 1, maximumBottom: entry.bottom, minimumLeft: entry.left, maximumRight: entry.right};
      this.#drafts.add(draft);
      return draft;
    }
    const order = compare(entry, root.entry);
    if (!order) return root;
    const side = order < 0 ? "left" : "right", child = this.#insert(root[side], entry);
    if (child === root[side] && !this.#drafts.has(root)) return root;
    const draft = this.#mutable(root);
    draft[side] = child;
    return this.#balance(draft);
  }
  #remove(root: WorkingTree, entry: ReadIndexEntry): WorkingTree {
    if (!root) return root;
    const order = compare(entry, root.entry);
    if (order) {
      const side = order < 0 ? "left" : "right", child = this.#remove(root[side], entry);
      if (child === root[side] && !this.#drafts.has(root)) return root;
      const draft = this.#mutable(root);
      draft[side] = child;
      return this.#balance(draft);
    }
    if (!root.left) return root.right;
    if (!root.right) return root.left;
    let successor = root.right;
    while (successor.left) successor = successor.left;
    const draft = this.#mutable(root);
    draft.entry = successor.entry;
    draft.right = this.#remove(root.right, successor.entry);
    return this.#balance(draft);
  }
  update(owner: ReadIndexEntry["owner"], before: Immutable<CalculationDependencies> | undefined, after: Immutable<CalculationDependencies> | undefined): void {
    if (this.#closed) throw Error("Read index editor is closed.");
    if (before === after) return;
    const oldEntries = traceEntries(owner, before), newEntries = traceEntries(owner, after);
    let capturedOwner: Immutable<ReadIndexEntry["owner"]> | undefined;
    for (const [source, target, inserting] of [[oldEntries, newEntries, false], [newEntries, oldEntries, true]] as const) {
      for (const [key, entry] of source) {
        if (target.has(key)) continue;
        let tree: WorkingTree = null;
        if (this.#roots.has(entry.sheet)) tree = this.#roots.get(entry.sheet)!;
        else if (Object.hasOwn(this.#base, entry.sheet)) tree = this.#base[entry.sheet];
        let updated: WorkingTree;
        if (inserting) updated = this.#insert(tree, ownData({...entry, owner: capturedOwner ??= ownData(owner)}));
        else updated = this.#remove(tree, entry);
        if (updated !== tree || updated && this.#drafts.has(updated)) this.#roots.set(entry.sheet, updated);
      }
    }
  }
  planFinish(): Generator<void, ReadIndex> {
    if (this.#closed) throw Error("Read index editor is closed.");
    this.#closed = true;
    const roots = this.#roots, drafts = this.#drafts, base = this.#base;
    return (function* () {
      if (!roots.size) return base;
      const next: Record<string, ReadIndexTree> = Object.assign(Object.create(null), base);
      let work = 0;
      for (const [sheet, root] of roots) {
        const sealed = new Map<WorkingNode, ReadIndexTree>();
        const pending: {root: WorkingTree; visited: boolean}[] = [{root, visited: false}];
        while (pending.length) {
          if (++work % 128 === 0) yield;
          const current = pending.pop()!;
          if (!current.root || !drafts.has(current.root)) continue;
          const draft = current.root as WorkingNode;
          if (!current.visited) {
            pending.push({root: draft, visited: true}, {root: draft.right, visited: false}, {root: draft.left, visited: false});
          } else {
            const left = draft.left && drafts.has(draft.left) ? sealed.get(draft.left as WorkingNode)! : draft.left as ReadIndexTree;
            const right = draft.right && drafts.has(draft.right) ? sealed.get(draft.right as WorkingNode)! : draft.right as ReadIndexTree;
            sealed.set(draft, node(draft.entry, left, right));
          }
        }
        const tree = root && drafts.has(root) ? sealed.get(root as WorkingNode)! : root as ReadIndexTree;
        if (tree) next[sheet] = tree; else delete next[sheet];
      }
      return ownData(next);
    })();
  }
}

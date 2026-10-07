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

/** Apply one formula's actual trace delta while preserving untouched subtrees. */
export function updateReadIndex(index: ReadIndex, owner: ReadIndexEntry["owner"], before: Immutable<CalculationDependencies> | undefined,
  after: Immutable<CalculationDependencies> | undefined): ReadIndex {
  if (before === after) return index;
  function entries(reads: Immutable<CalculationDependencies> | undefined) {
    const result = new Map<string, ReadIndexEntry>();
    if (reads) for (const kind of ["values", "inputs", "occupancy"] as const) for (const range of reads[kind]) {
      result.set(JSON.stringify([kind, range.sheet, range.top, range.left, range.bottom, range.right]), { ...range, owner, kind });
    }
    return result;
  }
  const oldEntries = entries(before), newEntries = entries(after);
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

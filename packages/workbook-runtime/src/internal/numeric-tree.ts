import { ownData, type Immutable } from "./owned-data";

type Leaf<Value> = { readonly kind: "leaf"; readonly key: number; readonly value: Immutable<Value> };
type Branch<Value> = { readonly kind: "branch"; readonly children: readonly NumericTree<Value>[] };
export type NumericTree<Value> = Leaf<Value> | Branch<Value> | null;
export type NumericChange<Value> =
  | { readonly key: number; readonly present: false }
  | { readonly key: number; readonly present: true; readonly value: Value | Immutable<Value> };

export function assertIndex(index: number): void {
  if (!Number.isSafeInteger(index) || index < 0) throw new RangeError("Index must be a nonnegative safe integer.");
}

// Arithmetic, not bitwise operators: workbook coordinates can exceed 32 bits.
function digit(key: number, depth: number): number {
  return Math.floor(key / 16 ** depth) % 16;
}

export function findNumeric<Value>(tree: NumericTree<Value>, key: number): Leaf<Value> | null {
  assertIndex(key);
  let node = tree;
  let depth = 0;
  while (node?.kind === "branch") node = node.children[digit(key, depth++)] ?? null;
  return node?.key === key ? node : null;
}

/** Persistent radix tree. Only the changed path is allocated and sealed. */
export function setNumeric<Value>(tree: NumericTree<Value>, key: number, value: Value | Immutable<Value>): NumericTree<Value> {
  assertIndex(key);
  const next = ownData({ kind: "leaf", key, value }) as Leaf<Value>;
  function set(node: NumericTree<Value>, depth: number): NumericTree<Value> {
    if (!node) return next;
    if (node.kind === "leaf") {
      if (node.key === key) return Object.is(node.value, next.value) ? node : next;
      const oldSlot = digit(node.key, depth);
      const newSlot = digit(key, depth);
      const children: NumericTree<Value>[] = [];
      if (oldSlot === newSlot) children[oldSlot] = set(node, depth + 1);
      else { children[oldSlot] = node; children[newSlot] = next; }
      return ownData({ kind: "branch", children }) as Branch<Value>;
    }
    const slot = digit(key, depth);
    const previous = node.children[slot] ?? null;
    const child = set(previous, depth + 1);
    if (previous === child) return node;
    const children = [...node.children];
    children[slot] = child;
    return ownData({ kind: "branch", children }) as Branch<Value>;
  }
  return set(tree, 0);
}

export function deleteNumeric<Value>(tree: NumericTree<Value>, key: number): NumericTree<Value> {
  assertIndex(key);
  function remove(node: NumericTree<Value>, depth: number): NumericTree<Value> {
    if (!node) return null;
    if (node.kind === "leaf") return node.key === key ? null : node;
    const slot = digit(key, depth);
    const previous = node.children[slot] ?? null;
    const child = remove(previous, depth + 1);
    if (previous === child) return node;
    const children = [...node.children];
    children[slot] = child;
    const remaining = children.filter((entry) => entry != null);
    if (remaining.length === 0) return null;
    // A branch's depth determines its key digits. Only leaves can be lifted.
    if (remaining.length === 1 && remaining[0]!.kind === "leaf") return remaining[0]!;
    return ownData({ kind: "branch", children }) as Branch<Value>;
  }
  return remove(tree, 0);
}

/**
 * Apply a batch by grouping changes down the radix paths. Each affected branch
 * is rebuilt once, rather than once per cell. Inputs are owned before assembly.
 */
export function changeNumeric<Value>(tree: NumericTree<Value>, changes: Iterable<NumericChange<Value>>): NumericTree<Value> {
  const plan = planChangeNumeric(tree, changes);
  let step = plan.next();
  while (!step.done) step = plan.next();
  return step.value;
}

/** Detached assembly checkpoints every 128 visited nodes or map entries,
 * including reconciliation and grouping. No partial directory escapes. */
export function* planChangeNumeric<Value>(tree: NumericTree<Value>, changes: Iterable<NumericChange<Value>>,
  onVisit?: () => void): Generator<void, NumericTree<Value>> {
  let work = 0;
  function checkpoint(): boolean {onVisit?.(); return ++work % 128 === 0;}
  const entries = new Map<number, Leaf<Value> | null>();
  for (const change of changes) {
    if (checkpoint()) yield;
    assertIndex(change.key);
    entries.set(change.key, change.present
      ? ownData({ kind: "leaf", key: change.key, value: change.value }) as Leaf<Value>
      : null);
  }
  function* apply(node: NumericTree<Value>, writes: ReadonlyMap<number, Leaf<Value> | null>, depth: number): Generator<void, NumericTree<Value>> {
    if (checkpoint()) yield;
    if (writes.size === 0) return node;
    if (!node) {
      let single: Leaf<Value> | null = null, multiple = false;
      for (const leaf of writes.values()) {
        if (checkpoint()) yield;
        if (!leaf) continue;
        if (single) {multiple = true; break;}
        single = leaf;
      }
      if (!multiple) return single;
      // New compact rows commonly place each leaf in a distinct radix slot.
      // Assemble that branch directly instead of allocating one singleton Map
      // per leaf. Null writes cannot change an empty tree; collisions retain
      // the general grouped path below, including its depth/compaction rules.
      const distinct: NumericTree<Value>[] = [];
      let collision = false;
      for (const leaf of writes.values()) {
        if (checkpoint()) yield;
        if (!leaf) continue;
        const slot = digit(leaf.key, depth);
        if (distinct[slot]) {collision = true; break;}
        distinct[slot] = leaf;
      }
      if (!collision) return ownData({kind: "branch", children: distinct}) as Branch<Value>;
    }
    const children: NumericTree<Value>[] = node?.kind === "branch" ? [...node.children] : [];
    let pending = writes;
    if (node?.kind === "leaf") {
      // Only leaf reconciliation removes entries. Branch grouping can consume
      // its private input map directly without copying every affected key.
      const reconciled = new Map<number, Leaf<Value> | null>();
      for (const [key, leaf] of writes) {if (checkpoint()) yield; reconciled.set(key, leaf);}
      pending = reconciled;
      let retained: NumericTree<Value> = node;
      if (reconciled.has(node.key)) {
        const replacement = reconciled.get(node.key)!;
        retained = replacement && Object.is(replacement.value, node.value) ? node : replacement;
        reconciled.delete(node.key);
      }
      // Deleting absent keys cannot alter a leaf or require a new branch.
      for (const [key, replacement] of reconciled) {if (checkpoint()) yield; if (!replacement) reconciled.delete(key);}
      if (pending.size === 0) return retained;
      if (retained) children[digit(node.key, depth)] = retained;
    }
    const groups = new Map<number, Map<number, Leaf<Value> | null>>();
    for (const [key, leaf] of pending) {
      if (checkpoint()) yield;
      const slot = digit(key, depth);
      let group = groups.get(slot);
      if (!group) { group = new Map(); groups.set(slot, group); }
      group.set(key, leaf);
    }
    let changed = node?.kind !== "branch";
    for (const [slot, group] of groups) {
      const previous = children[slot] ?? null;
      const next = yield* apply(previous, group, depth + 1);
      if (previous !== next) { children[slot] = next; changed = true; }
    }
    if (!changed) return node;
    const remaining = children.filter((entry) => entry != null);
    if (remaining.length === 0) return null;
    if (remaining.length === 1 && remaining[0]!.kind === "leaf") return remaining[0]!;
    return ownData({ kind: "branch", children }) as Branch<Value>;
  }
  return yield* apply(tree, entries, 0);
}

/** Storage order is deliberately unspecified; callers order only when needed. */
export function* numericEntries<Value>(tree: NumericTree<Value>): Generator<readonly [number, Immutable<Value>]> {
  if (!tree) return;
  // One iterator keeps full-store scans from allocating a generator per node.
  // Reverse pushes retain the existing depth-first storage order.
  const pending: NonNullable<NumericTree<Value>>[] = [tree];
  while (pending.length) {
    const node = pending.pop()!;
    if (node.kind === "leaf") yield [node.key, node.value];
    else for (let index = node.children.length - 1; index >= 0; index--) {
      const child = node.children[index];
      if (child) pending.push(child);
    }
  }
}


/** Inclusive range traversal. A branch fixes the low radix digits, so prune
 * whenever its arithmetic progression has no key in the requested interval.
 * This preserves storage order and never enumerates empty coordinates. Optional
 * accounting observes every non-null node, including pruned and nonmatching nodes. */
export function* numericEntriesInRange<Value>(tree: NumericTree<Value>, minimum: number, maximum: number, onVisit?: () => void): Generator<readonly [number, Immutable<Value>]> {
  assertIndex(minimum); assertIndex(maximum);
  if (minimum > maximum) return;
  const pending = [{node: tree, prefix: 0, stride: 1}];
  while (pending.length) {
    const {node, prefix, stride} = pending.pop()!;
    if (!node) continue;
    onVisit?.();
    const first = prefix >= minimum ? prefix : prefix + Math.ceil((minimum - prefix) / stride) * stride;
    if (first > maximum) continue;
    if (node.kind === "leaf") {
      if (node.key >= minimum && node.key <= maximum) yield [node.key, node.value];
      continue;
    }
    // Reverse push preserves the recursive depth-first order and callback count.
    const children = node.children;
    for (let slot = children.length - 1; slot >= 0; slot--) {
      const child = children[slot];
      if (child) pending.push({node: child, prefix: prefix + slot * stride, stride: stride * 16});
    }
  }
}

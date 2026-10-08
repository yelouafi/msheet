import type {AuthoredCell, CalculatedCell} from "../model/workbook";
import type {CellStore} from "../internal/cell-store";
import type {NumericTree} from "../internal/numeric-tree";
import {ownData} from "../internal/owned-data";

/** Initial literal projection has the authored tree's exact occupancy. Map that
 * tree directly instead of building a second per-coordinate editor/effect map.
 * This is used only after calculation has established that no formulas exist. */
export function* planInitialLiteralProjection(cells: CellStore<AuthoredCell>): Generator<void, CellStore<CalculatedCell>> {
  let work = 0;
  const values = new WeakMap<object, CalculatedCell>();
  function* columns(node: NumericTree<AuthoredCell>): Generator<void, NumericTree<CalculatedCell>> {
    if (!node) return null;
    if (++work % 128 === 0) yield;
    if (node.kind === "leaf") {
      const content = node.value.content;
      if (content.kind !== "literal") throw new Error("Literal projection requires literal authored cells.");
      let value = values.get(content);
      if (!value) {value = ownData({value: content.value}); values.set(content, value);}
      return ownData({kind: "leaf" as const, key: node.key, value});
    }
    const children: NumericTree<CalculatedCell>[] = [];
    for (let slot = 0; slot < node.children.length; slot++)
      if (node.children[slot]) children[slot] = yield* columns(node.children[slot]);
    return ownData({kind: "branch" as const, children});
  }
  function* rows(node: CellStore<AuthoredCell>): Generator<void, CellStore<CalculatedCell>> {
    if (!node) return null;
    if (++work % 128 === 0) yield;
    if (node.kind === "leaf") return ownData({kind: "leaf" as const, key: node.key,
      value: yield* columns(node.value as NumericTree<AuthoredCell>)});
    const children: CellStore<CalculatedCell>[] = [];
    for (let slot = 0; slot < node.children.length; slot++)
      if (node.children[slot]) children[slot] = yield* rows(node.children[slot]);
    return ownData({kind: "branch" as const, children});
  }
  return yield* rows(cells);
}

import {ownData, type Immutable} from "./owned-data";
import type {NumericTree} from "./numeric-tree";
import type {CellBlockCodec} from "./cell-store-codec";

export interface CellBlock<Value> {
  readonly low: number;
  readonly high: number;
  readonly values?: readonly Value[];
  readonly single?: Value;
}
export type CellDirectory<Value> = NumericTree<NumericTree<CellBlock<Value>>>;
export interface CellStoreRoot<Value> {
  readonly kind: "cell-store";
  readonly payloadType?: Immutable<Value>;
}

// Only the already-owned token escapes. Directory nodes and packed block data
// remain private; weak keys let retained versions determine their lifetime.
const directories = new WeakMap<object, CellDirectory<unknown>>();
const codecs = new WeakMap<object, CellBlockCodec<unknown>>();
export function isCellStoreRoot(value: object): boolean {return directories.has(value);}
export function cellDirectory<Value>(root: CellStoreRoot<Value> | null): CellDirectory<Value> {
  return root === null ? null : directories.get(root)! as CellDirectory<Value>;
}
export function cellCodec<Value>(root: CellStoreRoot<Value> | null): CellBlockCodec<Value> | undefined {
  return root ? codecs.get(root) as CellBlockCodec<Value> | undefined : undefined;
}
export function createCellStoreRoot<Value>(directory: CellDirectory<Value>, codec?: CellBlockCodec<Value>): CellStoreRoot<Value> | null {
  if (!directory) return null;
  const root = ownData({kind: "cell-store" as const});
  directories.set(root, directory as CellDirectory<unknown>);
  if (codec) codecs.set(root, codec as CellBlockCodec<unknown>);
  return root;
}

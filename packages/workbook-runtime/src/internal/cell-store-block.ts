import {ownData, type Immutable} from "./owned-data";
import type {CellBlock} from "./cell-store-root";

export interface CellBlockDraft<Value> {low: number; high: number; slots: Immutable<Value>[]}
export function hasBlockOffset(block: Pick<CellBlock<unknown>, "low" | "high">, offset: number): boolean {
  return !!((offset < 32 ? block.low : block.high) & (1 << (offset % 32)));
}
function population(mask: number): number {
  mask -= (mask >>> 1) & 0x55555555;
  mask = (mask & 0x33333333) + ((mask >>> 2) & 0x33333333);
  return (((mask + (mask >>> 4)) & 0x0f0f0f0f) * 0x01010101) >>> 24;
}
export function blockValue<Value>(block: Immutable<CellBlock<Value>>, offset: number): Immutable<Value> {
  const bit = offset % 32, preceding = bit === 0 ? 0 : 0xffffffff >>> (32 - bit);
  return block.values[(offset < 32 ? 0 : population(block.low)) + population((offset < 32 ? block.low : block.high) & preceding)];
}
export function draftCellBlock<Value>(block?: Immutable<CellBlock<Value>>): CellBlockDraft<Value> {
  const draft: CellBlockDraft<Value> = {low: block?.low ?? 0, high: block?.high ?? 0, slots: []};
  if (block) for (let offset = 0; offset < 64; offset++)
    if (hasBlockOffset(block, offset)) draft.slots[offset] = blockValue(block, offset);
  return draft;
}
export function writeBlockOffset<Value>(draft: CellBlockDraft<Value>, offset: number, value: Immutable<Value>): void {
  if (offset < 32) draft.low = (draft.low | (1 << offset)) >>> 0;
  else draft.high = (draft.high | (1 << (offset - 32))) >>> 0;
  draft.slots[offset] = value;
}
export function deleteBlockOffset<Value>(draft: CellBlockDraft<Value>, offset: number): void {
  if (offset < 32) draft.low = (draft.low & ~(1 << offset)) >>> 0;
  else draft.high = (draft.high & ~(1 << (offset - 32))) >>> 0;
  delete draft.slots[offset];
}
export function sealCellBlock<Value>(draft: CellBlockDraft<Value>, base?: Immutable<CellBlock<Value>>): Immutable<CellBlock<Value>> | null {
  if (!draft.low && !draft.high) return null;
  const values: Immutable<Value>[] = [];
  for (let offset = 0; offset < 64; offset++) if (hasBlockOffset(draft, offset)) values.push(draft.slots[offset]);
  if (base && base.low === draft.low && base.high === draft.high && values.every((value, index) => Object.is(value, base.values[index]))) return base;
  return ownData({low: draft.low, high: draft.high, values}) as Immutable<CellBlock<Value>>;
}

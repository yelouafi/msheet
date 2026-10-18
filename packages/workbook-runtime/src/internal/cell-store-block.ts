import {ownData, type Immutable} from "./owned-data";
import type {CellBlock} from "./cell-store-root";
import type {CellBlockCodec, CellBlockPayload, CellPayloadDraft} from "./cell-store-codec";
import {dataHasOnlyFields, readDataField, type CellFieldReader} from "./cell-field";
import type {GraphFieldProjection} from "./packed-graph";

export interface CellBlockDraft<Value> {low: number; high: number; slots: Immutable<Value>[]; base?: Immutable<CellBlock<Value>>; payload?: CellPayloadDraft<Value>}
const payloads = new WeakMap<object, CellBlockPayload<unknown>>();
export function hasBlockOffset(block: Pick<CellBlock<unknown>, "low" | "high">, offset: number): boolean {
  return !!((offset < 32 ? block.low : block.high) & (1 << (offset % 32)));
}
function population(mask: number): number {
  mask -= (mask >>> 1) & 0x55555555;
  mask = (mask & 0x33333333) + ((mask >>> 2) & 0x33333333);
  return (((mask + (mask >>> 4)) & 0x0f0f0f0f) * 0x01010101) >>> 24;
}
function blockSlot(block: Pick<CellBlock<unknown>, "low" | "high">, offset: number): number {
  const bit = offset % 32, preceding = bit === 0 ? 0 : 0xffffffff >>> (32 - bit);
  return (offset < 32 ? 0 : population(block.low)) + population((offset < 32 ? block.low : block.high) & preceding);
}
/** Synchronous private access; consumers cannot mutate sealed payloads. */
export function consumeBlockPayload<Value, Result>(block: Immutable<CellBlock<Value>>, offset: number,
  consume: (payload: CellBlockPayload<Value>, slot: number) => Result): Result | undefined {
  const payload = payloads.get(block) as CellBlockPayload<Value> | undefined;
  return payload ? consume(payload, blockSlot(block, offset)) : undefined;
}
export function blockValue<Value>(block: Immutable<CellBlock<Value>>, offset: number, remember = true): Immutable<Value> {
  const index = blockSlot(block, offset);
  const payload = payloads.get(block);
  return payload ? (!remember && payload.readUnobserved ? payload.readUnobserved(index) : payload.read(index)) as Immutable<Value>
    : block.values ? block.values[index] : block.single as Immutable<Value>;
}
export function blockFieldReader<Value>(block: Immutable<CellBlock<Value>>, offset: number): CellFieldReader {
  const payload = payloads.get(block);
  const index = blockSlot(block, offset);
  let expanded = false, value: Immutable<Value>;
  const read = () => {if (!expanded) {value = blockValue(block, offset); expanded = true;} return value;};
  return Object.assign((path: readonly string[]) => payload?.field ? payload.field(index, path) : readDataField(read(), path),
    {hasOnly: (path: readonly string[], allowed: readonly string[], exact?: boolean) => payload?.hasOnlyFields ? payload.hasOnlyFields(index, path, allowed, exact) : dataHasOnlyFields(read(), path, allowed, exact)});
}
export function projectCellBlock<Value, Next>(block: Immutable<CellBlock<Value>>, fields: GraphFieldProjection): Immutable<CellBlock<Next>> | undefined {
  const payload = payloads.get(block)?.projectFields?.<Next>(fields);
  if (!payload) return undefined;
  const projected = ownData({low: block.low, high: block.high});
  payloads.set(projected, payload as CellBlockPayload<unknown>);
  return projected;
}
export function blockSize<Value>(block: Immutable<CellBlock<Value>>): number {return population(block.low) + population(block.high);}
export function* blockValues<Value>(block: Immutable<CellBlock<Value>>): Generator<Immutable<Value>> {
  for (let offset = 0; offset < 64; offset++) if (hasBlockOffset(block, offset)) yield blockValue(block, offset);
}
export function draftCellBlock<Value>(block?: Immutable<CellBlock<Value>>, codec?: CellBlockCodec<Value>, packed = false): CellBlockDraft<Value> {
  const draft: CellBlockDraft<Value> = {low: block?.low ?? 0, high: block?.high ?? 0, slots: [], ...(block ? {base: block} : {})};
  if (packed && codec?.createDraft) draft.payload = codec.createDraft();
  if (block && draft.payload) for (let offset = 0; offset < 64; offset++)
    if (hasBlockOffset(block, offset)) {
      const value = blockValue(block, offset);
      if (block.values || Object.hasOwn(block, "single")) codec?.observe?.(value);
      draft.payload.write(offset, value);
    }
  return draft;
}
export function writeBlockOffset<Value>(draft: CellBlockDraft<Value>, offset: number, value: Immutable<Value>): void {
  markBlockOffset(draft, offset);
  if (draft.payload) draft.payload.write(offset, value); else draft.slots[offset] = value;
}
/** Compiler-owned drafts capture logical programs without manufacturing a
 * stored-program token for every occupied slot. */
export function markBlockOffset(draft: Pick<CellBlockDraft<unknown>, "low" | "high">, offset: number): void {
  if (offset < 32) draft.low = (draft.low | (1 << offset)) >>> 0;
  else draft.high = (draft.high | (1 << (offset - 32))) >>> 0;
}
export function deleteBlockOffset<Value>(draft: CellBlockDraft<Value>, offset: number): void {
  if (offset < 32) draft.low = (draft.low & ~(1 << offset)) >>> 0;
  else draft.high = (draft.high & ~(1 << (offset - 32))) >>> 0;
  delete draft.slots[offset];
  draft.payload?.delete(offset);
}
export function sealCellBlock<Value>(draft: CellBlockDraft<Value>, base?: Immutable<CellBlock<Value>>,
  codec?: CellBlockCodec<Value>, reusePackedUnchanged = false): Immutable<CellBlock<Value>> | null {
  if (!draft.low && !draft.high) return null;
  if (draft.payload) {
    const offsets: number[] = [];
    for (let offset = 0; offset < 64; offset++) if (hasBlockOffset(draft, offset)) offsets.push(offset);
    const payload = draft.payload.finish(offsets);
    if (payload.references) return referenceBlock(draft.low, draft.high, payload.references);
    const block = ownData({low: draft.low, high: draft.high});
    payloads.set(block, payload as CellBlockPayload<unknown>);
    return block;
  }
  const source = base && payloads.get(base) as CellBlockPayload<Value> | undefined;
  if (reusePackedUnchanged && base && source?.packedGraph && codec?.extractPackedSlot && codec.createDraft
    && population(draft.low) + population(draft.high) >= 8) {
    const offsets: number[] = [];
    let reusable = true;
    for (let offset = 0; offset < 64; offset++) if (hasBlockOffset(draft, offset)) {
      offsets.push(offset);
      if (!Object.hasOwn(draft.slots, offset) && !hasBlockOffset(base, offset)) reusable = false;
    }
    if (reusable) {
      // An equal replacement retains the exact published root and identities.
      if (base.low === draft.low && base.high === draft.high) {
        let unchanged = true;
        for (const key of Object.keys(draft.slots)) {
          const offset = Number(key);
          if (!codec.equals(draft.slots[offset], blockValue(base, offset))) {unchanged = false; break;}
        }
        if (unchanged) return base;
      }
      const replacement = codec.createDraft();
      if (replacement.writeCaptured) {
        for (const offset of offsets) {
          if (Object.hasOwn(draft.slots, offset)) replacement.write(offset, draft.slots[offset]);
          else replacement.writeCaptured(offset, codec.extractPackedSlot(source.packedGraph, blockSlot(base, offset)));
        }
        const payload = replacement.finish(offsets);
        if (payload.references) return referenceBlock(draft.low, draft.high, payload.references);
        const block = ownData({low: draft.low, high: draft.high});
        payloads.set(block, payload as CellBlockPayload<unknown>);
        return block;
      }
    }
  }
  const values: Immutable<Value>[] = [];
  for (let offset = 0; offset < 64; offset++) if (hasBlockOffset(draft, offset)) {
    if (Object.hasOwn(draft.slots, offset)) values.push(draft.slots[offset]);
    else {
      const original = draft.base!;
      const value = blockValue(original, offset);
      if (original.values || Object.hasOwn(original, "single")) codec?.observe?.(value);
      values.push(value);
    }
  }
  if (base && base.low === draft.low && base.high === draft.high) {
    let index = 0, unchanged = true;
    for (const previous of blockValues(base)) {
      if (!(codec ? codec.equals(values[index++], previous) : Object.is(values[index++], previous))) {unchanged = false; break;}
    }
    if (unchanged) return base;
  }
  if (codec) {
    const payload = codec.pack(values);
    if (payload.references) return referenceBlock(draft.low, draft.high, payload.references);
    const block = ownData({low: draft.low, high: draft.high});
    payloads.set(block, payload as CellBlockPayload<unknown>);
    return block;
  }
  return referenceBlock(draft.low, draft.high, values);
}


function referenceBlock<Value>(low: number, high: number, values: readonly Immutable<Value>[]): Immutable<CellBlock<Value>> {
  return ownData(values.length === 1 ? {low, high, single: values[0]} : {low, high, values}) as Immutable<CellBlock<Value>>;
}

/** Adopt only a runtime-validated, privately owned payload. */
export function adoptCellBlock<Value>(low: number, high: number, payload: CellBlockPayload<Value>): Immutable<CellBlock<Value>> {
  const block = ownData({low, high});
  payloads.set(block, payload as CellBlockPayload<unknown>);
  return block;
}

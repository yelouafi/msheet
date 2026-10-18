import {PackedCellCodec} from "../../../src/internal/packed-cell-codec";
import {PackedGraphCodec, type GraphCapture} from "../../../src/internal/packed-graph";
import {ownData, type Immutable} from "../../../src/internal/owned-data";
import type {CellBlockPayload, CellPayloadDraft} from "../../../src/internal/cell-store-codec";

// Replaced by build.mjs. This module is imported only by benchmark bundles.
const representation = "__REPRESENTATION__";
const diagnostic = "__DIAGNOSTIC__" === "true";
export const benchmarkRepresentation = representation as "packed" | "reference";
export const benchmarkDiagnostic = diagnostic;
type ProjectionDraft<Value> = CellPayloadDraft<Value> & {
  read(offset: number): Immutable<Value>;
  capture(offset: number): GraphCapture<Value> | undefined;
};

function count(name: string, amount = 1): void {
  if (diagnostic) (globalThis as any).__calculatedRepresentationProbe?.count(name, amount);
}

class ProbePackedCodec<Value> extends PackedCellCodec<Value> {
  readonly benchmarkKind = "packed";
  override pack(values: readonly Immutable<Value>[]): CellBlockPayload<Value> {
    const payload = super.pack(values);
    count(payload.packedGraph ? "packedPackSlots" : "packedReferenceSlots", values.length);
    return payload;
  }
  override createDraft(): CellPayloadDraft<Value> {
    const draft = super.createDraft();
    return {...draft, finish: offsets => {
      const payload = draft.finish(offsets);
      count("packedDraftFinishes");
      count(payload.packedGraph ? "packedDraftSlots" : "packedDraftReferenceSlots", offsets.length);
      return payload;
    }};
  }
  override createProjectionDraft(): ProjectionDraft<Value> {
    const draft = super.createProjectionDraft();
    return {...draft,
      writeCaptured: (offset, capture) => {count("packedCapturedWrites"); draft.writeCaptured(offset, capture);},
      finish: offsets => {
        const payload = draft.finish(offsets);
        count("packedProjectionFinishes");
        count(payload.packedGraph ? "packedProjectionSlots" : "packedProjectionReferenceSlots", offsets.length);
        return payload;
      }};
  }
}

class ReferenceCalculatedCodec<Value> extends PackedCellCodec<Value> {
  readonly benchmarkKind = "reference";
  readonly benchmarkReference = true;
  readonly #captures = new PackedGraphCodec<Value>(false);

  override pack(values: readonly Immutable<Value>[]): CellBlockPayload<Value> {
    const references = ownData(values) as readonly Immutable<Value>[];
    count("referencePackSlots", references.length);
    return {references, read: index => references[index]};
  }

  override createDraft(): CellPayloadDraft<Value> {
    const slots: Immutable<Value>[] = [];
    return {
      write: (offset, value) => {slots[offset] = value;},
      writeCaptured: (offset, capture) => {slots[offset] = this.#captures.readCaptured(capture); count("referenceCapturedWrites");},
      delete: offset => {delete slots[offset];},
      finish: offsets => {
        count("referenceDraftFinishes");
        const payload = this.pack(offsets.map(offset => slots[offset]));
        slots.length = 0;
        return payload;
      },
    };
  }

  override createProjectionDraft(): ProjectionDraft<Value> {
    type Slot = {value?: Immutable<Value>; capture?: GraphCapture<Value>};
    const slots: (Slot | undefined)[] = [], graphs = this.#captures;
    const value = (offset: number): Immutable<Value> => {
      const slot = slots[offset];
      if (!slot) throw Error("Missing calculated projection slot.");
      if (slot.value === undefined) slot.value = graphs.readCaptured(slot.capture!);
      return slot.value;
    };
    return {
      write: (offset, next) => {slots[offset] = {value: next};},
      writeCaptured: (offset, capture) => {slots[offset] = {capture}; count("referenceCapturedWrites");},
      capture: offset => {
        const slot = slots[offset];
        if (!slot) return undefined;
        return slot.capture ??= graphs.capture(value(offset));
      },
      read: value,
      delete: offset => {delete slots[offset];},
      finish: offsets => {
        count("referenceProjectionFinishes");
        const payload = this.pack(offsets.map(value));
        slots.length = 0;
        return payload;
      },
    };
  }
}

export function createCalculatedCellCodec<Value>(): PackedCellCodec<Value> {
  count("calculatedCodecFactories");
  return representation === "reference" ? new ReferenceCalculatedCodec<Value>()
    : diagnostic ? new ProbePackedCodec<Value>() : new PackedCellCodec<Value>();
}

/** The reference payload changes storage, not exact no-op/history equality. */
export function assertComparatorParity(): void {
  const packed = new PackedCellCodec<unknown>(), reference = new ReferenceCalculatedCodec<unknown>();
  const shared = {n: 1};
  const pairs: readonly [unknown, unknown, boolean][] = [
    [{a: 1, b: 2}, {b: 2, a: 1}, false],
    [{a: shared, b: shared}, {a: {n: 1}, b: {n: 1}}, false],
    [{a: 1, b: 2}, {a: 1, b: 2}, true],
  ];
  for (const [before, after, expected] of pairs) {
    const left = ownData(before), right = ownData(after);
    if (packed.equals(left, right) !== expected || reference.equals(left, right) !== expected)
      throw Error("Calculated codec equality parity failed.");
  }
}

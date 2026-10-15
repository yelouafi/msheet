import type {CalculationDependencies} from "../model/calculation-dependencies";
import type {CellBlockCodec, CellBlockPayload, CellPayloadDraft} from "./cell-store-codec";
import {captureDependencies, readDependencies, type TraceToken} from "./dependency-trace";
import {equalData} from "./equal-data";
import type {Immutable} from "./owned-data";

/** Dedicated reference-preserving codec: graph packing must never expand an
 * opaque trace token into a copy of its visible marker. Logical cell reads keep
 * the existing dependency contract and observed identity. */
export class DependencyCellCodec implements CellBlockCodec<CalculationDependencies> {
  equals(left: Immutable<CalculationDependencies>, right: Immutable<CalculationDependencies>): boolean {return equalData(left, right);}
  pack(values: readonly Immutable<CalculationDependencies>[]): CellBlockPayload<CalculationDependencies> {
    return payload(values.map(value => captureDependencies(value)));
  }
  createDraft(): CellPayloadDraft<CalculationDependencies> {
    const slots: TraceToken[] = [];
    return {write: (offset, value) => {slots[offset] = captureDependencies(value);}, delete: offset => {delete slots[offset];},
      finish: offsets => {const tokens = offsets.map(offset => slots[offset]); slots.length = 0; return payload(tokens);}};
  }
}
function payload(tokens: readonly TraceToken[]): CellBlockPayload<CalculationDependencies> {
  return {read: index => readDependencies(tokens[index]), readUnobserved: index => readDependencies(tokens[index], false)};
}

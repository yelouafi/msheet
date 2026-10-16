import type {CalculationDependencies} from "../model/calculation-dependencies";
import type {CellBlockCodec, CellBlockPayload, CellPayloadDraft} from "./cell-store-codec";
import {captureDependencies, readDependencies, type TraceToken} from "./dependency-trace";
import {equalData} from "./equal-data";
import type {Immutable} from "./owned-data";
import {consumeStoredCellPayload, readStoredCell, type CellStore} from "./cell-store";

const payloadTokens = new WeakMap<CellBlockPayload<CalculationDependencies>, readonly TraceToken[]>();
export function dependencyPayloadTrace(payload: CellBlockPayload<CalculationDependencies>, slot: number): TraceToken | undefined {
  return payloadTokens.get(payload)?.[slot];
}
export function readDependencyTrace(cells: CellStore<CalculationDependencies>, row: number, col: number): TraceToken | undefined {
  const token = consumeStoredCellPayload(cells, row, col, dependencyPayloadTrace);
  if (token) return token;
  const value = readStoredCell(cells, row, col);
  return value.present ? captureDependencies(value.value) : undefined;
}
export interface DependencyPayloadDraft extends CellPayloadDraft<CalculationDependencies> {
  writeTrace(offset: number, token: TraceToken): void;
  trace(offset: number): TraceToken;
}

/** Dedicated reference-preserving codec: graph packing must never expand an
 * opaque trace token into a copy of its visible marker. Logical cell reads keep
 * the existing dependency contract and observed identity. */
export class DependencyCellCodec implements CellBlockCodec<CalculationDependencies> {
  equals(left: Immutable<CalculationDependencies>, right: Immutable<CalculationDependencies>): boolean {return equalData(left, right);}
  pack(values: readonly Immutable<CalculationDependencies>[]): CellBlockPayload<CalculationDependencies> {
    return payload(values.map(value => captureDependencies(value)));
  }
  createDraft(): DependencyPayloadDraft {
    const slots: TraceToken[] = [];
    return {write: (offset, value) => {slots[offset] = captureDependencies(value);}, delete: offset => {delete slots[offset];},
      writeTrace: (offset, token) => {slots[offset] = token;}, trace: offset => slots[offset],
      finish: offsets => {const tokens = offsets.map(offset => slots[offset]); slots.length = 0; return payload(tokens);}};
  }
}
function payload(tokens: readonly TraceToken[]): CellBlockPayload<CalculationDependencies> {
  const result = {read: (index: number) => readDependencies(tokens[index]), readUnobserved: (index: number) => readDependencies(tokens[index], false)};
  payloadTokens.set(result, tokens);
  return result;
}

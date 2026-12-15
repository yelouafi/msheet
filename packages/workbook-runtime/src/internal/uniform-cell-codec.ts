import type {CellBlockCodec, CellBlockPayload} from "./cell-store-codec";
import {ownData, type Immutable} from "./owned-data";

/** Share one owned reference within a uniform block. Equality and every
 * nonuniform slot retain the ordinary store's Object.is identity contract. */
export class UniformCellCodec<Value> implements CellBlockCodec<Value> {
  equals(left: Immutable<Value>, right: Immutable<Value>): boolean {return Object.is(left, right);}
  pack(values: readonly Immutable<Value>[]): CellBlockPayload<Value> {
    const first = values[0];
    if (values.length > 1 && values.every(value => Object.is(value, first))) return {read: () => first};
    const references = ownData(values) as readonly Immutable<Value>[];
    return {references, read: index => references[index]};
  }
}

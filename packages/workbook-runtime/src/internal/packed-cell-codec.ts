import {ownData, type Immutable} from "./owned-data";
import type {CellBlockCodec, CellBlockPayload, CellPayloadDraft} from "./cell-store-codec";
import {PackedGraphCodec, type GraphCapture, type PackedGraph} from "./packed-graph";

/** Block-local channels capture logical data without retaining the expanded
 * source graphs. Only immutable reads cross the storage boundary. */
export class PackedCellCodec<Value> implements CellBlockCodec<Value> {
  readonly #graphs = new PackedGraphCodec<Value>();
  equals(left: Immutable<Value>, right: Immutable<Value>): boolean {return this.#graphs.equals(left, right);}
  observe(value: Immutable<Value>): void {this.#graphs.observe(value);}
  #payload(pack: PackedGraph<Value>): CellBlockPayload<Value> {
    const graphs = this.#graphs;
    return {read: index => graphs.read(pack, index)};
  }
  #references(values: readonly Immutable<Value>[]): CellBlockPayload<Value> {
    const references = ownData(values) as readonly Immutable<Value>[];
    return {references, read: index => references[index]};
  }
  pack(values: readonly Immutable<Value>[]): CellBlockPayload<Value> {
    return values.length < 8 ? this.#references(values) : this.#payload(this.#graphs.pack(values));
  }
  createDraft(): CellPayloadDraft<Value> {
    const references: Immutable<Value>[] = [], graphs = this.#graphs;
    let captures: (GraphCapture<Value> | undefined)[] | undefined, count = 0;
    return {
      write: (offset, value) => {
        if (captures) {if (!Object.hasOwn(captures, offset)) count++; captures[offset] = graphs.capture(value);}
        else {
          if (!Object.hasOwn(references, offset)) count++;
          references[offset] = value;
          if (count === 8) {
            captures = [];
            for (let index = 0; index < references.length; index++)
              if (Object.hasOwn(references, index)) captures[index] = graphs.capture(references[index]);
            references.length = 0;
          }
        }
      },
      delete: offset => {
        const slots = captures ?? references;
        if (Object.hasOwn(slots, offset)) {delete slots[offset]; count--;}
      },
      finish: offsets => {
        if (!captures) {
          const values = offsets.map(offset => references[offset]); references.length = 0;
          return this.#references(values);
        }
        const pack = graphs.packCaptured(offsets.map(offset => captures![offset]!));
        captures.length = 0;
        return offsets.length < 8
          ? this.#references(offsets.map((_, index) => graphs.read(pack, index, false)))
          : this.#payload(pack);
      },
    };
  }
}

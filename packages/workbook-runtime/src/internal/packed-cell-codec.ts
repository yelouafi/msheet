import {ownData, type Immutable} from "./owned-data";
import type {CellBlockCodec, CellBlockPayload, CellPayloadDraft} from "./cell-store-codec";
import {PackedGraphCodec, type GraphCapture, type PackedGraph} from "./packed-graph";

/** Block-local channels capture logical data without retaining the expanded
 * source graphs. Only immutable reads cross the storage boundary. */
export class PackedCellCodec<Value> implements CellBlockCodec<Value> {
  readonly #graphs = new PackedGraphCodec<Value>();
  equals(left: Immutable<Value>, right: Immutable<Value>): boolean {return this.#graphs.equals(left, right);}
  observe(value: Immutable<Value>): void {this.#graphs.observe(value);}
  extractPackedSlot(pack: PackedGraph<Value>, index: number): GraphCapture<Value> {return this.#graphs.extract(pack, index);}
  adopt(pack: PackedGraph<Value>): CellBlockPayload<Value> {return this.#payload(pack);}
  #payload(pack: PackedGraph<Value>): CellBlockPayload<Value> {
    const graphs = this.#graphs;
    return packedPayload(graphs, pack);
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
    const captureReferences = () => {
      if (captures) return;
      captures = [];
      for (let index = 0; index < references.length; index++)
        if (Object.hasOwn(references, index)) captures[index] = graphs.capture(references[index]);
      references.length = 0;
    };
    return {
      writeCaptured: (offset, capture) => {
        captureReferences();
        if (!Object.hasOwn(captures!, offset)) count++;
        captures![offset] = capture;
      },
      write: (offset, value) => {
        if (captures) {if (!Object.hasOwn(captures, offset)) count++; captures[offset] = graphs.capture(value);}
        else {
          if (!Object.hasOwn(references, offset)) count++;
          references[offset] = value;
          if (count === 8) captureReferences();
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
  /** Readable drafts belong only to private calculated projections. Expanded
   * reads are retained by the projection's bounded cache, never by each block. */
  createProjectionDraft(): CellPayloadDraft<Value> & {read(offset: number): Immutable<Value>; capture(offset: number): GraphCapture<Value> | undefined} {
    const captures: (GraphCapture<Value> | undefined)[] = [], graphs = this.#graphs;
    return {
      write: (offset, value) => {captures[offset] = graphs.capture(value);},
      writeCaptured: (offset, capture) => {captures[offset] = capture;},
      capture: offset => captures[offset],
      read: offset => {
        const capture = captures[offset];
        if (!capture) throw Error("Missing calculated draft slot.");
        return graphs.readCaptured(capture);
      },
      delete: offset => {delete captures[offset];},
      finish: offsets => {
        const pack = graphs.packCaptured(offsets.map(offset => captures[offset]!));
        captures.length = 0;
        return offsets.length < 8
          ? this.#references(offsets.map((_, index) => graphs.read(pack, index, false)))
          : this.#payload(pack);
      },
    };
  }
}

// Keep source captures and packs out of the projected payload's closure.
function packedPayload<Value>(graphs: PackedGraphCodec<Value>, pack: PackedGraph<Value>): CellBlockPayload<Value> {
  return {packedGraph: pack, read: index => graphs.read(pack, index), readUnobserved: index => graphs.read(pack, index, false), field: (index, path) => graphs.field(pack, index, path),
    hasOnlyFields: (index, path, allowed, exact) => graphs.hasOnlyFields(pack, index, path, allowed, exact),
    projectFields: <Next>(fields: import("./packed-graph").GraphFieldProjection) => {
      const captures = Array.from({length: pack.count}, (_, slot) => graphs.project<Next>(pack, slot, fields));
      return packedPayload(graphs as unknown as PackedGraphCodec<Next>, graphs.packCaptured(captures as GraphCapture<Value>[]) as unknown as PackedGraph<Next>);
    },
  };
}

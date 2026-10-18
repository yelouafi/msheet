import type {Immutable} from "./owned-data";
import type {ScalarField} from "./cell-field";
import type {GraphCapture, GraphFieldProjection} from "./packed-graph";

/** Private packed payloads expose logical reads, never their buffers. */
export interface CellBlockPayload<Value> {
  /** Private synchronous projection only; callers must detach every channel. */
  readonly packedGraph?: import("./packed-graph").PackedGraph<Value>;
  readonly references?: readonly Immutable<Value>[];
  read(index: number): Immutable<Value>;
  readUnobserved?(index: number): Immutable<Value>;
  field?(index: number, path: readonly string[]): ScalarField;
  hasOnlyFields?(index: number, path: readonly string[], allowed: readonly string[], exact?: boolean): boolean;
  projectFields?<Next>(fields: GraphFieldProjection): CellBlockPayload<Next>;
}
export interface CellPayloadDraft<Value> {
  write(offset: number, value: Immutable<Value>): void;
  /** Already validated private field captures; no logical source graph exists. */
  writeCaptured?(offset: number, capture: GraphCapture<Value>): void;
  delete(offset: number): void;
  finish(offsets: readonly number[]): CellBlockPayload<Value>;
}
/** Opt-in semantics; ordinary stores continue to compare owned references. */
export interface CellBlockCodec<Value> {
  pack(values: readonly Immutable<Value>[]): CellBlockPayload<Value>;
  equals(left: Immutable<Value>, right: Immutable<Value>): boolean;
  observe?(value: Immutable<Value>): void;
  createDraft?(): CellPayloadDraft<Value>;
  /** Copy one packed slot's encoded parameters into a private replacement. */
  extractPackedSlot?(pack: import("./packed-graph").PackedGraph<Value>, index: number): GraphCapture<Value>;
}

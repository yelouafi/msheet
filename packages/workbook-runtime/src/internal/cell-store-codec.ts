import type {Immutable} from "./owned-data";

/** Private packed payloads expose logical reads, never their buffers. */
export interface CellBlockPayload<Value> {
  readonly references?: readonly Immutable<Value>[];
  read(index: number): Immutable<Value>;
}
export interface CellPayloadDraft<Value> {
  write(offset: number, value: Immutable<Value>): void;
  delete(offset: number): void;
  finish(offsets: readonly number[]): CellBlockPayload<Value>;
}
/** Opt-in semantics; ordinary stores continue to compare owned references. */
export interface CellBlockCodec<Value> {
  pack(values: readonly Immutable<Value>[]): CellBlockPayload<Value>;
  equals(left: Immutable<Value>, right: Immutable<Value>): boolean;
  observe?(value: Immutable<Value>): void;
  createDraft?(): CellPayloadDraft<Value>;
}

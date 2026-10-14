import {ownData, type Immutable} from "./owned-data";
import {PackedGraphCodec, type GraphCapture, type PackedGraph} from "./packed-graph";
import type {CellBlockCodec, CellBlockPayload} from "./cell-store-codec";
import {createStoredProgramRoot, storedProgramPacket, transferStoredProgramPacket, type StoredFormulaProgram} from "./stored-program-root";
import type {FormulaProgram} from "../model/formula-program";
export type {StoredFormulaProgram} from "./stored-program-root";

type ProgramPacket =
  | {readonly kind: "capture"; readonly capture: GraphCapture<FormulaProgram>; readonly codec: PackedGraphCodec<FormulaProgram>}
  | {readonly kind: "block"; readonly block: ProgramBlock; readonly slot: number};
interface ProgramBlock {
  readonly graph: PackedGraph<FormulaProgram>;
  readonly codec: PackedGraphCodec<FormulaProgram>;
  readonly kinds: StoredFormulaProgram["kind"] | readonly StoredFormulaProgram["kind"][];
  readonly handles: (WeakRef<StoredFormulaProgram> | undefined)[];
}
function packet(root: StoredFormulaProgram): ProgramPacket {return storedProgramPacket(root) as ProgramPacket;}
// The read capability captures the sealed block, without pack's staging scope.
function blockPayload(block: ProgramBlock): CellBlockPayload<StoredFormulaProgram> {
  return {read: slot => {
    const existing = block.handles[slot]?.deref(); if (existing) return existing;
    const kind = typeof block.kinds === "string" ? block.kinds : block.kinds[slot];
    const root = createStoredProgramRoot(kind, {kind: "block", block, slot} satisfies ProgramPacket);
    block.handles[slot] = new WeakRef(root); return root;
  }};
}

/** Capture ASTs once during compilation; editors retain compact handles only. */
export class StoredProgramCodec implements CellBlockCodec<StoredFormulaProgram> {
  readonly #graphs = new PackedGraphCodec<FormulaProgram>(false);
  capture(program: FormulaProgram): StoredFormulaProgram {
    return createStoredProgramRoot(program.kind, {kind: "capture", capture: this.#graphs.capture(ownData(program)), codec: this.#graphs} satisfies ProgramPacket);
  }
  close(): void {this.#graphs.close();}
  equals(left: Immutable<StoredFormulaProgram>, right: Immutable<StoredFormulaProgram>): boolean {return Object.is(left, right);}
  pack(values: readonly Immutable<StoredFormulaProgram>[]): CellBlockPayload<StoredFormulaProgram> {
    const states = values.map(packet);
    const captures = states.map(state => state.kind === "capture" ? state.capture : state.block.codec.extract(state.block.graph, state.slot));
    const kinds = values.every(value => value.kind === values[0].kind) ? values[0].kind : values.map(value => value.kind);
    const block: ProgramBlock = {graph: this.#graphs.packCaptured(captures), codec: this.#graphs, kinds, handles: []};
    // Never rebind a published block-backed handle: old versions must not gain
    // links to subsequently built blocks. Draft handles transfer only once.
    for (let slot = 0; slot < values.length; slot++) {
      if (states[slot].kind === "capture" && storedProgramPacket(values[slot]) === states[slot]) transferStoredProgramPacket(values[slot], states[slot], {kind: "block", block, slot} satisfies ProgramPacket);
      block.handles[slot] = new WeakRef(values[slot]);
    }
    return blockPayload(block);
  }
}

/** Exact logical materialization; no expanded AST weak index is maintained. */
export function materializeStoredProgram(root: StoredFormulaProgram): Immutable<FormulaProgram> {
  const state = packet(root);
  return state.kind === "block" ? state.block.codec.read(state.block.graph, state.slot, false)
    : state.codec.read(state.codec.packCaptured([state.capture]), 0, false);
}

type ProgramReferences = Pick<Extract<FormulaProgram, {kind: "compiled"}>, "kind" | "references" | "names" | "structuredReferences">
  | {readonly kind: "invalid"};
const referenceFields = ["kind", "references", "names", "structuredReferences"];
const invalidReferences = ownData({kind: "invalid" as const});
/** Ordering needs exact parsed references, without expanding or caching ASTs. */
export function readStoredProgramReferences(root: StoredFormulaProgram): Immutable<ProgramReferences> {
  if (root.kind === "invalid") return invalidReferences;
  const state = packet(root);
  return (state.kind === "block" ? state.block.codec.selectFields(state.block.graph, state.slot, referenceFields)
    : state.codec.selectFields(state.codec.packCaptured([state.capture]), 0, referenceFields)) as Immutable<ProgramReferences>;
}

/** One preparation's bounded expanded cache, disposed by its generator finally. */
export function createProgramMaterializer() {
  const programs = new Map<StoredFormulaProgram, Immutable<FormulaProgram>>();
  return {
    read(root: StoredFormulaProgram): Immutable<FormulaProgram> {
      const previous = programs.get(root);
      if (previous) {programs.delete(root); programs.set(root, previous); return previous;}
      const program = materializeStoredProgram(root);
      if (programs.size === 128) programs.delete(programs.keys().next().value!);
      programs.set(root, program); return program;
    },
    clear(): void {programs.clear();},
  };
}

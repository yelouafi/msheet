import {ownData, type Immutable} from "./owned-data";
import {PackedGraphCodec, packedGraphParameters, type GraphCapture, type PackedGraph} from "./packed-graph";
import {canExecuteScalarPlan, programField, scalarProgramTemplate, type ProgramTemplate} from "./scalar-program-template";
import type {EvalContext} from "@msheet/formula/eval-context";
import type {FormulaFunctionRegistryReadView} from "@msheet/formula/function-registry";
import type {CellBlockCodec, CellBlockPayload, CellPayloadDraft} from "./cell-store-codec";
import {deleteBlockOffset, hasBlockOffset, markBlockOffset} from "./cell-store-block";
import {consumeStoredCellPayload, planFinishCellBlocks, type CellBlockDrafts, type CellStore} from "./cell-store";
import {assertIndex} from "./numeric-tree";
import {createStoredProgramRoot, storedProgramPacket, transferStoredProgramPacket, type StoredFormulaProgram} from "./stored-program-root";
import type {FormulaReference} from "../model/formula-program";
import type {FormulaReferenceCursor} from "../features/formula-order";
import type {FormulaProgram} from "../model/formula-program";
export type {StoredFormulaProgram} from "./stored-program-root";
export interface CapturedFormulaProgram {readonly kind: FormulaProgram["kind"]; readonly capture: GraphCapture<FormulaProgram>}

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
const programPayloads = new WeakMap<CellBlockPayload<StoredFormulaProgram>, ProgramBlock>();
// The read capability captures the sealed block, without pack's staging scope.
function blockPayload(block: ProgramBlock): CellBlockPayload<StoredFormulaProgram> {
  const payload: CellBlockPayload<StoredFormulaProgram> = {readUnobserved: slot => {
    const kind = typeof block.kinds === "string" ? block.kinds : block.kinds[slot];
    return createStoredProgramRoot(kind, {kind: "block", block, slot} satisfies ProgramPacket);
  }, read: slot => {
    const existing = block.handles[slot]?.deref(); if (existing) return existing;
    const kind = typeof block.kinds === "string" ? block.kinds : block.kinds[slot];
    const root = createStoredProgramRoot(kind, {kind: "block", block, slot} satisfies ProgramPacket);
    block.handles[slot] = new WeakRef(root); return root;
  }};
  programPayloads.set(payload, block); return payload;
}

/** Capture ASTs once during compilation; editors retain compact handles only. */
export class StoredProgramCodec implements CellBlockCodec<StoredFormulaProgram> {
  readonly #graphs = new PackedGraphCodec<FormulaProgram>(false);
  /** Only initial compilation owns this logical-program capture path. Ordinary
   * editors retain their existing stored-token identity/transfer contract. */
  createInitialBuilder(): InitialProgramBuilder {return new InitialProgramBuilder(this, this.#graphs);}
  capture(program: FormulaProgram): StoredFormulaProgram {
    return createStoredProgramRoot(program.kind, {kind: "capture", capture: this.#graphs.capture(ownData(program)), codec: this.#graphs} satisfies ProgramPacket);
  }
  capturePrepared(program: CapturedFormulaProgram): StoredFormulaProgram {
    return createStoredProgramRoot(program.kind, {kind: "capture", capture: program.capture, codec: this.#graphs} satisfies ProgramPacket);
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

interface InitialProgramDraft extends CellPayloadDraft<StoredFormulaProgram> {
  capture(offset: number, program: FormulaProgram): void;
  capturePrepared(offset: number, program: CapturedFormulaProgram): void;
}

function initialProgramDraft(graphs: PackedGraphCodec<FormulaProgram>): InitialProgramDraft {
  const captures: (GraphCapture<FormulaProgram> | undefined)[] = [], kinds: StoredFormulaProgram["kind"][] = [];
  return {
    capture(offset, program) {captures[offset] = graphs.capture(ownData(program)); kinds[offset] = program.kind;},
    capturePrepared(offset, program) {captures[offset] = program.capture; kinds[offset] = program.kind;},
    write(offset, root) {
      const state = packet(root);
      captures[offset] = state.kind === "capture" ? state.capture : state.block.codec.extract(state.block.graph, state.slot);
      kinds[offset] = root.kind;
    },
    delete(offset) {delete captures[offset]; delete kinds[offset];},
    finish(offsets) {
      const selectedKinds = offsets.map(offset => kinds[offset]);
      const block: ProgramBlock = {graph: graphs.packCaptured(offsets.map(offset => captures[offset]!)), codec: graphs,
        kinds: selectedKinds.every(kind => kind === selectedKinds[0]) ? selectedKinds[0] : selectedKinds, handles: []};
      captures.length = 0; kinds.length = 0;
      return blockPayload(block);
    },
  };
}

/** Captures each initial program directly into its block. No per-cell program
 * roots, WeakRefs, presence records or pending effect map are constructed. */
export class InitialProgramBuilder {
  readonly #drafts: CellBlockDrafts<StoredFormulaProgram> = new Map();
  #closed = false;
  constructor(readonly codec: StoredProgramCodec, readonly graphs: PackedGraphCodec<FormulaProgram>) {}
  set(row: number, col: number, program: FormulaProgram): void {
    const draft = this.#draft(row, col), offset = row % 64;
    (draft.payload as InitialProgramDraft).capture(offset, program);
    markBlockOffset(draft, offset);
  }
  setCaptured(row: number, col: number, program: CapturedFormulaProgram): void {
    const draft = this.#draft(row, col), offset = row % 64;
    (draft.payload as InitialProgramDraft).capturePrepared(offset, program);
    markBlockOffset(draft, offset);
  }
  #draft(row: number, col: number) {
    if (this.#closed) throw Error("Initial program builder is closed.");
    assertIndex(row); assertIndex(col);
    let bands = this.#drafts.get(col);
    if (!bands) {bands = new Map(); this.#drafts.set(col, bands);}
    const band = Math.floor(row / 64);
    let draft = bands.get(band);
    if (!draft) {draft = {low: 0, high: 0, slots: [], payload: initialProgramDraft(this.graphs)}; bands.set(band, draft);}
    return draft;
  }
  delete(row: number, col: number): void {
    if (this.#closed) throw Error("Initial program builder is closed.");
    assertIndex(row); assertIndex(col);
    const draft = this.#drafts.get(col)?.get(Math.floor(row / 64));
    if (draft) deleteBlockOffset(draft, row % 64);
  }
  discard(): void {this.#closed = true; this.#drafts.clear();}
  planFinish(): Generator<void, CellStore<StoredFormulaProgram>> {
    if (this.#closed) throw Error("Initial program builder is closed.");
    this.#closed = true;
    const drafts = this.#drafts, codec = this.codec;
    const plan = (function* () {
      let work = 0;
      try {
        for (const bands of drafts.values()) for (const draft of bands.values())
          for (let offset = 0; offset < 64; offset++) if (hasBlockOffset(draft, offset) && ++work % 128 === 0) yield;
        return yield* planFinishCellBlocks<StoredFormulaProgram>(null, drafts, codec);
      } finally {drafts.clear();}
    })();
    const close = plan.return.bind(plan), fail = plan.throw.bind(plan);
    plan.return = value => {drafts.clear(); return close(value);};
    plan.throw = error => {drafts.clear(); return fail(error);};
    return plan;
  }
}

/** Exact logical materialization; no expanded AST weak index is maintained. */
export function materializeStoredProgram(root: StoredFormulaProgram): Immutable<FormulaProgram> {
  const state = packet(root);
  return state.kind === "block" ? state.block.codec.read(state.block.graph, state.slot, false)
    : state.codec.read(state.codec.packCaptured([state.capture]), 0, false);
}

/** Undefined means unsupported syntax, never a cached calculation result. */
export function evaluateStoredScalarProgram(root: StoredFormulaProgram, context: EvalContext, registry = context.functionRegistry) {
  if (root.kind !== "compiled") return undefined;
  const state = packet(root);
  if (state.kind === "capture") {
    const plan = scalarProgramTemplate(state.capture.template);
    return plan && canExecuteScalarPlan(plan, registry) ? plan.execute({...state.capture, numberStart: 0, textStart: 0}, context) : undefined;
  }
  return evaluateScalarBlock(state.block, state.slot, context, registry);
}
function evaluateScalarBlock(block: ProgramBlock, slot: number, context: EvalContext, registry: FormulaFunctionRegistryReadView | undefined) {
  const graph = block.graph;
  const template = Array.isArray(graph.templates) ? graph.templates[slot] : graph.templates as ProgramTemplate;
  const plan = scalarProgramTemplate(template);
  return plan && canExecuteScalarPlan(plan, registry) ? plan.execute(packedGraphParameters(graph, slot), context) : undefined;
}

/** Initial evaluation stays in the program owner; no owned token or WeakRef. */
export function evaluateStoredScalarAt(cells: CellStore<StoredFormulaProgram>, row: number, col: number, context: EvalContext, registry = context.functionRegistry) {
  return consumeStoredCellPayload(cells, row, col, (payload, slot) => {
    const block = programPayloads.get(payload);
    return block && evaluateScalarBlock(block, slot, context, registry);
  });
}

type ReferenceField = NonNullable<ReturnType<typeof programField>>;
const referenceKeys = ["sheet", "top", "bottom", "left", "right"] as const;
const referencePlans = new WeakMap<ProgramTemplate, readonly (readonly ReferenceField[])[] | null>();
/** Indexable fields, with one reusable scalar view. Complex programs retain
 * complete eager expansion before the ordering algorithm charges direct edges. */
export function readStoredDirectReferencesAt(cells: CellStore<StoredFormulaProgram>, row: number, col: number): FormulaReferenceCursor | undefined {
  return consumeStoredCellPayload(cells, row, col, (payload, slot) => {
    const block = programPayloads.get(payload);
    if (!block) return undefined;
    const graph = block.graph, template = Array.isArray(graph.templates) ? graph.templates[slot] : graph.templates as ProgramTemplate;
    let plans = referencePlans.get(template);
    if (plans === undefined) {
      const length = (name: string) => {
        const field = programField(template, [name]);
        return field?.[0] === 4 ? template.nodes[field[1]].length : 0;
      };
      plans = length("names") || length("structuredReferences") ? null : Array.from({length: length("references")}, (_, index) =>
        referenceKeys.map(key => programField(template, ["references", String(index), key])!));
      referencePlans.set(template, plans);
    }
    if (!plans) return undefined;
    const {numbers, numberStart} = packedGraphParameters(graph, slot);
    const reference = {} as {-readonly [Key in keyof FormulaReference]: FormulaReference[Key]};
    return {length: plans.length, at: index => {
      const plan = plans[index];
      if (!plan) return undefined;
      for (let key = 0; key < referenceKeys.length; key++) {
        const field = plan[key];
        // Sheet names are fixed template strings; only coordinates are channels.
        (reference as Record<string, unknown>)[referenceKeys[key]] = field[0] === 1 ? field[1] : field[0] === 2 ? numbers[numberStart + field[1]] : undefined;
      }
      return reference;
    }};
  });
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

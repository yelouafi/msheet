import { ownData, type Immutable } from "./owned-data";
import type { CommandRejection } from "../command-rejection";
export type { CommandRejection } from "../command-rejection";
import {
  VersionStore, type Commit, type ReversibleChange, type Version,
} from "./version-store";

export type CommandOutcome<State, Feedback = unknown, Effects = unknown> = {readonly feedback?: Immutable<Feedback>} & (
  | { readonly status: "committed"; readonly commit: Commit<State, Effects> }
  | { readonly status: "unchanged"; readonly version: Version<State> }
  | CommandRejection);

export type Preparation<State, Feedback = unknown, Effects = unknown> = {readonly feedback?: Feedback; readonly effects?: Effects} & (
  | { readonly status: "prepared"; readonly state: State | Immutable<State> }
  | { readonly status: "unchanged" }
  | CommandRejection);

/**
 * Package-private semantic dispatcher. The prepare function is the workbook
 * command dispatcher, not a feature context or a caller extension point.
 * Features receive narrower capabilities from that dispatcher.
 *
 * Input is owned at submission, not execution. Each queued command prepares
 * against the latest committed version. Background computations will submit
 * separate version-checked result commands rather than hold this queue open.
 */
export class CommandCoordinator<State, Command, Feedback = unknown, Effects = unknown> {
  readonly #store: VersionStore<State, Effects>;
  readonly #prepare: (base: Version<State>, command: Immutable<Command>) => Preparation<State, Feedback, Effects>;
  #tail: Promise<void> = Promise.resolve();

  constructor(
    state: State | Immutable<State>,
    prepare: (base: Version<State>, command: Immutable<Command>) => Preparation<State, Feedback, Effects>,
    onListenerError: (error: unknown) => void,
  ) {
    this.#store = new VersionStore(state, onListenerError);
    this.#prepare = prepare;
  }

  read(): Version<State> { return this.#store.read(); }

  subscribe(listener: (commit: Commit<State, Effects>) => void): () => void {
    return this.#store.subscribe(listener);
  }

  execute(command: Command): Promise<CommandOutcome<State, Feedback, Effects>> {
    let captured: Immutable<Command>;
    try { captured = ownData(command); }
    catch (error) { return Promise.reject(error); }
    return this.#enqueue(() => {
      const base = this.#store.read();
      const result = this.#prepare(base, captured);
      const feedback = result.feedback === undefined ? {} : {feedback: ownData<Feedback>(result.feedback)};
      if (result.status === "rejected") return Object.freeze({status: result.status, code: result.code, message: result.message, ...feedback});
      if (result.status === "unchanged") return { status: "unchanged", version: base, ...feedback };
      const plan = this.#store.prepare(base, result.state, result.effects);
      const publication = this.#store.publish(plan);
      if (!publication.ok) throw new Error(`Unexpected publication conflict: ${publication.reason}`);
      return { status: "committed", commit: publication.commit, ...feedback };
    });
  }

  restore(change: ReversibleChange, direction: "undo" | "redo"): Promise<CommandOutcome<State, Feedback, Effects>> {
    return this.#enqueue(() => {
      const result = this.#store.restore(change, direction);
      return result.ok
        ? { status: "committed", commit: result.commit }
        : { status: "rejected", code: result.reason, message: "History does not apply to the current workbook version." };
    });
  }

  #enqueue(operation: () => CommandOutcome<State, Feedback, Effects>): Promise<CommandOutcome<State, Feedback, Effects>> {
    const result = this.#tail.then(operation);
    // Install the queue tail before any subscriber can submit another command.
    // An unexpected preparation exception rejects its own command only.
    this.#tail = result.then(() => undefined, () => undefined);
    return result;
  }
}

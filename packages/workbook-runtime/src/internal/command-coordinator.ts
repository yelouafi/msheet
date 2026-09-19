import { ownData, type Immutable } from "./owned-data";
import {ownCommandRejection, type CommandRejection} from "../command-rejection";
export type { CommandRejection } from "../command-rejection";
import {
  VersionStore, type PreparedRestoration, type Commit, type ReversibleChange, type Version, type CommandIdentity,
} from "./version-store";

export type CommandOutcome<State, Feedback = unknown, Effects = unknown> = {readonly feedback?: Immutable<Feedback>} & (
  | { readonly status: "committed"; readonly commit: Commit<State, Effects> }
  | { readonly status: "unchanged"; readonly version: Version<State> }
  | CommandRejection);

export type Preparation<State, Feedback = unknown, Effects = unknown> = {readonly restoration?: PreparedRestoration; readonly feedback?: Feedback; readonly effects?: Effects} & (
  | { readonly status: "prepared"; readonly state: State | Immutable<State> }
  | { readonly status: "unchanged" }
  | CommandRejection);

/** Private orchestration only. Neither the task nor its cancellation callback
 * is document data or part of the public workbook command surface. */
export interface BackgroundPreparation<State, Feedback = unknown, Effects = unknown> {
  readonly status: "pending";
  /** Host maintenance remains cancellable but is not a pending user command. */
  readonly maintenance?: true;
  readonly result: Promise<Preparation<State, Feedback, Effects>>;
  cancel(): void;
  /** Trusted dispatcher continuation. It must validate command owners and
   * prepare anew; the coordinator never rebases or publishes an old state. */
  reprepare?(base: Version<State>): Preparation<State, Feedback, Effects> | BackgroundPreparation<State, Feedback, Effects>;
  /** Trusted invalidation predicate. Restart obsolete work without awaiting its
   * host result; the continuation must still validate and prepare the new base. */
  restartOnPublication?(base: Version<State>, effects?: Immutable<Effects>): boolean;
}

interface PendingPreparation<State, Feedback, Effects> {
  readonly maintenance?: true;
  readonly base: Version<State>;
  readonly identity?: CommandIdentity;
  readonly cancel: () => void;
  readonly resolve: (result: CommandOutcome<State, Feedback, Effects>) => void;
  readonly reject: (error: unknown) => void;
  readonly delivery: BackgroundDelivery<Preparation<State, Feedback, Effects>>;
  readonly reprepare?: BackgroundPreparation<State, Feedback, Effects>["reprepare"];
  readonly restartOnPublication?: BackgroundPreparation<State, Feedback, Effects>["restartOnPublication"];
}

interface BackgroundDelivery<Result> {
  accept?: (result: Result) => void;
  reject?: (error: unknown) => void;
}

interface SubmissionCancellation {cancel?: () => boolean}
// A retained settled ticket must not retain the coordinator through its cancel
// callback. Settlement clears this relay; the public closure owns only the relay.
function submissionCancelHandle(relay: SubmissionCancellation): () => boolean {
  return () => relay.cancel?.() ?? false;
}

// Keep promise callbacks outside the coordinator's lexical scope. Clearing this
// relay releases the workbook/base even if a canceled host promise never settles.
function observeBackgroundResult<Result>(promise: Promise<Result>, delivery: BackgroundDelivery<Result>): void {
  void Promise.resolve(promise).then(result => {
    const accept = delivery.accept, reject = delivery.reject;
    delivery.accept = undefined; delivery.reject = undefined;
    try {accept?.(result);} catch (error) {reject?.(error);}
  }, error => {
    const reject = delivery.reject;
    delivery.accept = undefined; delivery.reject = undefined;
    reject?.(error);
  });
}

/**
 * Package-private semantic dispatcher. The prepare function is the workbook
 * command dispatcher, not a feature context or a caller extension point.
 * Features receive narrower capabilities from that dispatcher.
 *
 * Input is owned at submission, not execution. Each queued command prepares
 * against the latest committed version. Background completion returns through
 * this queue with its exact base version; the computation never holds the queue.
 */
export class CommandCoordinator<State, Command, Feedback = unknown, Effects = unknown> {
  readonly #store: VersionStore<State, Effects>;
  readonly #prepare: (base: Version<State>, command: Immutable<Command>) => Preparation<State, Feedback, Effects> | BackgroundPreparation<State, Feedback, Effects>;
  readonly #pending = new Set<PendingPreparation<State, Feedback, Effects>>();
  readonly #submissions = new Map<CommandIdentity, (outcome: CommandRejection) => void>();
  readonly #pendingListeners = new Set<(count: number) => void>();
  readonly #onHostError: (error: unknown) => void;
  #tail: Promise<void> = Promise.resolve();
  #disposed = false;

  constructor(
    state: State | Immutable<State>,
    prepare: (base: Version<State>, command: Immutable<Command>) => Preparation<State, Feedback, Effects> | BackgroundPreparation<State, Feedback, Effects>,
    onListenerError: (error: unknown) => void,
  ) {
    this.#store = new VersionStore(state, onListenerError);
    this.#prepare = prepare;
    this.#onHostError = onListenerError;
  }

  read(): Version<State> { return this.#store.read(); }
  composeHistory(steps: Parameters<VersionStore<State, Effects>["composeHistory"]>[0]): ReversibleChange | null {
    if (this.#disposed) throw new Error("Workbook runtime is disposed.");
    const result = this.#store.composeHistory(steps);
    return result.ok ? result.history : null;
  }

  prepareRestoration(base: Version<State>, change: ReversibleChange, direction: "undo" | "redo") {
    return this.#store.prepareRestoration(base, change, direction);
  }
  pendingCommandCount(): number { return [...this.#pending].filter(pending => !pending.maintenance).length; }
  subscribePendingCommands(listener: (count: number) => void): () => void {
    if (this.#disposed) throw new Error("Workbook runtime is disposed.");
    this.#pendingListeners.add(listener);
    return () => {this.#pendingListeners.delete(listener);};
  }
  cancelPendingCommands(): boolean {
    const pending = this.#pending.size > 0;
    this.#cancelBackground(Object.freeze({status: "rejected", code: "canceled", message: "Pending workbook command canceled."}));
    return pending;
  }

  subscribe(listener: (commit: Commit<State, Effects>) => void): () => void {
    if (this.#disposed) throw new Error("Workbook runtime is disposed.");
    return this.#store.subscribe(listener);
  }

  /** End publication authority immediately. Retained versions remain readable. */
  dispose(): void {
    if (this.#disposed) return;
    this.#disposed = true;
    this.#store.clearSubscribers();
    this.#pendingListeners.clear();
    this.#cancelBackground(disposedOutcome());
    for (const resolve of this.#submissions.values()) resolve(disposedOutcome());
  }

  submit(command: Command) {
    const identity = Object.freeze({}) as CommandIdentity;
    const cancellation: SubmissionCancellation = {cancel: () => this.#cancelSubmission(identity)};
    const result = this.#execute(command, identity, cancellation);
    return Object.freeze({identity, result, cancel: submissionCancelHandle(cancellation)});
  }

  #cancelSubmission(identity: CommandIdentity): boolean {
    const resolve = this.#submissions.get(identity);
    if (!resolve) return false;
    const outcome = canceledOutcome();
    // Revoke publication before invoking a potentially reentrant host callback.
    this.#submissions.delete(identity);
    const pending = [...this.#pending].find(item => item.identity === identity);
    if (pending) {this.#cancelOne(pending, outcome); this.#notifyPending();}
    else resolve(outcome);
    return true;
  }

  execute(command: Command): Promise<CommandOutcome<State, Feedback, Effects>> {
    return this.#execute(command);
  }

  #execute(command: Command, identity?: CommandIdentity, cancellation?: SubmissionCancellation): Promise<CommandOutcome<State, Feedback, Effects>> {
    if (this.#disposed) {
      if (cancellation) cancellation.cancel = undefined;
      return Promise.resolve(disposedOutcome());
    }
    let captured: Immutable<Command>;
    try { captured = ownData(command); }
    catch (error) {
      if (cancellation) cancellation.cancel = undefined;
      return Promise.reject(error);
    }
    return new Promise((resolvePromise, rejectPromise) => {
      const resolve = (outcome: CommandOutcome<State, Feedback, Effects>) => {
        if (cancellation) cancellation.cancel = undefined;
        if (identity) this.#submissions.delete(identity);
        resolvePromise(outcome);
      };
      const reject = (error: unknown) => {
        if (cancellation) cancellation.cancel = undefined;
        if (identity) this.#submissions.delete(identity);
        rejectPromise(error);
      };
      if (identity) this.#submissions.set(identity, resolve);
      void this.#enqueue(() => {
        if (identity && !this.#submissions.has(identity)) return;
        if (this.#disposed) {resolve(disposedOutcome()); return;}
        const base = this.#store.read();
        const result = this.#prepare(base, captured);
        if (result.status === "pending") this.#startBackground(base, result, resolve, reject, identity);
        else resolve(this.#complete(base, result, identity));
      }).catch(reject);
    });
  }

  restore(change: ReversibleChange, direction: "undo" | "redo"): Promise<CommandOutcome<State, Feedback, Effects>> {
    return this.#enqueue(() => {
      if (this.#disposed) return disposedOutcome();
      const result = this.#store.restore(change, direction);
      if (result.ok) this.#cancelBackground();
      return result.ok
        ? { status: "committed", commit: result.commit }
        : { status: "rejected", code: result.reason, message: "History does not apply to the current workbook version." };
    });
  }

  #complete(base: Version<State>, result: Preparation<State, Feedback, Effects>, identity?: CommandIdentity): CommandOutcome<State, Feedback, Effects> {
    if (identity) {
      if (!this.#submissions.has(identity)) return canceledOutcome();
      // Publication is synchronous. Once it begins, a subscriber cannot turn a
      // committed command into a canceled outcome by canceling its ticket.
      this.#submissions.delete(identity);
    }
    if (this.#disposed) return disposedOutcome();
    if (this.#store.read() !== base) return Object.freeze({status: "rejected", code: "stale",
      message: "Background preparation does not apply to the current workbook version."});
    const feedback = result.feedback === undefined ? {} : {feedback: ownData<Feedback>(result.feedback)};
    if (result.status === "rejected") return Object.freeze({...ownCommandRejection(result), ...feedback});
    if (result.status === "unchanged") return {status: "unchanged", version: base, ...feedback};
    if (result.status !== "prepared") throw new TypeError("Invalid command preparation result.");
    const publication = result.restoration ? this.#store.publishRestoration(result.restoration, result.state)
      : this.#store.publish(this.#store.prepare(base, result.state, result.effects, identity));
    if (!publication.ok) throw new Error(`Unexpected publication conflict: ${publication.reason}`);
    if (result.restoration) this.#cancelBackground();
    else this.#restartInvalidated(publication.commit.effects);
    return {status: "committed", commit: publication.commit, ...feedback};
  }

  #startBackground(base: Version<State>, task: BackgroundPreparation<State, Feedback, Effects>,
    resolve: PendingPreparation<State, Feedback, Effects>["resolve"], reject: PendingPreparation<State, Feedback, Effects>["reject"], identity?: CommandIdentity): void {
    const cancel = task.cancel, result = task.result, reprepare = task.reprepare, restart = task.restartOnPublication;
    if (typeof cancel !== "function") throw new TypeError("Background preparation requires cancellation.");
    const delivery: BackgroundDelivery<Preparation<State, Feedback, Effects>> = {};
    const pending: PendingPreparation<State, Feedback, Effects> = {base, identity, maintenance: task.maintenance, cancel: () => cancel.call(task), resolve, reject, delivery,
      reprepare: reprepare ? latest => reprepare.call(task, latest) : undefined,
      restartOnPublication: restart && reprepare ? (latest, effects) => restart.call(task, latest, effects) : undefined};
    this.#pending.add(pending);
    delivery.accept = preparation => {
      if (!this.#pending.has(pending)) return;
      // Discard stale work before traversing host-returned data. Recheck in the
      // queue as another command may publish between capture and completion.
      // Completion only reads this graph. Preserve the generic preparation
      // contract after ownership; TypeScript cannot express deep-readonly
      // idempotence for arbitrary State/Feedback/Effects parameters.
      const captured = this.#store.read() === base ? ownData(preparation) as Preparation<State, Feedback, Effects>
        : {status: "unchanged" as const};
      this.#queueCompletion(pending, () => {
        const latest = this.#store.read();
        if (latest !== base && pending.reprepare) {
          const next = pending.reprepare(latest);
          if (next.status === "pending") {
            this.#startBackground(latest, next, pending.resolve, pending.reject, pending.identity);
            return undefined;
          }
          return this.#complete(latest, next, pending.identity);
        }
        return this.#complete(base, captured, pending.identity);
      });
    };
    delivery.reject = error => this.#queueCompletion(pending, () => {throw error;});
    observeBackgroundResult(result, delivery);
    // A host execution policy may dispose the runtime while starting work.
    if (this.#disposed) this.#cancelBackground(disposedOutcome());
    else if (identity && !this.#submissions.has(identity)) this.#cancelOne(pending, canceledOutcome());
    else this.#notifyPending();
  }

  #queueCompletion(pending: PendingPreparation<State, Feedback, Effects>, complete: () => CommandOutcome<State, Feedback, Effects> | undefined): void {
    if (!this.#pending.has(pending)) return;
    void this.#enqueue(() => {
      if (!this.#pending.delete(pending)) return;
      try {const outcome = complete(); if (outcome !== undefined) pending.resolve(outcome);}
      catch (error) {pending.reject(error);}
      finally {this.#notifyPending();}
    }).catch(pending.reject);
  }

  #restartInvalidated(effects?: Immutable<Effects>): void {
    const latest = this.#store.read();
    for (const pending of [...this.#pending]) {
      if (!pending.restartOnPublication || latest === pending.base) continue;
      let invalidated: boolean;
      let invalidationFailure: {error: unknown} | undefined;
      try {invalidated = pending.restartOnPublication(latest, effects);}
      catch (error) {invalidationFailure = {error}; invalidated = true;}
      if (!invalidated) continue;
      this.#queueCompletion(pending, () => {
        // Revoke old delivery before calling a potentially reentrant host.
        pending.delivery.accept = undefined; pending.delivery.reject = undefined;
        try {pending.cancel();}
        catch (error) {try {this.#onHostError(error);} catch { /* Restart remains authoritative. */ }}
        if (this.#disposed) return disposedOutcome();
        if (pending.identity && !this.#submissions.has(pending.identity)) return canceledOutcome();
        if (invalidationFailure) throw invalidationFailure.error;
        const base = this.#store.read(), next = pending.reprepare!(base);
        if (next.status === "pending") {
          this.#startBackground(base, next, pending.resolve, pending.reject, pending.identity);
          return undefined;
        }
        return this.#complete(base, next, pending.identity);
      });
    }
  }

  #cancelBackground(outcome: CommandRejection = Object.freeze({status: "rejected", code: "canceled", message: "History restoration canceled background preparation."})): void {
    const changed = this.#pending.size > 0;
    for (const pending of this.#pending) {
      this.#cancelOne(pending, outcome);
    }
    if (changed) this.#notifyPending();
  }

  #cancelOne(pending: PendingPreparation<State, Feedback, Effects>, outcome: CommandRejection): void {
    this.#pending.delete(pending);
    pending.delivery.accept = undefined; pending.delivery.reject = undefined;
    pending.resolve(outcome);
    try {pending.cancel();}
    catch (error) {try {this.#onHostError(error);} catch { /* Cancellation remains final. */ }}
  }

  #notifyPending(): void {
    for (const listener of [...this.#pendingListeners]) {
      // Cancellation by an earlier observer can change the live count.
      if (!this.#pendingListeners.has(listener)) continue;
      try {listener(this.pendingCommandCount());}
      catch (error) {try {this.#onHostError(error);} catch { /* Observers cannot prevent settlement. */ }}
    }
  }

  #enqueue<Result>(operation: () => Result): Promise<Result> {
    const result = this.#tail.then(operation);
    // Install the queue tail before any subscriber can submit another command.
    // An unexpected preparation exception rejects its own command only.
    this.#tail = result.then(() => undefined, () => undefined);
    return result;
  }
}

function disposedOutcome(): CommandRejection {
  return Object.freeze({status: "rejected", code: "disposed", message: "Workbook runtime is disposed."});
}

function canceledOutcome(): CommandRejection {
  return Object.freeze({status: "rejected", code: "canceled", message: "Workbook command canceled."});
}

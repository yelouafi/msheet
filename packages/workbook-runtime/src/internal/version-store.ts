import { ownData, type Immutable } from "./owned-data";

declare const preparedBrand: unique symbol;
export interface PreparedVersion { readonly [preparedBrand]: true }
declare const commandBrand: unique symbol;
/** Correlation only: no publication or restoration authority. */
export interface CommandIdentity { readonly [commandBrand]: true }
declare const historyBrand: unique symbol;
export interface ReversibleChange { readonly [historyBrand]: true }

export interface Version<State> {
  readonly revision: number;
  readonly state: Immutable<State>;
}

export type CommitOrigin = {readonly kind: "command"; readonly identity?: CommandIdentity}
  | {readonly kind: "restore"; readonly change: ReversibleChange; readonly direction: "undo" | "redo"};

export interface Commit<State, Effects = unknown> {
  readonly origin: CommitOrigin;
  readonly effects?: Immutable<Effects>;
  readonly before: Version<State>;
  readonly after: Version<State>;
  readonly history: ReversibleChange;
}

export type Publication<State, Effects = unknown> =
  | { readonly ok: true; readonly commit: Commit<State, Effects> }
  | { readonly ok: false; readonly reason: "foreign" | "stale" | "publishing" };

/**
 * Sole publication authority, used by the command coordinator only. Features
 * must never receive this store. State includes both authored and prepared
 * semantic data; installing it is one pointer swap with no semantic callbacks.
 */
export class VersionStore<State, Effects = unknown> {
  #current: Version<State>;
  #publishing = false;
  #plans = new WeakMap<PreparedVersion, { base: Version<State>; state: Immutable<State>; effects?: Immutable<Effects>; identity?: CommandIdentity }>();
  #history = new WeakMap<ReversibleChange, { before: Immutable<State>; after: Immutable<State> }>();
  #listeners = new Set<(commit: Commit<State, Effects>) => void>();
  readonly #onListenerError: (error: unknown) => void;

  constructor(initial: State | Immutable<State>, onListenerError: (error: unknown) => void) {
    this.#current = Object.freeze({ revision: 0, state: ownData(initial) as Immutable<State> });
    this.#onListenerError = onListenerError;
  }

  read(): Version<State> { return this.#current; }

  prepare(base: Version<State>, candidate: State | Immutable<State>, effects?: Effects, identity?: CommandIdentity): PreparedVersion {
    if (base !== this.#current) throw new Error("Preparation requires the current workbook version.");
    const state = ownData(candidate) as Immutable<State>;
    const handle = Object.freeze({}) as PreparedVersion;
    this.#plans.set(handle, { base, state, ...(identity ? {identity} : {}), ...(effects === undefined ? {} : {effects: ownData(effects)}) });
    return handle;
  }

  subscribe(listener: (commit: Commit<State, Effects>) => void): () => void {
    this.#listeners.add(listener);
    return () => { this.#listeners.delete(listener); };
  }

  clearSubscribers(): void { this.#listeners.clear(); }

  publish(handle: PreparedVersion): Publication<State, Effects> {
    if (this.#publishing) return { ok: false, reason: "publishing" };
    const plan = this.#plans.get(handle);
    if (!plan) return { ok: false, reason: "foreign" };
    if (plan.base !== this.#current) return { ok: false, reason: "stale" };
    this.#plans.delete(handle);
    return this.#install(plan.state, Object.freeze({kind: "command", ...(plan.identity ? {identity: plan.identity} : {})}), plan.effects);
  }

  restore(change: ReversibleChange, direction: "undo" | "redo"): Publication<State, Effects> {
    if (this.#publishing) return { ok: false, reason: "publishing" };
    const entry = this.#history.get(change);
    if (!entry) return { ok: false, reason: "foreign" };
    const expected = direction === "undo" ? entry.after : entry.before;
    if (this.#current.state !== expected) return { ok: false, reason: "stale" };
    return this.#install(direction === "undo" ? entry.before : entry.after, Object.freeze({kind: "restore", change, direction}));
  }

  #install(state: Immutable<State>, origin: CommitOrigin, effects?: Immutable<Effects>): Publication<State, Effects> {
    if (this.#current.revision === Number.MAX_SAFE_INTEGER) {
      throw new RangeError("Workbook revision exhausted.");
    }
    const before = this.#current;
    const after = Object.freeze({ revision: before.revision + 1, state });
    const history = Object.freeze({}) as ReversibleChange;
    this.#history.set(history, { before: before.state, after: state });
    const commit = Object.freeze({ before, after, history, origin, ...(effects === undefined ? {} : {effects}) });
    // Freeze the observer list before publication. Subscribe/unsubscribe during
    // a notification affects the next commit, not this commit's delivery.
    const listeners = [...this.#listeners];
    this.#publishing = true;
    this.#current = after;
    try {
      for (const listener of listeners) {
        try { listener(commit); }
        catch (error) {
          try { this.#onListenerError(error); }
          catch { /* Observer reporting cannot undo an installed commit. */ }
        }
      }
    } finally { this.#publishing = false; }
    return { ok: true, commit };
  }
}

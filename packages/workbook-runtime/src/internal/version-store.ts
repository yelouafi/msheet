import { ownData, type Immutable } from "./owned-data";

declare const preparedBrand: unique symbol;
export interface PreparedVersion { readonly [preparedBrand]: true }
declare const restorationBrand: unique symbol;
export interface PreparedRestoration { readonly [restorationBrand]: true }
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
  readonly historyRefresh?: ReversibleChange;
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
  #restorations = new WeakMap<PreparedRestoration, {base: Version<State>; change: ReversibleChange; direction: "undo" | "redo"; target: Immutable<State>}>();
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

  /** Retain an exact restoration target without publishing it. Only the
   * coordinator can later install a validated, host-refreshed target. */
  prepareRestoration(base: Version<State>, change: ReversibleChange, direction: "undo" | "redo"):
    {readonly ok: true; readonly handle: PreparedRestoration; readonly target: Immutable<State>}
    | {readonly ok: false; readonly reason: "foreign" | "stale"} {
    if (direction !== "undo" && direction !== "redo") throw new TypeError("Expected an undo or redo direction.");
    const entry = this.#history.get(change);
    if (!entry) return {ok: false, reason: "foreign"};
    if (base !== this.#current || base.state !== (direction === "undo" ? entry.after : entry.before)) return {ok: false, reason: "stale"};
    const target = direction === "undo" ? entry.before : entry.after;
    // Owned opaque identity survives preparation capture; it contains no data
    // or authority usable without this store's private registration.
    const handle = ownData({}) as PreparedRestoration;
    this.#restorations.set(handle, {base, change, direction, target});
    return {ok: true, handle, target};
  }

  publishRestoration(handle: PreparedRestoration, candidate: State | Immutable<State>): Publication<State, Effects> {
    if (this.#publishing) return {ok: false, reason: "publishing"};
    const plan = this.#restorations.get(handle);
    if (!plan) return {ok: false, reason: "foreign"};
    if (plan.base !== this.#current) return {ok: false, reason: "stale"};
    const state = ownData(candidate) as Immutable<State>;
    this.#restorations.delete(handle);
    return this.#install(state, Object.freeze({kind: "restore", change: plan.change, direction: plan.direction}), undefined,
      state === plan.target ? undefined : {state: plan.target});
  }

  /** Compose existing exact transitions without changing their capabilities or
   * publishing intermediate states. This is private coordinator infrastructure
   * for folding host-derived refreshes into adjacent session history. The new
   * capability retains endpoints only, not the input handles or intermediate
   * workbook states. Original capabilities keep their exact original meaning. */
  composeHistory(steps: readonly {readonly change: ReversibleChange; readonly direction: "undo" | "redo"}[]):
    {readonly ok: true; readonly history: ReversibleChange}
    | {readonly ok: false; readonly reason: "empty" | "foreign" | "disconnected"} {
    if (!steps.length) return {ok: false, reason: "empty"};
    let first: Immutable<State> | undefined, last: Immutable<State> | undefined;
    for (let index = 0; index < steps.length; index++) {
      const {change, direction} = steps[index];
      if (direction !== "undo" && direction !== "redo") throw new TypeError("Expected an undo or redo direction.");
      const entry = this.#history.get(change);
      if (!entry) return {ok: false, reason: "foreign"};
      const before = direction === "redo" ? entry.before : entry.after;
      const after = direction === "redo" ? entry.after : entry.before;
      if (index === 0) first = before;
      else if (last !== before) return {ok: false, reason: "disconnected"};
      last = after;
    }
    const history = Object.freeze({}) as ReversibleChange;
    this.#history.set(history, {before: first as Immutable<State>, after: last as Immutable<State>});
    return {ok: true, history};
  }

  #install(state: Immutable<State>, origin: CommitOrigin, effects?: Immutable<Effects>, refreshedFrom?: {state: Immutable<State>}): Publication<State, Effects> {
    if (this.#current.revision === Number.MAX_SAFE_INTEGER) {
      throw new RangeError("Workbook revision exhausted.");
    }
    const before = this.#current;
    const after = Object.freeze({ revision: before.revision + 1, state });
    const history = Object.freeze({}) as ReversibleChange;
    this.#history.set(history, { before: before.state, after: state });
    const historyRefresh = refreshedFrom ? Object.freeze({}) as ReversibleChange : undefined;
    if (historyRefresh) this.#history.set(historyRefresh, {before: refreshedFrom!.state, after: state});
    const commit = Object.freeze({ before, after, history, origin, ...(historyRefresh ? {historyRefresh} : {}), ...(effects === undefined ? {} : {effects}) });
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

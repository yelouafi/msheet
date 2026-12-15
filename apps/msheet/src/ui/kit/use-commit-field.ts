import {createContext, useCallback, useContext, useLayoutEffect, useRef, useState, type ChangeEvent, type FocusEvent,
  type KeyboardEvent, type RefObject} from "react";

/**
 * Draft mechanics for live panel fields (docs/ui-shell.md, "Apply semantics"). Each field keeps a text draft over a
 * published value: Enter and blur commit it, Escape reverts it, an invalid draft stays with an inline error and
 * dispatches nothing. Whether a commit changed anything is the session's decision; the field dispatches whenever its
 * draft differs textually from the published value. Nothing commits on unmount.
 */

/** One registered field, as its panel's scope sees it. */
export interface CommitFieldEntry {
  /** The field's focusable element, for keyboard handlers that ask whether it holds a draft. */
  element(): Element | null;
  isDirty(): boolean;
  /** Commits the draft if valid. Resolves true when the field is clean afterwards. */
  commit(): Promise<boolean>;
  revert(): void;
}

/** The dirty fields of one panel: the host flushes them before the panel switches or closes. */
export interface CommitFieldScope {
  register(entry: CommitFieldEntry): () => void;
  /** Fields call this after their draft state changed. */
  notify(): void;
  isDirty(): boolean;
  /** The registered field whose element is or contains `target`. */
  fieldFor(target: EventTarget | null): CommitFieldEntry | undefined;
  /** Commits every dirty field (in registration order). Resolves true when all are clean afterwards. */
  flush(): Promise<boolean>;
  revertAll(): void;
  /** Set by the host while a requested switch waits on a draft that could not commit. */
  blocked(): boolean;
  setBlocked(blocked: boolean): void;
  subscribe(listener: () => void): () => void;
}

/** `onDirtyChange` runs whenever the scope turns dirty or clean. */
export function createCommitFieldScope(onDirtyChange?: (dirty: boolean) => void): CommitFieldScope {
  const entries = new Set<CommitFieldEntry>(), listeners = new Set<() => void>();
  let dirty = false, blocked = false;
  const emit = () => {for (const listener of [...listeners]) listener();};
  const scope: CommitFieldScope = {
    register(entry) {
      entries.add(entry);
      return () => {entries.delete(entry); scope.notify();};
    },
    notify() {
      const next = [...entries].some(entry => entry.isDirty());
      if (next === dirty) return;
      dirty = next;
      if (!next) blocked = false;
      onDirtyChange?.(next);
      emit();
    },
    isDirty: () => [...entries].some(entry => entry.isDirty()),
    fieldFor(target) {
      if (!(target instanceof Node)) return undefined;
      return [...entries].find(entry => {const element = entry.element(); return !!element && (element === target || element.contains(target));});
    },
    async flush() {
      const results = await Promise.all([...entries].filter(entry => entry.isDirty()).map(entry => entry.commit()));
      return results.every(Boolean) && !scope.isDirty();
    },
    revertAll() {for (const entry of [...entries]) if (entry.isDirty()) entry.revert();},
    blocked: () => blocked,
    setBlocked(next) {if (blocked !== next) {blocked = next; emit();}},
    subscribe(listener) {listeners.add(listener); return () => {listeners.delete(listener);};},
  };
  return scope;
}

const CommitFieldScopeContext = createContext<CommitFieldScope | null>(null);
export const CommitFieldScopeProvider = CommitFieldScopeContext.Provider;
export function useCommitFieldScope(): CommitFieldScope | null {
  return useContext(CommitFieldScopeContext);
}

/**
 * Registers a draft holder that is not a commit field (for example a typed range) with the panel's scope; `version`
 * changes whenever its draft may have changed.
 */
export function useCommitFieldRegistration(entry: CommitFieldEntry, version: unknown): void {
  const scope = useCommitFieldScope(), latest = useRef(entry);
  latest.current = entry;
  useLayoutEffect(() => scope?.register({
    element: () => latest.current.element(), isDirty: () => latest.current.isDirty(),
    commit: () => latest.current.commit(), revert: () => latest.current.revert(),
  }), [scope]);
  useLayoutEffect(() => {scope?.notify();}, [scope, version]);
}

export type CommitParse<T> = (text: string) => {ok: true; value: T} | {ok: false; error: string};

export interface CommitFieldOptions<T> {
  /** The published value the field shows while it holds no draft. */
  value: T;
  format(value: T): string;
  parse: CommitParse<T>;
  /**
   * Dispatches the parsed value. A returned value or resolution (including `false`: unchanged, or the target is gone)
   * settles the draft; a throw or rejection keeps it and shows the failure inline.
   */
  commit(value: T): unknown;
  /** Inline message for a failure that carries no message of its own. */
  failureMessage: string;
  onError?(error: unknown): void;
}

export interface CommitField {
  text: string;
  dirty: boolean;
  error: string | undefined;
  commit(): Promise<boolean>;
  revert(): void;
  setText(text: string): void;
  inputProps: {
    ref: RefObject<HTMLInputElement | null>;
    value: string;
    "aria-invalid": true | undefined;
    onChange(event: ChangeEvent<HTMLInputElement>): void;
    onKeyDown(event: KeyboardEvent<HTMLInputElement>): void;
    onBlur(event: FocusEvent<HTMLInputElement>): void;
  };
}

/**
 * `settled`: the text last committed, shown only until the published value first moves off `base` (its value at
 * commit time); after that the field follows the published value (undo, redo, other edits).
 */
type Draft = {text: string | null; error?: string; settled?: {text: string; base: string}};
const isThenable = (value: unknown): value is PromiseLike<unknown> =>
  !!value && (typeof value === "object" || typeof value === "function") && typeof (value as PromiseLike<unknown>).then === "function";

export function useCommitField<T>(options: CommitFieldOptions<T>): CommitField {
  const scope = useCommitFieldScope();
  const [draft, setDraftState] = useState<Draft>({text: null});
  const current = useRef(draft), latest = useRef(options), alive = useRef(false), pending = useRef<Promise<boolean> | null>(null);
  const ref = useRef<HTMLInputElement | null>(null), generation = useRef(0);
  // The published text a commit in flight started from, and whether a publication moved off it before the commit
  // settled (the commit itself, then perhaps an undo back to it): the field then follows the published value.
  const inFlight = useRef<{base: string; moved: boolean} | null>(null);
  latest.current = options;
  const setDraft = useCallback((next: Draft) => {
    if (!alive.current) return;
    current.current = next; setDraftState(next); scope?.notify();
  }, [scope]);
  const failure = (error: unknown) => error instanceof Error && error.message ? error.message : latest.current.failureMessage;
  const commit = useCallback((): Promise<boolean> => {
    const text = current.current.text, {value, format, parse} = latest.current;
    if (text === null) return Promise.resolve(true);
    if (pending.current) return pending.current;
    const base = format(value);
    if (text === base) {setDraft({text: null}); return Promise.resolve(true);}
    const parsed = parse(text);
    if (!parsed.ok) {setDraft({text, error: parsed.error}); return Promise.resolve(false);}
    const started = generation.current;
    const fail = (error: unknown) => {
      // A draft reverted meanwhile stays reverted: the late failure belongs to text the user discarded.
      if (generation.current !== started) return current.current.text === null;
      if (alive.current) {setDraft({text: current.current.text ?? text, error: failure(error)}); latest.current.onError?.(error);}
      return false;
    };
    let result: unknown;
    try {result = latest.current.commit(parsed.value);} catch (error) {return Promise.resolve(fail(error));}
    // `false` published nothing (unchanged, or the target is gone): show the published value again.
    const settle = (outcome: unknown) => {
      const moved = flight.moved || format(latest.current.value) !== base;
      if (current.current.text === text) setDraft(outcome === false || moved ? {text: null} : {text: null, settled: {text, base}});
      return current.current.text === null;
    };
    const flight = {base, moved: false};
    if (!isThenable(result)) return Promise.resolve(settle(result));
    inFlight.current = flight;
    const run = Promise.resolve(result).then(settle, fail).finally(() => {
      if (pending.current === run) pending.current = null;
      if (inFlight.current === flight) inFlight.current = null;
    });
    pending.current = run;
    return run;
  }, [setDraft]);
  const revert = useCallback(() => {generation.current++; setDraft({text: null});}, [setDraft]);
  useLayoutEffect(() => {
    alive.current = true;
    const unregister = scope?.register({element: () => ref.current, isDirty: () => current.current.text !== null, commit, revert});
    return () => {alive.current = false; unregister?.();};
  }, [scope, commit, revert]);
  const published = options.format(options.value);
  if (inFlight.current && inFlight.current.base !== published) inFlight.current.moved = true;
  if (draft.settled && draft.settled.base !== published) {
    const next = {...draft, settled: undefined};
    current.current = next; setDraftState(next);
  }
  const text = draft.text ?? (draft.settled && draft.settled.base === published ? draft.settled.text : published);
  return {
    text, dirty: draft.text !== null, error: draft.error, commit, revert,
    setText: next => setDraft({text: next}),
    inputProps: {
      ref, value: text, "aria-invalid": draft.error ? true : undefined,
      onChange: event => setDraft({text: event.target.value}),
      onKeyDown: event => {
        if (event.key === "Enter" && !event.nativeEvent.isComposing) {event.preventDefault(); void commit();}
        else if (event.key === "Escape" && (current.current.text !== null || current.current.error)) {
          event.preventDefault(); event.stopPropagation(); revert();
        }
      },
      onBlur: () => {if (alive.current) void commit();},
    },
  };
}

/**
 * A continuous control (slider, color drag, held stepper): `change` previews locally, `release` commits once per
 * gesture, so one gesture is one history entry.
 */
export function useCommitOnRelease<T>({value, commit}: {value: T; commit(value: T): unknown}) {
  const [draft, setDraft] = useState<{value: T} | null>(null);
  const current = useRef(draft), latest = useRef(commit);
  latest.current = commit;
  const alive = useRef(false);
  useLayoutEffect(() => {alive.current = true; return () => {alive.current = false;};}, []);
  const set = (next: {value: T} | null) => {if (alive.current) {current.current = next; setDraft(next);}};
  // One dispatch per gesture: releases (pointer-up, blur, key-up) while its commit is in flight are ignored; a newer
  // gesture released meanwhile commits once that one settles.
  const inFlight = useRef<{value: T} | null>(null), queued = useRef(false);
  const release = () => {
    const held = current.current;
    if (!held) return;
    if (inFlight.current) {if (held !== inFlight.current) queued.current = true; return;}
    inFlight.current = held;
    const clear = () => {
      inFlight.current = null;
      if (current.current === held) set(null);
      else if (queued.current) {queued.current = false; release();}
    };
    let result: unknown;
    try {result = latest.current(held.value);} catch {clear(); return;}
    if (isThenable(result)) Promise.resolve(result).then(clear, clear); else clear();
  };
  return {value: draft ? draft.value : value, change: (next: T) => set({value: next}), release};
}

/**
 * `value` as it was when the field's draft began (the captured target and revision the user edited), or the current
 * `value` while the field is clean. A commit sent against it lets the editor's own rebase and stale guard decide whether
 * a publication in between invalidates the draft (docs/ui-shell.md, "Apply semantics").
 */
export function useDraftBase<T>(dirty: boolean, value: T): T {
  const base = useRef<{value: T} | null>(null);
  if (!dirty) base.current = null;
  else if (!base.current) base.current = {value};
  return base.current ? base.current.value : value;
}

/**
 * A draft tied to a captured owner (an object identity, or a panel's target and revision): it is dropped as soon as
 * the owner changes, so a draft never leaks onto another target. Returns the draft or `initial`.
 */
export function useOwnedDraft<O, T>(owner: O, initial: T): [value: T, setValue: (value: T) => void, reset: () => void, dirty: boolean] {
  const [draft, setDraft] = useState<{owner: O; value: T}>();
  const owned = draft !== undefined && Object.is(draft.owner, owner);
  // Dropped, not hidden: returning to the old owner later must not resurrect it.
  if (draft !== undefined && !owned) setDraft(undefined);
  return [owned ? draft.value : initial, value => setDraft({owner, value}), () => setDraft(undefined), owned];
}

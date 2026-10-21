import {useCallback, useEffect, useRef, useState} from "react";

export interface SessionSubmit<E> {
  /** True while a submission runs. */
  busy: boolean;
  /** The last failure, or a message the caller set from a rejected result. Cleared when a submission starts. */
  error: E | undefined;
  setError(error: E | undefined): void;
  /** Synchronous form of `busy`, for guards that run before a re-render (for example a close request). */
  isBusy(): boolean;
  /**
   * Runs `operation` unless one is already running. Resolves with its value, or with `undefined` when the call was
   * ignored (already busy), the operation threw (the error is set and `onError` notified), or the view unmounted
   * meanwhile (no state is touched after unmount).
   */
  run<T>(operation: () => T | Promise<T>): Promise<T | undefined>;
}

/** Busy, error and unmount-safe dispatch for a dialog's single commit (docs/ui-shell.md, "Behavior hooks"). */
export function useSessionSubmit<E = string>({toError = failure => String(failure) as E, onError}: {
  /** Maps a thrown failure to the shown error. Defaults to `String(failure)`. */
  toError?(failure: unknown): E;
  /** Host error reporting for a thrown failure; called only while mounted. */
  onError?(failure: unknown): void;
} = {}): SessionSubmit<E> {
  const [busy, setBusy] = useState(false), [error, setError] = useState<E>();
  const pending = useRef(false), mounted = useRef(true);
  const latest = useRef({toError, onError});
  latest.current = {toError, onError};
  useEffect(() => {mounted.current = true; return () => {mounted.current = false;};}, []);
  const run = useCallback(async <T,>(operation: () => T | Promise<T>): Promise<T | undefined> => {
    if (pending.current) return undefined;
    pending.current = true; setBusy(true); setError(undefined);
    try {
      const value = await operation();
      return mounted.current ? value : undefined;
    } catch (failure) {
      if (mounted.current) {setError(latest.current.toError(failure)); latest.current.onError?.(failure);}
      return undefined;
    } finally {
      pending.current = false;
      if (mounted.current) setBusy(false);
    }
  }, []);
  const isBusy = useCallback(() => pending.current, []);
  return {busy, error, setError, isBusy, run};
}

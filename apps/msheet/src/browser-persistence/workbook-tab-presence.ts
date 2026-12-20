/** The part of the Web Locks API (`navigator.locks`) the tab presence uses; tests pass a fake. */
export interface WorkbookTabLocks {
  request(name: string, options: {ifAvailable?: boolean; signal?: AbortSignal}, callback: (lock: unknown) => unknown): Promise<unknown>;
}

/** The lock a tab holds while it has a workbook open. */
export const workbookTabLockName = (id: string) => `msheet-workbook:${id}`;

export interface WorkbookTabPresence {
  /**
   * Announces that this tab has workbook `id` open: releases the previous workbook's lock (and any queued request for
   * it) and takes `id`'s lock. When another tab holds it, the request waits behind that tab and takes over when it
   * leaves. Holding the same id again changes nothing.
   */
  hold(id: string): void;
  /** Whether another tab holds the lock of the workbook this tab announced last (and this tab waits for it). */
  readonly shared: boolean;
  /** Releases the held lock and cancels a queued request. */
  dispose(): void;
}

/**
 * Which other tab has the same workbook open, through one Web Lock per open workbook. The browser releases a tab's
 * locks when the page goes away. `onChange` is called when `shared` changes after the lock manager answers (never
 * from `hold` or `dispose`). Without a lock manager the presence is off: `shared` stays false.
 *
 * A page put in the back/forward cache loses its locks (WebKit releases held locks and rejects waiting requests): a
 * rejected request marks the claim lost, and `pageshow` from that cache on `pageEvents` (the window) claims the
 * current workbook afresh, so a restored tab warns and waits when another tab took the workbook meanwhile.
 */
export function createWorkbookTabPresence(locks: WorkbookTabLocks | undefined, onChange: () => void, pageEvents?: EventTarget): WorkbookTabPresence {
  interface Claim {readonly id: string; state: "pending" | "held" | "shared" | "lost"; readonly abort: AbortController; readonly release: () => void}
  let current: Claim | undefined, disposed = false, reported = false;
  const shared = () => current?.state === "shared";
  // Publishes `shared` when it differs from what the last change said.
  const publish = () => {if (shared() !== reported) {reported = !reported; onChange();}};
  const release = () => {
    const claim = current; current = undefined;
    if (!claim) return;
    claim.abort.abort(); claim.release();
  };
  const claim = (id: string, lockManager: WorkbookTabLocks) => {
    release();
    let releaseHeld!: () => void;
    const held = new Promise<void>(resolve => {releaseHeld = resolve;});
    const claim: Claim = {id, state: "pending", abort: new AbortController(), release: releaseHeld};
    current = claim;
    // Granted: keep the lock until this claim is released (an outdated claim lets it go at once).
    const take = () => {
      if (current !== claim) return undefined;
      claim.state = "held"; publish();
      return held;
    };
    // A request of the current claim failed (not cancelled by this tab): the lock is gone until the page is restored.
    const lost = () => {
      if (current !== claim) return;
      claim.state = "lost"; publish();
    };
    const name = workbookTabLockName(id);
    lockManager.request(name, {ifAvailable: true}, lock => {
      if (lock) return take();
      if (current !== claim) return undefined;
      claim.state = "shared"; publish();
      // Wait behind the holder; releasing this claim aborts the wait.
      lockManager.request(name, {signal: claim.abort.signal}, take).catch(lost);
      return undefined;
    }).catch(lost);
  };
  const pageShow = (event: Event) => {
    if (!(event as PageTransitionEvent).persisted || !locks || !current) return;
    claim(current.id, locks);
  };
  if (locks) pageEvents?.addEventListener("pageshow", pageShow);
  return {
    hold(id) {
      if (!locks || disposed || current?.id === id) return;
      claim(id, locks);
      // The caller reads `shared` itself after a hold.
      reported = false;
    },
    get shared() {return shared();},
    dispose() {
      disposed = true; release(); reported = false;
      pageEvents?.removeEventListener("pageshow", pageShow);
    },
  };
}

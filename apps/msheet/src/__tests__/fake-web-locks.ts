import type {WorkbookTabLocks} from "../browser-persistence/workbook-tab-presence";

/**
 * An in-memory stand-in for one origin's `navigator.locks`, shared by several "tabs": exclusive locks granted in request
 * order, `ifAvailable` answered with null when the lock is taken, and a queued request removed (rejected with an
 * AbortError) when its signal aborts. A lock is held until its callback's promise settles; `close(tab)` releases what
 * a closed page held and drops its queued requests, as the browser does; `suspend(tab)` releases what it held and rejects
 * its queued requests, as WebKit does for a page entering the back/forward cache. Option combinations the API refuses
 * (`signal` or `steal` with `ifAvailable`, `signal` with `steal`) reject with a NotSupportedError.
 */
export class FakeWebLocks {
  private readonly held = new Map<string, {tab: number}>();
  private readonly pending: {name: string; tab: number; grant: () => void; reject: (error: unknown) => void}[] = [];
  private tabs = 0;
  /** Every request in order: the tab, the lock name and whether it was an `ifAvailable` probe. */
  readonly requests: {tab: number; name: string; ifAvailable: boolean}[] = [];
  private deferred: (() => void)[] | undefined;

  /** Holds back "not available" answers to `ifAvailable` probes until `answerProbes()`. */
  deferProbeAnswers() {this.deferred ??= [];}
  /** Delivers the held-back probe answers and stops holding them back. */
  answerProbes() {const answers = this.deferred ?? []; this.deferred = undefined; for (const answer of answers) answer();}

  /** A lock manager for one more tab. */
  tab(): WorkbookTabLocks & {readonly id: number} {
    const tab = ++this.tabs;
    return {id: tab, request: (name, options, callback) => this.request(tab, name, options, callback)};
  }

  /** Held and queued lock names, like `LockManager.query()`. */
  query() {
    return {held: [...this.held.keys()].sort(), pending: this.pending.map(request => request.name)};
  }

  /** Who holds `name` (a tab id), or undefined. */
  holder(name: string) {return this.held.get(name)?.tab;}

  /** The page of `tab` went away: its locks are released and its queued requests dropped. */
  close(tab: number) {
    for (let index = this.pending.length - 1; index >= 0; index--) if (this.pending[index].tab === tab) this.pending.splice(index, 1);
    for (const [name, lock] of this.held) if (lock.tab === tab) {this.held.delete(name); this.grantNext(name);}
  }

  /** The page of `tab` enters the back/forward cache: its locks are released and its queued requests rejected. */
  suspend(tab: number) {
    for (let index = this.pending.length - 1; index >= 0; index--) {
      const request = this.pending[index];
      if (request.tab === tab) {this.pending.splice(index, 1); request.reject(new DOMException("Suspended", "AbortError"));}
    }
    for (const [name, lock] of this.held) if (lock.tab === tab) {this.held.delete(name); this.grantNext(name);}
  }

  private request(tab: number, name: string, options: {ifAvailable?: boolean; signal?: AbortSignal; steal?: boolean}, callback: (lock: unknown) => unknown) {
    this.requests.push({tab, name, ifAvailable: !!options.ifAvailable});
    if (options.steal) return Promise.reject(options.ifAvailable || options.signal
      ? new DOMException("steal cannot be combined with ifAvailable or signal", "NotSupportedError") : Error("The fake does not steal locks."));
    if (options.ifAvailable && options.signal) return Promise.reject(new DOMException("signal cannot be combined with ifAvailable", "NotSupportedError"));
    if (options.signal?.aborted) return Promise.reject(new DOMException("Aborted", "AbortError"));
    return new Promise<unknown>((resolve, reject) => {
      const grant = () => {
        const lock = {tab};
        this.held.set(name, lock);
        Promise.resolve().then(() => callback({name, mode: "exclusive"})).then(resolve, reject).finally(() => {
          if (this.held.get(name) !== lock) return;
          this.held.delete(name); this.grantNext(name);
        });
      };
      if (!this.held.has(name) && !this.pending.some(request => request.name === name)) {grant(); return;}
      if (options.ifAvailable) {
        const answer = () => {Promise.resolve().then(() => callback(null)).then(resolve, reject);};
        if (this.deferred) this.deferred.push(answer); else answer();
        return;
      }
      const request = {name, tab, grant, reject};
      this.pending.push(request);
      options.signal?.addEventListener("abort", () => {
        const index = this.pending.indexOf(request);
        if (index < 0) return;
        this.pending.splice(index, 1); reject(new DOMException("Aborted", "AbortError"));
      }, {once: true});
    });
  }

  private grantNext(name: string) {
    const index = this.pending.findIndex(request => request.name === name);
    if (index < 0) return;
    const [next] = this.pending.splice(index, 1);
    next.grant();
  }
}

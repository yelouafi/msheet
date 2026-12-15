import { describe, expect, it, vi } from "vitest";
import { ownData } from "../internal/owned-data";
import { VersionStore, type PreparedVersion, type ReversibleChange } from "../internal/version-store";

function setup() {
  const initial = { document: { cells: { A1: 1 }, colors: ["red"] }, derived: { double: 2 } };
  const report = vi.fn();
  const store = new VersionStore(initial, report);
  function next(value: number) {
    return { document: { cells: { A1: value }, colors: ["red"] }, derived: { double: value * 2 } };
  }
  function commit(value: number) {
    const result = store.publish(store.prepare(store.read(), next(value)));
    if (!result.ok) throw new Error(result.reason);
    return result.commit;
  }
  return { initial, store, next, commit, report };
}

describe("owned version data", () => {
  it("owns input and deeply prevents mutation, including array mutation", () => {
    const { initial, store } = setup();
    initial.document.cells.A1 = 99;
    initial.document.colors.push("blue");
    expect(store.read().state.document.cells.A1).toBe(1);
    expect(store.read().state.document.colors).toEqual(["red"]);
    expect(() => Reflect.defineProperty(store.read().state.document.cells, "A1", { value: 3 })).not.toThrow();
    expect(Reflect.set(store.read().state.document.cells, "A1", 3)).toBe(false);
    expect(() => (store.read().state.document.colors as string[]).push("blue")).toThrow();
  });

  it("shares only already owned immutable subtrees", () => {
    const caller = Object.freeze({ nested: { value: 1 } });
    const first = ownData(caller);
    caller.nested.value = 2;
    expect(first.nested.value).toBe(1);
    expect(ownData({ nested: first.nested }).nested).toBe(first.nested);
  });

  it("rejects getters without executing them", () => {
    const getter = vi.fn(() => 3);
    const input = Object.defineProperty({}, "value", { get: getter });
    expect(() => ownData(input)).toThrow("accessors");
    expect(getter).not.toHaveBeenCalled();
  });

  it.each([new Map(), new Set(), new Date(), () => 1, Symbol("value")])("rejects hidden mutable or callable state: %s", (value) => {
    expect(() => ownData({ value })).toThrow(TypeError);
  });

  it("rejects cycles but preserves shared acyclic data", () => {
    const cycle: { next?: unknown } = {};
    cycle.next = cycle;
    expect(() => ownData(cycle)).toThrow("acyclic");
    const shared = { value: 1 };
    const result = ownData({ a: shared, b: shared });
    expect(result.a).toBe(result.b);
  });

  it("preserves sparse arrays, special record keys and primitive data", () => {
    const result = ownData(JSON.parse('{"__proto__":{"safe":true},"constructor":4}'));
    expect(Object.getPrototypeOf(result)).toBe(null);
    expect(result.__proto__.safe).toBe(true);
    expect(result.constructor).toBe(4);
    const array = ownData(new Array(3));
    expect(array.length).toBe(3);
    expect(0 in array).toBe(false);
    expect(ownData({ value: 4n, optional: undefined })).toEqual({ value: 4n, optional: undefined });
  });
});

describe("version publication", () => {
  it("publishes authored and derived state together while retained reads stay stable", () => {
    const { store, commit } = setup();
    const before = store.read();
    const seen: number[] = [];
    store.subscribe(({ after }) => {
      expect(store.read()).toBe(after);
      expect(after.state.derived.double).toBe(after.state.document.cells.A1 * 2);
      seen.push(after.revision);
    });
    commit(2);
    commit(3);
    expect(before.state.document.cells.A1).toBe(1);
    expect(before.state.derived.double).toBe(2);
    expect(seen).toEqual([1, 2]);
  });

  it("seals preparations without publishing or retaining candidate references", () => {
    const { store, next } = setup();
    const listener = vi.fn();
    store.subscribe(listener);
    const base = store.read();
    const candidate = next(2);
    const plan = store.prepare(base, candidate);
    candidate.document.cells.A1 = 99;
    expect(store.read()).toBe(base);
    expect(listener).not.toHaveBeenCalled();
    expect(store.publish(plan).ok).toBe(true);
    expect(store.read().state.document.cells.A1).toBe(2);
    expect(listener).toHaveBeenCalledTimes(1);
  });

  it("leaves published reads unchanged on failed preparation", () => {
    const { store } = setup();
    const before = store.read();
    expect(() => store.prepare(before, { document: new Map() } as never)).toThrow();
    expect(store.read()).toBe(before);
    expect(before.state.document.cells.A1).toBe(1);
  });

  it("rejects foreign, forged, consumed and stale preparations", () => {
    const { store, next, commit } = setup();
    const foreign = setup();
    expect(store.publish(foreign.store.prepare(foreign.store.read(), foreign.next(5)))).toEqual({ ok: false, reason: "foreign" });
    expect(store.publish({} as PreparedVersion)).toEqual({ ok: false, reason: "foreign" });
    const stale = store.prepare(store.read(), next(2));
    const once = store.prepare(store.read(), next(3));
    store.publish(once);
    expect(store.publish(once)).toEqual({ ok: false, reason: "foreign" });
    expect(store.publish(stale)).toEqual({ ok: false, reason: "stale" });
    const old = store.read();
    commit(4);
    expect(() => store.prepare(old, next(6))).toThrow("current");
  });

  it("isolates both subscriber and error-reporter failures after commit", () => {
    const { store, commit, report } = setup();
    report.mockImplementation(() => { throw Error("report failed"); });
    store.subscribe(() => { throw Error("observer failed"); });
    const later = vi.fn();
    store.subscribe(later);
    expect(() => commit(2)).not.toThrow();
    expect(report).toHaveBeenCalledTimes(1);
    expect(later).toHaveBeenCalledTimes(1);
    expect(store.read().state.document.cells.A1).toBe(2);
  });

  it("prevents reentrant installation from observers", () => {
    const { store, next, commit } = setup();
    let queued: PreparedVersion | undefined;
    store.subscribe(() => {
      queued = store.prepare(store.read(), next(3));
      expect(store.publish(queued)).toEqual({ ok: false, reason: "publishing" });
    });
    commit(2);
    expect(store.read().state.document.cells.A1).toBe(2);
    expect(queued).toBeDefined();
    expect(store.publish(queued!).ok).toBe(true);
  });

  // lint-tests-disable spy-only: observer notification counts for a fixed per-commit observer list are the contract
  it("uses a fixed observer list for each commit", () => {
    const { store, commit } = setup();
    const later = vi.fn();
    const added = vi.fn();
    let removeLater = () => {};
    store.subscribe(() => { removeLater(); store.subscribe(added); });
    removeLater = store.subscribe(later);
    commit(2);
    expect(later).toHaveBeenCalledTimes(1);
    expect(added).not.toHaveBeenCalled();
    commit(3);
    expect(later).toHaveBeenCalledTimes(1);
    expect(added).toHaveBeenCalledTimes(1);
  });
});

describe("exact reversible commits", () => {
  it("restores authored and computed values exactly, with monotonic revisions", () => {
    const { store, commit } = setup();
    const initial = store.read();
    const first = commit(2);
    const second = commit(3);
    expect(store.restore(first.history, "undo")).toEqual({ ok: false, reason: "stale" });
    expect(store.restore(second.history, "undo").ok).toBe(true);
    expect(store.read().state).toBe(first.after.state);
    expect(store.restore(first.history, "undo").ok).toBe(true);
    expect(store.read().state).toBe(initial.state);
    expect(store.restore(first.history, "redo").ok).toBe(true);
    expect(store.restore(second.history, "redo").ok).toBe(true);
    expect(store.read().state).toBe(second.after.state);
    expect(store.read().revision).toBe(6);
  });

  it("rejects foreign/forged history and invalidates pre-undo preparations", () => {
    const { store, next, commit } = setup();
    const first = commit(2);
    const stale = store.prepare(store.read(), next(3));
    store.restore(first.history, "undo");
    store.restore(first.history, "redo");
    expect(store.publish(stale)).toEqual({ ok: false, reason: "stale" });
    expect(setup().store.restore(first.history, "undo")).toEqual({ ok: false, reason: "foreign" });
    expect(store.restore({} as ReversibleChange, "undo")).toEqual({ ok: false, reason: "foreign" });
  });
});

describe("exact history composition", () => {
  it("restores a composed transition atomically without changing original capabilities", () => {
    const {store, commit} = setup();
    const initial = store.read(), first = commit(2), second = commit(3);
    const listener = vi.fn(); store.subscribe(listener);
    const combined = store.composeHistory([{change: first.history, direction: "redo"}, {change: second.history, direction: "redo"}]);
    expect(combined.ok).toBe(true); if (!combined.ok) throw Error(combined.reason);
    expect(listener).not.toHaveBeenCalled(); expect(store.read()).toBe(second.after);
    const restored = store.restore(combined.history, "undo");
    expect(restored.ok).toBe(true);
    expect(store.read().state).toBe(initial.state); expect(listener).toHaveBeenCalledTimes(1);
    expect(store.read().revision).toBe(3);
    // The original single-step capabilities remain usable with their original
    // endpoints; composing did not rewrite their history or retained snapshots.
    expect(store.restore(first.history, "redo").ok).toBe(true);
    expect(store.read().state).toBe(first.after.state);
    expect(store.restore(second.history, "redo").ok).toBe(true);
    expect(store.read().state).toBe(second.after.state);
    expect(store.restore(combined.history, "undo").ok).toBe(true);
    expect(store.restore(combined.history, "redo").ok).toBe(true);
    expect(initial.state.document.cells.A1).toBe(1);
    expect(first.after.state.document.cells.A1).toBe(2);
  });

  it("compensates a refresh at the redo boundary without losing the undone command", () => {
    const {store, commit} = setup();
    const authored = commit(2);
    expect(store.restore(authored.history, "undo").ok).toBe(true);
    const refreshed = commit(3);
    const redo = store.composeHistory([{change: refreshed.history, direction: "undo"}, {change: authored.history, direction: "redo"}]);
    expect(redo.ok).toBe(true); if (!redo.ok) throw Error(redo.reason);
    const listener = vi.fn(); store.subscribe(listener);
    expect(store.restore(redo.history, "redo").ok).toBe(true);
    expect(store.read().state).toBe(authored.after.state);
    expect(listener).toHaveBeenCalledTimes(1);
    expect(store.restore(redo.history, "undo").ok).toBe(true);
    expect(store.read().state).toBe(refreshed.after.state);
  });

  it("rejects empty, foreign, forged and disconnected chains without publication", () => {
    const {store, commit} = setup();
    const first = commit(2), second = commit(3), other = setup().commit(4);
    const current = store.read(), listener = vi.fn(); store.subscribe(listener);
    expect(store.composeHistory([])).toEqual({ok: false, reason: "empty"});
    for (const change of [other.history, {} as ReversibleChange])
      expect(store.composeHistory([{change, direction: "redo"}])).toEqual({ok: false, reason: "foreign"});
    expect(store.composeHistory([{change: second.history, direction: "redo"}, {change: first.history, direction: "redo"}]))
      .toEqual({ok: false, reason: "disconnected"});
    expect(store.composeHistory([{change: first.history, direction: "redo"}, {change: second.history, direction: "undo"}]))
      .toEqual({ok: false, reason: "disconnected"});
    expect(store.read()).toBe(current); expect(listener).not.toHaveBeenCalled();
  });

  it("owns composed endpoints independently of the input array and still rejects stale restoration", () => {
    const {store, next, commit} = setup();
    const first = commit(2), second = commit(3);
    const steps = [{change: first.history, direction: "redo" as const}, {change: second.history, direction: "redo" as const}];
    const combined = store.composeHistory(steps);
    if (!combined.ok) throw Error(combined.reason);
    steps.reverse(); steps.length = 0;
    const stalePlan = store.prepare(store.read(), next(4));
    expect(store.restore(combined.history, "undo").ok).toBe(true);
    expect(store.publish(stalePlan)).toEqual({ok: false, reason: "stale"});
    expect(store.restore(combined.history, "undo")).toEqual({ok: false, reason: "stale"});
    const branch = commit(5);
    expect(store.restore(combined.history, "redo")).toEqual({ok: false, reason: "stale"});
    expect(store.read()).toBe(branch.after);
    expect(setup().store.restore(combined.history, "undo")).toEqual({ok: false, reason: "foreign"});
  });

  it("composes already composed transitions using only exact endpoint identity", () => {
    const {store, commit} = setup();
    const first = commit(2), second = commit(3), third = commit(4);
    const pair = store.composeHistory([{change: first.history, direction: "redo"}, {change: second.history, direction: "redo"}]);
    if (!pair.ok) throw Error(pair.reason);
    const all = store.composeHistory([{change: pair.history, direction: "redo"}, {change: third.history, direction: "redo"}]);
    if (!all.ok) throw Error(all.reason);
    expect(store.restore(all.history, "undo").ok).toBe(true);
    expect(store.read().state).toBe(first.before.state);
    expect(store.restore(all.history, "redo").ok).toBe(true);
    expect(store.read().state).toBe(third.after.state);
  });
});

describe("prepared exact restoration", () => {
  it("publishes a refreshed restoration target once and exposes only its connecting transition", () => {
    const {store, commit} = setup(), first = commit(2), second = commit(3);
    const before = store.read(), prepared = store.prepareRestoration(before, second.history, "undo");
    if (!prepared.ok) throw Error(prepared.reason);
    expect(prepared.target).toBe(first.after.state); expect(store.read()).toBe(before);
    const listener = vi.fn(); store.subscribe(listener);
    const candidate = {...prepared.target, derived: {double: 99}};
    const result = store.publishRestoration(prepared.handle, candidate);
    if (!result.ok) throw Error(result.reason);
    candidate.derived.double = 0;
    expect(listener).toHaveBeenCalledTimes(1);
    expect(result.commit.origin).toEqual({kind: "restore", change: second.history, direction: "undo"});
    expect(result.commit.after.state.derived.double).toBe(99);
    expect(first.after.state.derived.double).toBe(4);
    expect(result.commit.historyRefresh).toBeDefined();
    const connected = store.composeHistory([{change: first.history, direction: "redo"}, {change: result.commit.historyRefresh!, direction: "redo"}]);
    if (!connected.ok) throw Error(connected.reason);
    expect(store.restore(connected.history, "undo").ok).toBe(true);
    expect(store.read().state).toBe(first.before.state);
    expect(store.restore(first.history, "redo").ok).toBe(true);
    expect(store.read().state).toBe(first.after.state);
    expect(store.publishRestoration(prepared.handle, prepared.target)).toEqual({ok: false, reason: "foreign"});
  });

  it("retains ownership and version guards across refresh preparation", () => {
    const {store, commit} = setup(), foreign = setup(), first = commit(2);
    expect(store.prepareRestoration(store.read(), foreign.commit(2).history, "undo")).toEqual({ok: false, reason: "foreign"});
    const prepared = store.prepareRestoration(store.read(), first.history, "undo");
    if (!prepared.ok) throw Error(prepared.reason);
    expect(foreign.store.publishRestoration(prepared.handle, prepared.target)).toEqual({ok: false, reason: "foreign"});
    commit(3); const current = store.read();
    expect(store.publishRestoration(prepared.handle, prepared.target)).toEqual({ok: false, reason: "stale"});
    expect(store.prepareRestoration(current, first.history, "undo")).toEqual({ok: false, reason: "stale"});
    expect(store.read()).toBe(current);
  });

  it("preserves exact target identity when measurement makes no change", () => {
    const {store, commit} = setup(), first = commit(2);
    const prepared = store.prepareRestoration(store.read(), first.history, "undo");
    if (!prepared.ok) throw Error(prepared.reason);
    const result = store.publishRestoration(prepared.handle, prepared.target);
    if (!result.ok) throw Error(result.reason);
    expect(result.commit.after.state).toBe(first.before.state);
    expect(result.commit.historyRefresh).toBeUndefined();
    expect(store.restore(first.history, "redo").ok).toBe(true);
  });
});

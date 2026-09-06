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

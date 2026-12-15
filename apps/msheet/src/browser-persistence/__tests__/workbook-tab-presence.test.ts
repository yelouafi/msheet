import {describe, expect, it} from "vitest";
import {FakeWebLocks} from "../../__tests__/fake-web-locks";
import {createWorkbookTabPresence} from "../workbook-tab-presence";

const settle = async () => {for (let index = 0; index < 10; index++) await Promise.resolve();};
/** A window stand-in that knows which listeners are attached. */
class Page extends EventTarget {
  readonly listeners = new Set<string>();
  override addEventListener(type: string, listener: EventListenerOrEventListenerObject | null) {this.listeners.add(type); super.addEventListener(type, listener);}
  override removeEventListener(type: string, listener: EventListenerOrEventListenerObject | null) {this.listeners.delete(type); super.removeEventListener(type, listener);}
}
const tabOn = (locks: FakeWebLocks, id?: string) => {
  const changes: boolean[] = [], tabLocks = locks.tab(), page = new Page();
  const presence = createWorkbookTabPresence(tabLocks, () => changes.push(presence.shared), page);
  if (id) presence.hold(id);
  return {presence, changes, tab: tabLocks.id, page};
};
/** The page comes back from the back/forward cache (`persisted`) or loads normally. */
const pageShow = (page: EventTarget, persisted = true) => page.dispatchEvent(Object.assign(new Event("pageshow"), {persisted}));
const requestsOf = (locks: FakeWebLocks, tab: number) => locks.requests.filter(request => request.tab === tab).map(({name, ifAvailable}) => `${ifAvailable ? "probe" : "wait"} ${name}`);

describe("workbook tab presence", () => {
  it("lets the first tab hold the workbook and tells a second tab it is shared until the first leaves", async () => {
    const locks = new FakeWebLocks();
    const a = tabOn(locks, "w1"); await settle();
    expect(a.presence.shared).toBe(false); expect(a.changes).toEqual([]);
    expect(locks.holder("msheet-workbook:w1")).toBe(a.tab);
    const b = tabOn(locks, "w1"); await settle();
    expect(b.presence.shared).toBe(true); expect(b.changes).toEqual([true]);
    expect(locks.query()).toEqual({held: ["msheet-workbook:w1"], pending: ["msheet-workbook:w1"]});
    // The first tab's page goes away: the browser releases its lock and the waiting tab takes it over.
    locks.close(a.tab); await settle();
    expect(b.presence.shared).toBe(false); expect(b.changes).toEqual([true, false]);
    expect(locks.holder("msheet-workbook:w1")).toBe(b.tab);
    expect(locks.query()).toEqual({held: ["msheet-workbook:w1"], pending: []});
  });

  it("releases the previous workbook's lock and its queued request on a switch, without leaks over many switches", async () => {
    const locks = new FakeWebLocks();
    const a = tabOn(locks, "w1"), b = tabOn(locks, "w1"); await settle();
    expect(b.presence.shared).toBe(true);
    for (let index = 0; index < 50; index++) {b.presence.hold(`w${index % 3 + 2}`); b.presence.hold("w1");}
    b.presence.hold("w9"); await settle();
    expect(b.presence.shared).toBe(false);
    expect(locks.query()).toEqual({held: ["msheet-workbook:w1", "msheet-workbook:w9"], pending: []});
    expect(locks.holder("msheet-workbook:w1")).toBe(a.tab); expect(locks.holder("msheet-workbook:w9")).toBe(b.tab);
    // Holding the same workbook again keeps the lock.
    b.presence.hold("w9"); await settle();
    expect(locks.holder("msheet-workbook:w9")).toBe(b.tab);
  });

  it("releases the held lock and cancels a queued request on dispose, and ignores later holds", async () => {
    const locks = new FakeWebLocks();
    const a = tabOn(locks, "w1"), b = tabOn(locks, "w1"); await settle();
    expect(locks.query()).toEqual({held: ["msheet-workbook:w1"], pending: ["msheet-workbook:w1"]});
    b.presence.dispose(); await settle();
    expect(locks.query()).toEqual({held: ["msheet-workbook:w1"], pending: []});
    expect(b.presence.shared).toBe(false);
    a.presence.dispose(); await settle();
    expect(locks.query()).toEqual({held: [], pending: []});
    a.presence.hold("w2"); await settle();
    expect(locks.query()).toEqual({held: [], pending: []});
    expect(a.changes).toEqual([]); expect(b.changes).toEqual([true]);
  });

  it("keeps the lock when the holder announces the same workbook again while another tab waits for it", async () => {
    const locks = new FakeWebLocks();
    const a = tabOn(locks, "w1"), b = tabOn(locks, "w1"); await settle();
    a.presence.hold("w1"); await settle();
    expect(locks.holder("msheet-workbook:w1")).toBe(a.tab);
    expect([a.presence.shared, b.presence.shared]).toEqual([false, true]);
    expect(locks.query()).toEqual({held: ["msheet-workbook:w1"], pending: ["msheet-workbook:w1"]});
    expect(a.changes).toEqual([]); expect(b.changes).toEqual([true]);
  });

  it("claims the workbook again when the page comes back from the back/forward cache, waiting behind the tab that took it", async () => {
    const locks = new FakeWebLocks();
    const a = tabOn(locks, "w1"), b = tabOn(locks, "w1"); await settle();
    expect(b.presence.shared).toBe(true);
    locks.suspend(a.tab); await settle();
    expect(locks.holder("msheet-workbook:w1")).toBe(b.tab); expect(b.changes).toEqual([true, false]);
    // A normal page show (not from the cache) changes nothing.
    pageShow(a.page, false); await settle();
    expect(a.changes).toEqual([]); expect(requestsOf(locks, a.tab)).toEqual(["probe msheet-workbook:w1"]);
    pageShow(a.page); await settle();
    expect(a.presence.shared).toBe(true); expect(a.changes).toEqual([true]);
    expect(requestsOf(locks, a.tab)).toEqual(["probe msheet-workbook:w1", "probe msheet-workbook:w1", "wait msheet-workbook:w1"]);
    expect(locks.query()).toEqual({held: ["msheet-workbook:w1"], pending: ["msheet-workbook:w1"]});
    // B leaves: A takes the workbook back.
    b.presence.hold("w2"); await settle();
    expect(locks.holder("msheet-workbook:w1")).toBe(a.tab); expect(a.changes).toEqual([true, false]);
  });

  it("marks a waiting claim lost when the cache rejects it, and probes afresh when the page is restored", async () => {
    const locks = new FakeWebLocks();
    const a = tabOn(locks, "w1"), b = tabOn(locks, "w1"); await settle();
    locks.suspend(b.tab); await settle();
    expect(b.presence.shared).toBe(false); expect(b.changes).toEqual([true, false]);
    expect(locks.query()).toEqual({held: ["msheet-workbook:w1"], pending: []});
    pageShow(b.page); await settle();
    expect(b.presence.shared).toBe(true); expect(b.changes).toEqual([true, false, true]);
    expect(locks.query()).toEqual({held: ["msheet-workbook:w1"], pending: ["msheet-workbook:w1"]});
    expect(locks.holder("msheet-workbook:w1")).toBe(a.tab);
  });

  it("stops listening for restored pages on dispose", async () => {
    const locks = new FakeWebLocks();
    const a = tabOn(locks, "w1"); await settle();
    expect([...a.page.listeners]).toEqual(["pageshow"]);
    a.presence.dispose(); pageShow(a.page); await settle();
    expect([...a.page.listeners]).toEqual([]);
    expect(requestsOf(locks, a.tab)).toEqual(["probe msheet-workbook:w1"]);
    expect(locks.query()).toEqual({held: [], pending: []});
  });

  it.each([["a switch", (presence: ReturnType<typeof createWorkbookTabPresence>) => presence.hold("w2")],
    ["dispose", (presence: ReturnType<typeof createWorkbookTabPresence>) => presence.dispose()]] as const)(
    "ignores a late 'not available' answer for a workbook it left by %s", async (_name, leave) => {
      const locks = new FakeWebLocks();
      tabOn(locks, "w1"); await settle();
      locks.deferProbeAnswers();
      const b = tabOn(locks, "w1"); await settle();
      leave(b.presence); await settle();
      locks.answerProbes(); await settle();
      expect(b.changes).toEqual([]); expect(b.presence.shared).toBe(false);
      expect(requestsOf(locks, b.tab).filter(request => request.endsWith(":w1"))).toEqual(["probe msheet-workbook:w1"]);
      expect(locks.query().pending).toEqual([]);
    });

  it("is off without a lock manager", () => {
    const changes: boolean[] = [];
    const presence = createWorkbookTabPresence(undefined, () => changes.push(true));
    expect(() => {presence.hold("w1"); presence.dispose();}).not.toThrow();
    expect(presence.shared).toBe(false); expect(changes).toEqual([]);
  });
});

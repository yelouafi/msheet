import {expect, it, vi} from "vitest";
import {WorkbookCommandOwner} from "../workbook-command-owner";
import type {HistoryTimelineCommit} from "../workbook-history-timeline";
function fixture() {
  const calls: string[] = [], releases = new Map<string, () => void>();
  let listener!: (commit: HistoryTimelineCommit<string>) => void;
  const hold = (key: string) => {calls.push(key); return new Promise<string>(resolve => releases.set(key, () => resolve(key)));};
  const owner = new WorkbookCommandOwner<string, string, string>({
    execute: hold,
    subscribe: accept => {listener = accept; return () => {};},
    restore: async (change, direction) => {const result = await hold(direction); listener({history: change, origin: {kind: "restore", change, direction}}); return result;},
  }, error => {throw error;});
  return {owner, calls, releases, publish: (change: string) => listener({history: change, origin: {kind: "command"}})};
}
it("starts background work during foreground calculation without releasing later foreground edits", async () => {
  const f = fixture();
  const first = f.owner.execute("first"), background = f.owner.executeConcurrent("background"), last = f.owner.execute("last");
  await vi.waitFor(() => expect(f.calls).toEqual(["first", "background"]));
  f.releases.get("first")!(); await first;
  await vi.waitFor(() => expect(f.calls).toEqual(["first", "background", "last"]));
  f.releases.get("last")!(); await last;
  f.releases.get("background")!(); await background;
  f.owner.dispose();
});
it("does not bypass a foreground edit submitted before background work", async () => {
  const f = fixture();
  const first = f.owner.execute("first"), second = f.owner.execute("second"), background = f.owner.executeConcurrent("background");
  await vi.waitFor(() => expect(f.calls).toEqual(["first"]));
  f.releases.get("first")!(); await first;
  await vi.waitFor(() => expect(f.calls).toEqual(["first", "second", "background"]));
  f.releases.get("background")!(); await background;
  f.releases.get("second")!(); await second;
  f.owner.dispose();
});
it.each(["undo", "redo"] as const)("keeps %s as a completion barrier for later background work", async direction => {
  const f = fixture(); f.publish("change");
  if (direction === "redo") {
    const undo = f.owner.undo(); await vi.waitFor(() => expect(f.calls).toEqual(["undo"]));
    f.releases.get("undo")!(); await undo; f.calls.length = 0;
  }
  const first = f.owner.execute("first"), restore = f.owner[direction](), background = f.owner.executeConcurrent("background");
  await vi.waitFor(() => expect(f.calls).toEqual(["first"]));
  f.releases.get("first")!(); await first;
  await vi.waitFor(() => expect(f.calls).toEqual(["first", direction]));
  f.releases.get(direction)!(); await restore;
  await vi.waitFor(() => expect(f.calls).toEqual(["first", direction, "background"]));
  f.releases.get("background")!(); await background;
  f.owner.dispose();
});
it("clears history before later background submission and recovers from foreground rejection", async () => {
  const calls: string[] = [];
  let listener!: (commit: HistoryTimelineCommit<string>) => void;
  let reject!: (error: Error) => void;
  const owner = new WorkbookCommandOwner<string, string, string>({
    execute: command => {
      calls.push(command);
      if (command === "first") return new Promise((_resolve, failure) => {reject = failure;});
      expect(owner.history()).toEqual({undoDepth: 0, redoDepth: 0}); return Promise.resolve(command);
    },
    subscribe: accept => {listener = accept; return () => {};}, restore: async () => "restored",
  }, error => {throw error;});
  listener({history: "seed", origin: {kind: "command"}});
  const first = owner.execute("first").catch(error => error.message), clear = owner.clearHistory(), background = owner.executeConcurrent("background");
  await vi.waitFor(() => expect(calls).toEqual(["first"]));
  reject(Error("expected rejection")); expect(await first).toBe("expected rejection"); await clear; await background;
  expect(calls).toEqual(["first", "background"]); owner.dispose();
});

it("keeps ordinary background commands behind pending foreground completion", async () => {
  const f = fixture();
  const first = f.owner.execute("first"), background = f.owner.executeBackground("background");
  await vi.waitFor(() => expect(f.calls).toEqual(["first"]));
  f.releases.get("first")!(); await first;
  await vi.waitFor(() => expect(f.calls).toEqual(["first", "background"]));
  f.releases.get("background")!(); await background; f.owner.dispose();
});

import {expect, it, vi} from "vitest";
import {CommandCoordinator, type BackgroundPreparation, type Preparation} from "../internal/command-coordinator";
import type {Version} from "../internal/version-store";
type State = {value: number};
function fixture() {
  const jobs: {base: Version<State>; finish(result: Preparation<State>): void; cancel: ReturnType<typeof vi.fn>}[] = [];
  const hostError = vi.fn(); let cancelEffect = () => {}, invalidationEffect = () => true;
  const prepare = (base: Version<State>): BackgroundPreparation<State> => {
    let finish!: (result: Preparation<State>) => void;
    const result = new Promise<Preparation<State>>(resolve => {finish = resolve;});
    const cancel = vi.fn(() => cancelEffect()); jobs.push({base, finish, cancel});
    return {status: "pending", result, cancel, reprepare: prepare, restartOnPublication: () => invalidationEffect()};
  };
  const coordinator = new CommandCoordinator<State, "compute" | "write">({value: 0}, (base, command) =>
    command === "compute" ? prepare(base) : {status: "prepared", state: {value: base.state.value + 1}}, hostError);
  return {coordinator, jobs, hostError, onCancel(effect: () => void) {cancelEffect = effect;}, onInvalidation(effect: () => boolean) {invalidationEffect = effect;}};
}
it("restarts without old completion, preserves submission identity and ignores late data", async () => {
  const f = fixture(), ticket = f.coordinator.submit("compute");
  await vi.waitFor(() => expect(f.jobs).toHaveLength(1));
  await f.coordinator.execute("write"); await vi.waitFor(() => expect(f.jobs).toHaveLength(2));
  expect(f.jobs[0].cancel).toHaveBeenCalledOnce(); expect(f.jobs[1].base.state.value).toBe(1);
  f.jobs[1].finish({status: "prepared", state: {value: 3}});
  const outcome = await ticket.result; expect(outcome.status).toBe("committed");
  if (outcome.status !== "committed") throw Error(outcome.status);
  expect(outcome.commit.origin).toEqual({kind: "command", identity: ticket.identity});
  const before = f.coordinator.read(); f.jobs[0].finish({status: "prepared", state: {value: 99}});
  await Promise.resolve(); expect(f.coordinator.read()).toBe(before); expect(f.coordinator.pendingCommandCount()).toBe(0);
  expect((await f.coordinator.restore(outcome.commit.history, "undo")).status).toBe("committed");
  expect(f.coordinator.read().state.value).toBe(1); f.coordinator.dispose();
});
it.each(["cancel", "dispose"] as const)("does not start a replacement when the old host reentrantly requests %s", async operation => {
  const f = fixture(), ticket = f.coordinator.submit("compute");
  await vi.waitFor(() => expect(f.jobs).toHaveLength(1));
  f.onCancel(() => {if (operation === "cancel") ticket.cancel(); else f.coordinator.dispose();});
  await f.coordinator.execute("write");
  expect(await ticket.result).toMatchObject({status: "rejected", code: operation === "cancel" ? "canceled" : "disposed"});
  expect(f.jobs).toHaveLength(1); expect(f.jobs[0].cancel).toHaveBeenCalledOnce(); expect(f.coordinator.pendingCommandCount()).toBe(0);
  f.jobs[0].finish({status: "prepared", state: {value: 99}}); await Promise.resolve();
  expect(f.coordinator.read().state.value).toBe(1); f.coordinator.dispose();
});
it("cancels an invalidation failure without breaking the publication or later queue", async () => {
  const f = fixture(), ticket = f.coordinator.submit("compute"), failure = Error("Invalidation failed");
  const rejected = expect(ticket.result).rejects.toBe(failure);
  await vi.waitFor(() => expect(f.jobs).toHaveLength(1)); f.onInvalidation(() => {throw failure;});
  expect((await f.coordinator.execute("write")).status).toBe("committed"); await rejected;
  expect(f.jobs[0].cancel).toHaveBeenCalledOnce(); expect(f.coordinator.pendingCommandCount()).toBe(0);
  expect((await f.coordinator.execute("write")).status).toBe("committed"); expect(f.coordinator.read().state.value).toBe(2);
  f.coordinator.dispose();
});
it("keeps a valid held computation running when publication does not invalidate it", async () => {
  const f = fixture(); f.onInvalidation(() => false);
  const ticket = f.coordinator.submit("compute"); await vi.waitFor(() => expect(f.jobs).toHaveLength(1));
  await f.coordinator.execute("write"); expect(f.jobs).toHaveLength(1); expect(f.jobs[0].cancel).not.toHaveBeenCalled();
  ticket.cancel(); expect(await ticket.result).toMatchObject({code: "canceled"}); f.coordinator.dispose();
});

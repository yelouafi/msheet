import {expect, it, vi} from "vitest";
import {CommandCoordinator, type Preparation, type BackgroundPreparation} from "../internal/command-coordinator";
import type {Version, ReversibleChange} from "../internal/version-store";
import type {Immutable} from "../internal/owned-data";

type State = {values: number[]};
type Command = {kind: "write"; value: number} | {kind: "compute"; id: number; values: number[]};
type Result = Preparation<State, {messages: string[]}, {rows: number[]}>;
function deferred<T>() {
  let resolve!: (value: T) => void, reject!: (error: unknown) => void;
  const promise = new Promise<T>((yes, no) => {resolve = yes; reject = no;});
  return {promise, resolve, reject};
}
interface Job {
  base: Version<State>;
  command: Immutable<Extract<Command, {kind: "compute"}>>;
  completion: ReturnType<typeof deferred<Result>>;
  cancel: ReturnType<typeof vi.fn>;
}
function fixture() {
  let nextId = 0;
  const starts = new Map<number, ReturnType<typeof deferred<Job>>>(), hostError = vi.fn();
  const coordinator = new CommandCoordinator<State, Command, {messages: string[]}, {rows: number[]}>(
    {values: []}, (base, command) => {
      if (command.kind === "write") return {status: "prepared", state: {values: [...base.state.values, command.value]}};
      const completion = deferred<Result>(), cancel = vi.fn(), job = {base, command, completion, cancel};
      starts.get(command.id)!.resolve(job);
      return {status: "pending", result: completion.promise, cancel};
    }, hostError);
  const submit = (values: number[]) => {
    const id = nextId++, start = deferred<Job>(); starts.set(id, start);
    const result = coordinator.execute({kind: "compute", id, values});
    return {result, started: start.promise};
  };
  return {coordinator, submit, hostError};
}

it("publishes pending counts separately and cancels without consuming workbook history", async () => {
  const {coordinator, submit} = fixture(), counts: number[] = [], before = coordinator.read();
  coordinator.subscribePendingCommands(count => counts.push(count));
  const first = submit([1]), second = submit([2]);
  const [a, b] = await Promise.all([first.started, second.started]);
  expect(counts).toEqual([1, 2]); expect(coordinator.pendingCommandCount()).toBe(2);
  expect(coordinator.cancelPendingCommands()).toBe(true);
  expect(await first.result).toMatchObject({code: "canceled"});
  expect(await second.result).toMatchObject({code: "canceled"});
  expect(counts).toEqual([1, 2, 0]); expect(coordinator.read()).toBe(before);
  expect(a.cancel).toHaveBeenCalledOnce(); expect(b.cancel).toHaveBeenCalledOnce();
  expect(coordinator.cancelPendingCommands()).toBe(false); expect(counts).toEqual([1, 2, 0]);
  expect((await coordinator.execute({kind: "write", value: 3})).status).toBe("committed");
});

it("keeps pending observers coherent across completion and reentrant cancellation", async () => {
  const {coordinator, submit, hostError} = fixture(), counts: number[] = [];
  coordinator.subscribePendingCommands(count => {
    expect(count).toBe(coordinator.pendingCommandCount());
    if (count) coordinator.cancelPendingCommands();
  });
  coordinator.subscribePendingCommands(count => {counts.push(count); throw new Error("Observer failed");});
  const pending = submit([1]);
  expect(await pending.result).toMatchObject({code: "canceled"});
  expect(counts).toHaveLength(2);
  expect(counts.every(count => count === 0)).toBe(true);
  expect(hostError).toHaveBeenCalled(); expect(coordinator.pendingCommandCount()).toBe(0);
});

it("disposal settles pending work and queued commands without publishing", async () => {
  const {coordinator, submit} = fixture(), before = coordinator.read(), listener = vi.fn();
  coordinator.subscribe(listener);
  const pending = submit([1]), job = await pending.started;
  const queued = coordinator.execute({kind: "write", value: 2});
  coordinator.dispose(); coordinator.dispose();
  expect(await pending.result).toMatchObject({status: "rejected", code: "disposed"});
  expect(await queued).toMatchObject({status: "rejected", code: "disposed"});
  expect(job.cancel).toHaveBeenCalledTimes(1);
  job.completion.resolve({status: "prepared", state: {values: [1]}});
  await Promise.resolve();
  expect(coordinator.read()).toBe(before); expect(listener).not.toHaveBeenCalled();
  expect(await coordinator.execute({kind: "write", value: 3})).toMatchObject({code: "disposed"});
  expect(() => coordinator.subscribe(listener)).toThrow("disposed");
});

it("disposal rejects queued history restoration and tolerates a failing host cancellation", async () => {
  const {coordinator, submit, hostError} = fixture();
  const written = await coordinator.execute({kind: "write", value: 1});
  if (written.status !== "committed") throw new Error("Expected history");
  const before = coordinator.read(), pending = submit([2]), job = await pending.started;
  job.cancel.mockImplementation(() => {throw new Error("Host failed");});
  const undo = coordinator.restore(written.commit.history, "undo");
  coordinator.dispose();
  expect(await undo).toMatchObject({code: "disposed"});
  expect(await pending.result).toMatchObject({code: "disposed"});
  expect(hostError).toHaveBeenCalledTimes(1); expect(coordinator.read()).toBe(before);
});

it("cancels a task even if its host disposes the coordinator during startup", async () => {
  const cancel = vi.fn(), completion = deferred<Preparation<State>>();
  const coordinator = new CommandCoordinator<State, null>({values: []}, () => {
    coordinator.dispose();
    return {status: "pending", result: completion.promise, cancel};
  }, () => {});
  expect(await coordinator.execute(null)).toMatchObject({code: "disposed"});
  expect(cancel).toHaveBeenCalledOnce();
  completion.reject(new Error("Late failure"));
  await Promise.resolve();
  expect(coordinator.read().revision).toBe(0);
});

it("owns submitted inputs, leaves the queue free, and rejects an obsolete completion", async () => {
  const {coordinator, submit} = fixture(), input = [2], pending = submit(input);
  input[0] = 99;
  const job = await pending.started;
  expect(job.command.values).toEqual([2]);
  const before = coordinator.read(), listener = vi.fn(); coordinator.subscribe(listener);
  expect((await coordinator.execute({kind: "write", value: 7})).status).toBe("committed");
  job.completion.resolve({status: "prepared", state: {values: [2]}});
  expect(await pending.result).toMatchObject({status: "rejected", code: "stale"});
  expect(coordinator.read().state.values).toEqual([7]);
  expect(before.state.values).toEqual([]); expect(listener).toHaveBeenCalledTimes(1);
});

it("publishes one owned result with effects, feedback and exact history", async () => {
  const {coordinator, submit} = fixture(), before = coordinator.read(), pending = submit([2]);
  const job = await pending.started, state = {values: [2]}, feedback = {messages: ["ready"]}, effects = {rows: [3]};
  coordinator.subscribe(() => {state.values.push(99); feedback.messages[0] = "changed"; effects.rows[0] = 99;});
  job.completion.resolve({status: "prepared", state, feedback, effects});
  const result = await pending.result;
  if (result.status !== "committed") throw new Error("Expected completion");
  expect(coordinator.read().state.values).toEqual([2]);
  expect(result.feedback).toEqual({messages: ["ready"]});
  expect(result.commit.effects).toEqual({rows: [3]});
  const after = coordinator.read();
  await coordinator.restore(result.commit.history, "undo"); expect(coordinator.read().state).toBe(before.state);
  await coordinator.restore(result.commit.history, "redo"); expect(coordinator.read().state).toBe(after.state);
  expect(job.cancel).not.toHaveBeenCalled();
});

it("allows simultaneous computations but only one publication from the same base", async () => {
  const {coordinator, submit} = fixture(), first = submit([1]), second = submit([2]);
  const [a, b] = await Promise.all([first.started, second.started]);
  expect(a.base).toBe(b.base);
  b.completion.resolve({status: "prepared", state: {values: [2]}});
  expect((await second.result).status).toBe("committed");
  a.completion.resolve({status: "prepared", state: {values: [1]}});
  expect(await first.result).toMatchObject({status: "rejected", code: "stale"});
  expect(coordinator.read().state.values).toEqual([2]);
});

it("checks the version again when an edit is already queued at completion delivery", async () => {
  const {coordinator, submit} = fixture(), pending = submit([1]), job = await pending.started;
  job.completion.resolve({status: "prepared", state: {values: [1]}});
  const edit = coordinator.execute({kind: "write", value: 2});
  expect((await edit).status).toBe("committed");
  expect(await pending.result).toMatchObject({status: "rejected", code: "stale"});
  expect(coordinator.read().state.values).toEqual([2]);
});

it.each(["unchanged", "rejected"] as const)("returns %s background feedback without publishing", async status => {
  const {coordinator, submit} = fixture(), before = coordinator.read(), pending = submit([1]), job = await pending.started;
  const feedback = {messages: ["result"]};
  job.completion.resolve(status === "unchanged" ? {status, feedback} : {status, feedback, code: "invalid", message: "Invalid"});
  const result = await pending.result;
  feedback.messages[0] = "changed";
  expect(result.status).toBe(status); expect(result.feedback).toEqual({messages: ["result"]});
  expect(coordinator.read()).toBe(before); expect(job.cancel).not.toHaveBeenCalled();
});

it("does not traverse stale output and isolates rejected background promises", async () => {
  const {coordinator, submit} = fixture(), pending = submit([1]), job = await pending.started;
  await coordinator.execute({kind: "write", value: 2});
  const getter = vi.fn(() => {throw new Error("Must not read stale payload");});
  job.completion.resolve(Object.defineProperty({}, "status", {get: getter}) as Result);
  expect(await pending.result).toMatchObject({status: "rejected", code: "stale"});
  expect(getter).not.toHaveBeenCalled();
  const failed = submit([3]), failing = await failed.started;
  const rejection = expect(failed.result).rejects.toThrow("worker failed");
  failing.completion.reject(new Error("worker failed"));
  await rejection;
  await coordinator.execute({kind: "write", value: 4});
  expect(coordinator.read().state.values).toEqual([2, 4]);
});

it("rejects invalid feedback without publication and continues processing", async () => {
  const {coordinator, submit} = fixture(), before = coordinator.read(), pending = submit([1]), job = await pending.started;
  const getter = vi.fn(() => ["bad"]);
  job.completion.resolve({status: "prepared", state: {values: [1]},
    feedback: Object.defineProperty({}, "messages", {get: getter}) as {messages: string[]}});
  await expect(pending.result).rejects.toThrow("accessors");
  expect(getter).not.toHaveBeenCalled(); expect(coordinator.read()).toBe(before);
  expect((await coordinator.execute({kind: "write", value: 2})).status).toBe("committed");
});

it("cancels pending work on successful history restoration even when a host ignores cancellation", async () => {
  const {coordinator, submit, hostError} = fixture();
  const initial = await coordinator.execute({kind: "write", value: 1});
  if (initial.status !== "committed") throw new Error("Expected initial commit");
  const pending = submit([2]), job = await pending.started;
  job.cancel.mockImplementation(() => {throw new Error("Host cancel failed");});
  hostError.mockImplementation(() => {throw new Error("Host reporter failed");});
  expect((await coordinator.restore({} as ReversibleChange, "undo")).status).toBe("rejected");
  expect(job.cancel).not.toHaveBeenCalled();
  expect((await coordinator.restore(initial.commit.history, "undo")).status).toBe("committed");
  expect(await pending.result).toMatchObject({status: "rejected", code: "canceled"});
  expect(job.cancel).toHaveBeenCalledTimes(1); expect(hostError).toHaveBeenCalledTimes(1);
  await coordinator.restore(initial.commit.history, "redo");
  job.completion.resolve({status: "prepared", state: {values: [1, 2]}});
  await coordinator.execute({kind: "write", value: 3});
  expect(coordinator.read().state.values).toEqual([1, 3]);
  expect(job.cancel).toHaveBeenCalledTimes(1);
});

it("queues subscriber commands after the complete background version", async () => {
  const {coordinator, submit} = fixture(), pending = submit([2]), job = await pending.started;
  let nested: ReturnType<typeof coordinator.execute> | undefined;
  coordinator.subscribe(commit => {if (commit.after.revision === 1) nested = coordinator.execute({kind: "write", value: 3});});
  job.completion.resolve({status: "prepared", state: {values: [2]}});
  const first = await pending.result, next = await nested;
  expect(first.status).toBe("committed"); expect(next?.status).toBe("committed");
  if (first.status === "committed" && next?.status === "committed") expect(next.commit.before).toBe(first.commit.after);
  expect(coordinator.read().state.values).toEqual([2, 3]);
});


it("re-prepares on the current base without traversing or publishing stale output", async () => {
  const completion = deferred<Preparation<State>>(), staleGetter = vi.fn();
  const reprepare = vi.fn((base: Version<State>): Preparation<State> => ({status: "prepared", state: {values: [...base.state.values, 2]}}));
  const coordinator = new CommandCoordinator<State, "compute" | "write">({values: []}, (base, command) => command === "write"
    ? {status: "prepared", state: {values: [...base.state.values, 1]}}
    : {status: "pending", result: completion.promise, cancel() {}, reprepare}, () => {});
  const pending = coordinator.execute("compute");
  const write = await coordinator.execute("write"), latest = coordinator.read();
  completion.resolve(Object.defineProperty({status: "prepared"}, "state", {get: staleGetter}) as Preparation<State>);
  const result = await pending;
  expect(result.status).toBe("committed"); expect(staleGetter).not.toHaveBeenCalled();
  expect(reprepare).toHaveBeenCalledExactlyOnceWith(latest);
  expect(coordinator.read().state.values).toEqual([1, 2]);
  if (result.status !== "committed" || write.status !== "committed") throw Error("Expected commits");
  expect(result.commit.before).toBe(write.commit.after);
  await coordinator.restore(result.commit.history, "undo"); expect(coordinator.read().state).toBe(latest.state);
});

it("cancels the current re-preparation and ignores its late completion", async () => {
  const first = deferred<Preparation<State>>(), second = deferred<Preparation<State>>(), cancel = vi.fn();
  const reprepare = vi.fn((): BackgroundPreparation<State> => ({status: "pending", result: second.promise, cancel}));
  const coordinator = new CommandCoordinator<State, "compute" | "write">({values: []}, (base, command) => command === "write"
    ? {status: "prepared", state: {values: [...base.state.values, 1]}}
    : {status: "pending", result: first.promise, cancel() {}, reprepare}, () => {});
  const counts: number[] = []; coordinator.subscribePendingCommands(count => counts.push(count));
  const pending = coordinator.execute("compute");
  const write = await coordinator.execute("write"), latest = coordinator.read();
  first.resolve({status: "prepared", state: {values: [2]}});
  await vi.waitFor(() => expect(reprepare).toHaveBeenCalledTimes(1));
  expect(coordinator.pendingCommandCount()).toBe(1);
  expect(counts).toHaveLength(3);
  expect(counts.every(count => count === 1)).toBe(true);
  if (write.status !== "committed") throw Error("Expected write");
  await coordinator.restore(write.commit.history, "undo");
  expect(await pending).toMatchObject({status: "rejected", code: "canceled"});
  expect(cancel).toHaveBeenCalledTimes(1); expect(coordinator.pendingCommandCount()).toBe(0);
  const restored = coordinator.read();
  second.resolve({status: "prepared", state: {values: [...latest.state.values, 2]}});
  await Promise.resolve(); await Promise.resolve();
  expect(coordinator.read()).toBe(restored);
});

import { describe, expect, it, vi } from "vitest";
import { CommandCoordinator, type CommandOutcome } from "../internal/command-coordinator";
import type { Immutable } from "../internal/owned-data";

type State = { values: number[]; sum: number };
type Command = { value: number; reject?: boolean; fail?: boolean; noop?: boolean };
function setup() {
  const prepare = vi.fn((base: { state: Immutable<State> }, command: Immutable<Command>) => {
    if (command.reject) return { status: "rejected" as const, code: "invalid", message: "Invalid value" };
    if (command.fail) throw new Error("Preparation failed");
    if (command.noop) return { status: "unchanged" as const };
    const values = [...base.state.values, command.value];
    return { status: "prepared" as const, state: { values, sum: values.reduce((a, b) => a + b, 0) } };
  });
  const coordinator = new CommandCoordinator<State, Command>(
    { values: [], sum: 0 },
    prepare,
    () => {},
  );
  return { coordinator, prepare };
}

describe("command sequencing", () => {
  it("owns queued commands immediately and prepares each against the latest version", async () => {
    const { coordinator } = setup();
    const command = { value: 2 };
    const first = coordinator.execute(command);
    command.value = 99;
    const second = coordinator.execute({ value: 3 });
    expect(coordinator.read().revision).toBe(0);
    await Promise.all([first, second]);
    expect(coordinator.read().state).toEqual({ values: [2, 3], sum: 5 });
  });

  it("queues observer commands as distinct reversible commits", async () => {
    const { coordinator } = setup();
    const before = coordinator.read();
    let nested: Promise<CommandOutcome<State>> | undefined;
    coordinator.subscribe(({ after }) => {
      if (after.revision === 1) nested = coordinator.execute({ value: 3 });
    });
    const first = await coordinator.execute({ value: 2 });
    const second = await nested;
    if (first.status !== "committed" || second?.status !== "committed") throw Error("Expected two commits");
    expect(second.commit.before).toBe(first.commit.after);
    await coordinator.restore(second.commit.history, "undo");
    expect(coordinator.read().state).toEqual({ values: [2], sum: 2 });
    await coordinator.restore(first.commit.history, "undo");
    expect(coordinator.read().state).toBe(before.state);
  });

  it("does not publish rejections, no-ops or exceptions and keeps processing", async () => {
    const { coordinator } = setup();
    const listener = vi.fn();
    coordinator.subscribe(listener);
    expect((await coordinator.execute({ value: 1, reject: true })).status).toBe("rejected");
    expect((await coordinator.execute({ value: 1, noop: true })).status).toBe("unchanged");
    await expect(coordinator.execute({ value: 1, fail: true })).rejects.toThrow("Preparation failed");
    expect(coordinator.read().revision).toBe(0);
    expect(listener).not.toHaveBeenCalled();
    await coordinator.execute({ value: 2 });
    expect(listener).toHaveBeenCalledTimes(1);
  });

  it("does not run command accessors during submission", async () => {
    const { coordinator, prepare } = setup();
    const getter = vi.fn(() => 2);
    const command = Object.defineProperty({}, "value", { get: getter }) as Command;
    await expect(coordinator.execute(command)).rejects.toThrow("accessors");
    expect(getter).not.toHaveBeenCalled();
    expect(prepare).not.toHaveBeenCalled();
  });

  it("retains stable reads and exact history over a seeded mixed command timeline", async () => {
    const { coordinator } = setup();
    const retained = [coordinator.read()];
    const expected: number[][] = [[]];
    type Entry = { result: Extract<CommandOutcome<State>, { status: "committed" }>; value: number };
    const undo: Entry[] = [];
    const redo: Entry[] = [];
    let random = 781;
    for (let step = 0; step < 200; step++) {
      random = (Math.imul(random, 1664525) + 1013904223) >>> 0;
      if (random % 4 === 0 && undo.length) {
        const entry = undo.pop()!;
        expect((await coordinator.restore(entry.result.commit.history, "undo")).status).toBe("committed");
        redo.push(entry);
      } else if (random % 4 === 1 && redo.length) {
        const entry = redo.pop()!;
        expect((await coordinator.restore(entry.result.commit.history, "redo")).status).toBe("committed");
        undo.push(entry);
      } else {
        const result = await coordinator.execute({ value: random % 100 });
        if (result.status !== "committed") throw Error("Expected commit");
        undo.push({ result, value: random % 100 });
        redo.length = 0;
      }
      const values = undo.map(entry => entry.value);
      expect(coordinator.read().state.values).toEqual(values);
      expect(coordinator.read().state.sum).toBe(values.reduce((a, b) => a + b, 0));
      retained.push(coordinator.read());
      expected.push(values);
    }
    retained.forEach((version, index) => expect(version.state.values).toEqual(expected[index]));
  });
});

it("owns generic feedback before publication and keeps it outside state and history", async () => {
  const notes = {messages: ["Original"]};
  const coordinator = new CommandCoordinator<{value: number}, number, typeof notes>({value: 0}, (_base, value) =>
    ({status: "prepared", state: {value}, feedback: notes}), () => {});
  coordinator.subscribe(() => {notes.messages[0] = "Observer changed it";});
  const result = await coordinator.execute(1);
  expect(result.feedback).toEqual({messages: ["Original"]});
  expect(Object.isFrozen(result.feedback?.messages)).toBe(true);
  expect(coordinator.read().state).toEqual({value: 1});
  if (result.status !== "committed") throw new Error("Expected commit");
  expect(await coordinator.restore(result.commit.history, "undo")).not.toHaveProperty("feedback");
});

it("returns feedback for unchanged/rejected preparations and rejects invalid feedback before publication", async () => {
  const coordinator = new CommandCoordinator<{value: number}, "noop" | "reject" | "bad", {messages: string[]}>({value: 0}, (_base, command) => {
    if (command === "noop") return {status: "unchanged", feedback: {messages: ["No change"]}};
    if (command === "reject") return {status: "rejected", code: "invalid", message: "Invalid", feedback: {messages: ["Rejected"]}};
    const feedback = {get messages(): string[] {throw new Error("Must not invoke accessors");}};
    return {status: "prepared", state: {value: 1}, feedback};
  }, () => {});
  let publications = 0; coordinator.subscribe(() => publications++);
  expect((await coordinator.execute("noop")).feedback).toEqual({messages: ["No change"]});
  expect((await coordinator.execute("reject")).feedback).toEqual({messages: ["Rejected"]});
  await expect(coordinator.execute("bad")).rejects.toThrow();
  expect(publications).toBe(0); expect(coordinator.read().state).toEqual({value: 0});
  expect((await coordinator.execute("noop")).status).toBe("unchanged");
});

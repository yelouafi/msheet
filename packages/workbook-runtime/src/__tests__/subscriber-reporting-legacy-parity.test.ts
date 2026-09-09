import {expect, it, vi} from "vitest";
import {createWorkbookRuntime} from "../index";
it.each([false, true])("keeps original notifications independent of host logging with a throwing reporter: %s", async throwingReporter => {
  const hostConsole = (globalThis as unknown as {console: {error(...values: unknown[]): void}}).console;
  const log = vi.spyOn(hostConsole, "error").mockImplementation(() => {throw Error("Host logging unavailable");});
  const reporter = vi.fn(() => {throw Error("Reporter failed");});
  // Host reporting is explicit in the replacement API; a no-op represents
  // the legacy omitted reporter's silent behavior.
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, throwingReporter ? reporter : () => {});
  try {
    const sheetId = runtime.snapshot().sheets[0].id;
    const failure = Error("Subscriber failed"), later = vi.fn();
    runtime.subscribe(() => {throw failure;}); runtime.subscribe(later);
    const before = runtime.snapshot();
    const outcome = await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "committed"}]});
    expect(outcome.status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.input).toBe("committed");
    expect(runtime.snapshot().revision).toBe(before.revision + 1);
    expect(later).toHaveBeenCalledOnce();
    expect(reporter).toHaveBeenCalledTimes(throwingReporter ? 1 : 0);
    if (throwingReporter) expect(reporter).toHaveBeenCalledWith(failure);
    expect(log).not.toHaveBeenCalled();
    if (outcome.status !== "committed") throw Error("Expected commit");
    expect(later.mock.calls[0][0]).toBe(outcome.commit);
    expect((await runtime.restore(outcome.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(before.document());
    expect((await runtime.restore(outcome.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(outcome.commit.after.document());
    expect(later).toHaveBeenCalledTimes(3);
    expect(reporter).toHaveBeenCalledTimes(throwingReporter ? 3 : 0);
    expect(log).not.toHaveBeenCalled();
  } finally {runtime.dispose(); log.mockRestore();}
});

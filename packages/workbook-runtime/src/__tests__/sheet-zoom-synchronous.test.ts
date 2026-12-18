import {expect, it, vi} from "vitest";
import {createWorkbookRuntime} from "../index";

// Simulate a future planner accidentally yielding for this presentation command.
vi.mock("../prepare-authored-command-background", async importOriginal => {
  const original = await importOriginal<typeof import("../prepare-authored-command-background")>();
  return {...original, prepareAuthoredCommandBackground: (...args: Parameters<typeof original.prepareAuthoredCommandBackground>) => {
    const result = original.prepareAuthoredCommandBackground(...args);
    if (args[1].kind !== "sheet.setZoom" || result.status === "pending") return result;
    return {status: "pending", result: Promise.resolve(result), cancel() {}, reprepare: () => result};
  }};
});

it("rejects loudly if sheet.setZoom preparation unexpectedly yields pending", async () => {
  const runtime = createWorkbookRuntime({preparationScheduler: async () => {}}, error => {throw error;});
  try {
    const before = runtime.snapshot();
    await expect(runtime.execute({kind: "sheet.setZoom", sheetId: "sheet-1", zoom: 80})).rejects.toThrow("sheet.setZoom must prepare synchronously.");
    expect(runtime.snapshot()).toBe(before);
    expect(runtime.pendingCommandCount()).toBe(0);
  } finally {runtime.dispose();}
});

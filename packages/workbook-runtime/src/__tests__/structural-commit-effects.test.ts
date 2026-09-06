import { expect, it } from "vitest";
import { createWorkbookRuntime, type WorkbookCommit } from "../index";

it("publishes ordered owned structural effects only for committed edits", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {}), events: WorkbookCommit[] = [];
  runtime.subscribe(commit => events.push(commit));
  const first = {kind: "sheet.spliceAxis" as const, sheetId: "sheet-1", axis: "row" as const, operation: "insert" as const, index: 2, count: 3};
  const result = await runtime.execute({kind: "workbook.batch", commands: [first, {...first, axis: "column", operation: "delete", index: 4, count: 2}]});
  if (result.status !== "committed") throw new Error("Expected commit");
  expect(events[0]).toBe(result.commit);
  expect(result.commit.structure).toEqual([
    {sheetId: "sheet-1", axis: "row", operation: "insert", index: 2, count: 3},
    {sheetId: "sheet-1", axis: "column", operation: "delete", index: 4, count: 2},
  ]);
  expect(Object.isFrozen(result.commit.structure[0])).toBe(true);
  await runtime.restore(result.commit.history, "undo");
  expect(events[1].structure).toEqual([]);
  const before = runtime.snapshot();
  expect((await runtime.execute({kind: "workbook.batch", commands: [first, {...first, sheetId: "missing"}]})).status).toBe("rejected");
  expect(runtime.snapshot()).toBe(before);
  expect(events).toHaveLength(2);
});

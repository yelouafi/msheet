import { expect, it } from "vitest";
import { createWorkbookRuntime } from "../index";

it("requires a valid local worksheet range and returns no owner for ordinary cells", () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {}), snapshot = runtime.snapshot();
  const range = {start: {row: 0, col: 0}, end: {row: 1, col: 1}};
  expect(snapshot.pivotResultForRange("sheet-1", range)).toBeNull();
  expect(() => snapshot.pivotResultForRange("missing", range)).toThrow("does not exist");
  expect(() => snapshot.pivotResultForRange("sheet-1", {...range, sheet: "Sheet1"})).toThrow("local");
  expect(() => snapshot.pivotResultForRange("sheet-1", {...range, end: {row: 10, col: 0}})).toThrow("outside");
  expect(runtime.snapshot()).toBe(snapshot);
});

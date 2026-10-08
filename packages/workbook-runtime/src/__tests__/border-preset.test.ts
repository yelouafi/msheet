import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { prepareBorderPreset } from "../features/border-preset";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import type { BorderPreset } from "@msheet/core/borders";
import { DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS } from "@msheet/core/protection";
const range = {start: {row: 0, col: 0}, end: {row: 1, col: 1}};

it.each<[BorderPreset, number]>([["all", 12], ["outer", 8], ["inner", 4], ["horizontal", 2], ["vertical", 2], ["top", 2], ["right", 2], ["bottom", 2], ["left", 2]])("applies %s borders with exact history", async (preset, count) => {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10}, () => {}), before = runtime.read().state;
  const result = await runtime.execute({kind: "cells.borderPreset", sheetId: "sheet-1", ranges: [range], preset, style: {color: "#f00"}});
  expect(result.status).toBe("committed");
  expect(Object.keys(runtime.snapshot().sheet("sheet-1").borderEdges)).toHaveLength(count);
  const after = runtime.read().state;
  if (result.status !== "committed") throw new Error("Expected borders");
  await runtime.restore(result.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.read().state).toBe(after);
  expect((await runtime.execute({kind: "cells.borderPreset", sheetId: "sheet-1", ranges: [range], preset: "none", style: {}})).status).toBe("committed");
  expect(runtime.snapshot().sheet("sheet-1").borderEdges).toEqual({});
});

it("uses merged perimeters and independent disjoint selection areas", async () => {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "cells.merge", sheetId: "sheet-1", range, mode: "all", coveredContent: "reject"});
  const covered = {start: {row: 1, col: 1}, end: {row: 1, col: 1}};
  expect((await runtime.execute({kind: "cells.borderPreset", sheetId: "sheet-1", ranges: [covered], preset: "all", style: {}})).status).toBe("committed");
  const edges = runtime.snapshot().sheet("sheet-1").borderEdges;
  expect(Object.keys(edges).sort()).toEqual(["h:0:0", "h:0:1", "h:2:0", "h:2:1", "v:0:0", "v:0:1", "v:2:0", "v:2:1"]);
  const separate = {start: {row: 5, col: 5}, end: {row: 5, col: 5}};
  expect((await runtime.execute({kind: "cells.borderPreset", sheetId: "sheet-1", ranges: [range, separate], preset: "outer", style: {}})).status).toBe("committed");
  expect(Object.keys(runtime.snapshot().sheet("sheet-1").borderEdges)).toHaveLength(12);
});

it("bounds edge expansion and rejects protection and malformed ranges atomically", async () => {
  expect(() => prepareBorderPreset([range], "all", {}, {rows: 10, cols: 10}, {},
    createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 10})))).toThrow("maxMaterializedCells");
  const runtime = new WorkbookRuntime({rows: 10, cols: 10}, () => {});
  const before = runtime.read().state;
  expect((await runtime.execute({kind: "cells.borderPreset", sheetId: "sheet-1", ranges: [range, {...range, sheet: "Sheet1"}], preset: "all", style: {}})).status).toBe("rejected");
  expect(runtime.read().state).toBe(before);
  await runtime.execute({kind: "sheet.protect", sheetId: "sheet-1", definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}}});
  const protectedState = runtime.read().state;
  expect(await runtime.execute({kind: "cells.borderPreset", sheetId: "sheet-1", ranges: [range], preset: "outer", style: {}})).toMatchObject({status: "rejected", code: "worksheetProtected"});
  expect(runtime.read().state).toBe(protectedState);
});

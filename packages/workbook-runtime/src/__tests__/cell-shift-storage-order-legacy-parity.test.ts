import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime, type WorkbookCommand} from "../index";
const sheetId = "sheet-1", otherId = "sheet-2";
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const before = runtime.snapshot(), result = await runtime.execute(command);
  expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result));
  const after = runtime.snapshot();
  expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(before.document());
  expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(after.document());
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after.document())), {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  try {expect(loaded.runtime.snapshot().document()).toEqual(after.document());} finally {loaded.runtime.dispose();}
}

it.each([
  ["cell-down", "row", "cell"], ["cell-right", "column", "cell"],
  ["whole-row", "row", "whole"], ["whole-column", "column", "whole"],
] as const)("%s preserves unrelated conditional-format storage order", async (_name, axis, path) => {
  const seed = createWorkbookRuntime({rows: 12, cols: 12}, () => {});
  try {
    await commit(seed, {kind: "sheet.create", name: "Sheet2"});
    for (let index = 0; index < 3; index++) await commit(seed, {kind: "conditionalFormat.create", sheetId: otherId, definition: {
      ranges: [{start: {row: index, col: 0}, end: {row: index, col: 0}}],
      condition: {type: "formula", formula: `=${index + 1}>0`}, format: {bold: true},
    }});
    const document = JSON.parse(JSON.stringify(seed.snapshot().document()));
    const rules = document.sheets[otherId].conditionalFormats;
    rules.forEach((rule: {priority: number}, index: number) => {rule.priority = [2, 0, 1][index];});
    const ids = rules.map((rule: {id: string}) => rule.id);
    // Detached document reconstruction replaces the legacy mutable-state fixture.
    const loaded = loadWorkbookRuntime(document, {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    const runtime = loaded.runtime;
    try {
      expect(runtime.snapshot().document()).toEqual(document);
      await commit(runtime, path === "cell"
        ? {kind: "range.shiftCells", sheetId, axis, operation: "insert", range: {start: {row: 2, col: 2}, end: {row: 2, col: 2}}}
        : {kind: "sheet.spliceAxis", sheetId, axis, operation: "insert", index: 2, count: 1});
      const after = runtime.snapshot().sheet(otherId).conditionalFormats!;
      expect(after.map(rule => rule.id)).toEqual(ids);
      expect(after.map(rule => rule.priority)).toEqual([2, 0, 1]);
    } finally {runtime.dispose();}
  } finally {seed.dispose();}
});

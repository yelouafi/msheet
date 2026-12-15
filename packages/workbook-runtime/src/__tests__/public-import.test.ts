import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, importWorkbookRuntime, loadWorkbookRuntime, type WorkbookImportDocument} from "@msheet/workbook-runtime";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
it("imports into an owned public runtime with fresh history and exact subsequent undo", async () => {
  const source = createWorkbookRuntime(options, () => {});
  await source.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=RAND()"}, {row: 1, col: 0, input: "=SUM(1,2)"}]});
  const {results, ...authored} = source.snapshot().document();
  const input: WorkbookImportDocument = JSON.parse(JSON.stringify({authored, retainedPivots: results.pivots, evaluation: {timeZoneOffsetMinutes: 0, time: 1000, randomSeed: 42}}));
  const reporter = vi.fn(), imported = importWorkbookRuntime(input, options, reporter);
  if (imported.status !== "loaded") throw new Error(imported.message);
  const runtime = imported.runtime, initial = runtime.snapshot();
  expect(initial.revision).toBe(0); expect(Object.keys(runtime).sort()).toEqual(["attachRowHeightResolver", "cancelPendingCommands", "checkCellShift", "composeHistory", "dispose", "execute", "pendingCommandCount", "refreshRowHeights", "restore", "restoreWithRowHeightRefresh", "setFormulaFunctionPacks", "snapshot", "submit", "subscribe", "subscribePendingCommands"]);
  expect(Object.isFrozen(runtime)).toBe(true); expect(reporter).not.toHaveBeenCalled();
  input.authored.sheetOrder = []; expect(runtime.snapshot().sheets).toHaveLength(1);
  expect(initial.cell("sheet-1", {row: 1, col: 0})?.value).toEqual({kind: "number", value: 3});
  const observed = vi.fn(); runtime.subscribe(observed);
  const changed = await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "9"}]});
  if (changed.status !== "committed") throw new Error("Expected edit");
  await runtime.restore(changed.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(initial.document());
  expect(observed).toHaveBeenCalledTimes(2);
  expect(loadWorkbookRuntime(runtime.snapshot().document(), options, () => {}).status).toBe("loaded");
});
it("keeps native load strict and rejects invalid imports without producing runtime authority", () => {
  const document = createWorkbookRuntime({}, () => {}).snapshot().document(), {results, ...authored} = document;
  const input = {authored, retainedPivots: {}, evaluation: results.evaluation};
  expect(loadWorkbookRuntime(input, {}, () => {})).toMatchObject({status: "rejected"});
  for (const invalid of [{...input, evaluation: {timeZoneOffsetMinutes: 0, time: 0, randomSeed: -1}}, {...input, retainedPivots: {missing: {}}}, {...input, authored: {...authored, sheetOrder: []}}]) {
    const result = importWorkbookRuntime(invalid, {}, () => {});
    expect(result).toMatchObject({status: "rejected", code: "invalidDocument"}); expect(result).not.toHaveProperty("runtime"); expect(Object.isFrozen(result)).toBe(true);
  }
  expect(() => importWorkbookRuntime(input, {}, undefined as never)).toThrow("reporter");
});

it("rebuilds explicitly selected Pivot reports when the source format has no retained captures", async () => {
  const source = createWorkbookRuntime({rows: 20, cols: 12, ...options}, () => {});
  await source.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "10"}]});
  expect((await source.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-1", anchor: {row: 0, col: 5},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual"},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", caption: "Total", sourceFieldId: "amount", summarizeBy: "sum"}]}})).status).toBe("committed");
  await source.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "99"}]});
  const {results, ...authored} = source.snapshot().document(), ids = Object.keys(authored.pivotTables);
  const input = {authored, retainedPivots: {}, rebuildPivots: ids, evaluation: results.evaluation};
  const imported = importWorkbookRuntime(input, options, () => {});
  if (imported.status !== "loaded") throw new Error(imported.message);
  const rebuilt = imported.runtime.snapshot().document();
  expect(rebuilt.results.pivots[ids[0]].sourceSnapshot).not.toEqual(results.pivots[ids[0]].sourceSnapshot);
  expect(loadWorkbookRuntime(rebuilt, options, () => {}).status).toBe("loaded");
  for (const invalid of [{...input, rebuildPivots: []}, {...input, rebuildPivots: [...ids, ...ids]}, {...input, rebuildPivots: ["missing"]}, {...input, retainedPivots: results.pivots}])
    expect(importWorkbookRuntime(invalid, options, () => {})).toMatchObject({status: "rejected"});
});

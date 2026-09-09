import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";

it("duplicates historical bindings immediately after their owner with exact history and loading", async () => {
  const runtime = createWorkbookRuntime({rows: 30, cols: 10}, () => {});
  expect((await runtime.execute({kind: "conditionalFormat.create", sheetId: "sheet-1", definition: {
    ranges: [{start: {row: 0, col: 0}, end: {row: 14, col: 0}}],
    condition: {type: "formula", formula: "=B6>3"}, format: {bgColor: "#ff0000"}, stopIfTrue: true,
  }})).status).toBe("committed");
  expect((await runtime.execute({kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "row", operation: "delete", index: 5, count: 2})).status).toBe("committed");
  const before = runtime.snapshot(), source = before.document().sheets["sheet-1"].conditionalFormats![0];
  expect(source.formulaBindings?.length).toBeGreaterThan(0);
  const listener = vi.fn(), unsubscribe = runtime.subscribe(listener);
  const result = await runtime.execute({kind: "conditionalFormat.duplicate", sheetId: "sheet-1", ruleId: source.id});
  expect(result.status).toBe("committed");
  if (result.status !== "committed") throw new Error("Expected duplicate");
  const after = runtime.snapshot(), rules = after.document().sheets["sheet-1"].conditionalFormats!;
  expect(rules).toHaveLength(2); expect(rules[0]).toEqual(source);
  expect(rules[1]).toEqual({...source, id: "rule-2", priority: 1});
  expect(listener).toHaveBeenCalledTimes(1); unsubscribe();
  expect(loadWorkbookRuntime(after.document(), {}, () => {}).status).toBe("loaded");
  await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
  await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after.document());
});

it("rejects missing/protected rules and rolls back duplicate identities with a failed batch", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "conditionalFormat.create", sheetId: "sheet-1", definition: {
    ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}],
    condition: {type: "cellValue", operator: "greaterThan", value: 3}, format: {bold: true},
  }});
  const before = runtime.snapshot(), duplicate = {kind: "conditionalFormat.duplicate" as const, sheetId: "sheet-1", ruleId: "rule-1"};
  expect((await runtime.execute({...duplicate, ruleId: "missing"})).status).toBe("rejected");
  expect((await runtime.execute({kind: "workbook.batch", commands: [duplicate, {...duplicate, ruleId: "missing"}]})).status).toBe("rejected");
  expect(runtime.snapshot()).toBe(before);
  expect((await runtime.execute(duplicate)).status).toBe("committed");
  expect(runtime.snapshot().sheet("sheet-1").conditionalFormats!.map(rule => rule.id)).toEqual(["rule-1", "rule-2"]);
  await runtime.execute({kind: "sheet.protect", sheetId: "sheet-1", definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, formatCells: true}}});
  const protectedVersion = runtime.snapshot();
  expect((await runtime.execute(duplicate)).status).toBe("rejected"); expect(runtime.snapshot()).toBe(protectedVersion);
});

it("preserves Pivot scope, retained formula basis and capture when duplicating", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"},
  ]});
  expect((await runtime.execute({kind: "pivot.create", name: "Sales", sheetId: "sheet-1", anchor: {row: 0, col: 5},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual"},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]},
  })).status).toBe("committed");
  await runtime.execute({kind: "conditionalFormat.create", sheetId: "sheet-1", definition: {
    ranges: [], scope: {kind: "pivotTableValues", pivotTableId: "pivot-1", measureId: "sum"},
    condition: {type: "formula", formula: "=F2>2"}, format: {bold: true},
  }});
  const before = runtime.snapshot().document(), rule = before.sheets["sheet-1"].conditionalFormats![0];
  expect(rule.pivotFormulas).toBeDefined();
  expect((await runtime.execute({kind: "conditionalFormat.duplicate", sheetId: "sheet-1", ruleId: rule.id})).status).toBe("committed");
  const after = runtime.snapshot().document();
  expect(after.sheets["sheet-1"].conditionalFormats![1]).toEqual({...rule, id: "rule-2", priority: 1});
  expect(after.results.pivots).toEqual(before.results.pivots);
  expect(loadWorkbookRuntime(after, {}, () => {}).status).toBe("loaded");
});

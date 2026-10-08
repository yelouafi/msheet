import {expect, it, vi} from "vitest";
import {createWorkbookRuntime} from "../index";

it("replaces original captured validation coverage in one publication with unique identities", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 8}, () => {}), sheetId = "sheet-1";
  const range = (row: number, end = row) => ({start: {row, col: 0}, end: {row: end, col: 0}});
  try {
    expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: {
      ranges: [range(0, 2)], condition: {kind: "list", source: {kind: "literal", values: ["old"]}}, allowBlank: true, invalidBehavior: "reject",
    }})).status).toBe("committed");
    const before = runtime.snapshot().document(), notify = vi.fn();
    const unsubscribe = runtime.subscribe(notify);
    const result = await runtime.execute({kind: "workbook.batch", commands: [
      {kind: "dataValidation.clearRanges", sheetId, ranges: [range(1, 2)]},
      {kind: "dataValidation.create", sheetId, definition: {ranges: [range(1)],
        condition: {kind: "list", source: {kind: "literal", values: ["new"]}}, allowBlank: true, invalidBehavior: "reject"}},
      {kind: "dataValidation.create", sheetId, definition: {ranges: [range(2)],
        condition: {kind: "boolean"}, presentation: {kind: "checkbox"}, allowBlank: true, invalidBehavior: "reject"}},
    ]});
    unsubscribe();
    expect(result.status).toBe("committed"); expect(notify).toHaveBeenCalledOnce();
    expect(runtime.snapshot().dataValidation(sheetId, {row: 0, col: 0})?.rule.condition)
      .toMatchObject({kind: "list", source: {kind: "literal", values: ["old"]}});
    expect(runtime.snapshot().dataValidation(sheetId, {row: 1, col: 0})?.rule.condition)
      .toMatchObject({kind: "list", source: {kind: "literal", values: ["new"]}});
    expect(runtime.snapshot().dataValidation(sheetId, {row: 2, col: 0})?.rule.condition).toEqual({kind: "boolean"});
    expect(new Set(runtime.snapshot().sheet(sheetId).dataValidationRules?.map(rule => rule.id)).size).toBe(3);
    const after = runtime.snapshot().document();
    if (result.status !== "committed") throw new Error("Expected replacement");
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(before);
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(after);
  } finally {runtime.dispose();}
});

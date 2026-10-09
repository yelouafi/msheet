import {expect, it, vi} from "vitest";
import * as calculation from "../features/calculation";
import * as language from "@msheet/formula-language";
import {createWorkbookRuntime, createWorkbookRangeDocumentImportTask, importWorkbookRangeDocument} from "../index";
const sheetId = "sheet-1";
const textRange = (inputs: string[]) => ({range: {start: {row: 0, col: 0}, end: {row: 0, col: inputs.length - 1}}, sheet: {
  id: sheetId, name: "Sheet1", gridRows: 1, gridCols: inputs.length, borderEdges: {},
  cells: inputs.map((input, col) => ({row: 0, col, data: {content: {kind: "literal", input, value: input, source: {kind: "text"}}}})),
}});

it("skips formula rebuilding for a formula-free prepared batch", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  const plan = vi.spyOn(calculation, "planCalculation"), parse = vi.spyOn(language, "parse");
  try {
    const source = importWorkbookRangeDocument(textRange(["North", "South"]));
    expect((await runtime.execute({kind: "range.paste", source, targetSheetId: sheetId, targetStart: {row: 0, col: 0}})).status).toBe("committed");
    expect(plan.mock.calls).toHaveLength(1);
    expect(plan.mock.calls.some(([options]) => options.full)).toBe(false);
    expect(parse).not.toHaveBeenCalled();
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.input).toBe("South");
  } finally {plan.mockRestore(); parse.mockRestore(); runtime.dispose();}
});

it("clears destination hyperlinks on the semantic prepared-paste fallback", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  try {
    expect((await runtime.execute({kind: "cells.edit", sheetId, row: 0, col: 0, input: "Repeated value"})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.annotate", sheetId, writes: [{row: 0, col: 0, hyperlink: {kind: "external", target: "https://stale.example"}}]})).status).toBe("committed");
    expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: {
      ranges: [{start: {row: 5, col: 5}, end: {row: 5, col: 5}}],
      condition: {kind: "list", source: {kind: "literal", values: ["unrelated"]}}, allowBlank: true, invalidBehavior: "reject",
    }})).status).toBe("committed");
    const before = runtime.snapshot().document();
    const source = importWorkbookRangeDocument(textRange(["Repeated value"]));
    const result = await runtime.execute({kind: "range.paste", source, targetSheetId: sheetId, targetStart: {row: 0, col: 0}});
    expect(result.status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})).toMatchObject({input: "Repeated value", value: "Repeated value"});
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.hyperlink).toBeUndefined();
    expect(runtime.snapshot().document().sheets[sheetId].dataValidationRules).toEqual(before.sheets[sheetId].dataValidationRules);
    if (result.status !== "committed") throw Error("Expected paste commit");
    const after = runtime.snapshot().document();
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(before);
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(after);
  } finally {runtime.dispose();}
});

it("preserves cells outside the staged range and recalculates their formulas", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  try {
    expect((await runtime.execute({kind: "cells.edit", sheetId, row: 1, col: 0, input: "=B1*2"})).status).toBe("committed");
    const before = runtime.snapshot();
    const task = createWorkbookRangeDocumentImportTask({range: {start: {row: 0, col: 1}, end: {row: 0, col: 1}}, sheet: {
      id: sheetId, name: "Sheet1", gridRows: 1, gridCols: 2, borderEdges: {}, cells: [
        {row: 0, col: 1, data: {content: {kind: "literal", input: "0.25", value: {kind: "number", value: 0.25}, source: {kind: "number", fractionDigits: 2, isPercent: false}}}},
      ],
    }});
    expect(task.prepareNext(1)).toBe(true);
    expect(runtime.snapshot()).toBe(before);
    const result = await runtime.execute({kind: "range.paste", source: task.finish(), targetSheetId: sheetId, targetStart: {row: 0, col: 1}});
    expect(result.status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 0.25});
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 0})).toMatchObject({input: "=B1*2", value: {kind: "number", value: 0.5}});
    if (result.status !== "committed") throw Error("Expected paste commit");
    const after = runtime.snapshot().document();
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(before.document());
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(after);
  } finally {runtime.dispose();}
});

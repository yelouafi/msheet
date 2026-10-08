import {expect, it} from "vitest";
import {WorkbookRuntime} from "../WorkbookRuntime";

it("projects filled validation labels at the destination while retaining relative evaluation and history", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 10}, () => {}), sheetId = "sheet-1";
  await runtime.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "=B1"}, {row: 0, col: 1, input: "7"}, {row: 1, col: 1, input: "9"},
  ]});
  await runtime.execute({kind: "dataValidation.create", sheetId, definition: {
    ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], allowBlank: false, invalidBehavior: "reject",
    condition: {kind: "customFormula", formula: "=A1=B1", formulaAnchor: {row: 0, col: 0}},
  }});
  const before = runtime.snapshot().document();
  const fill = await runtime.execute({kind: "range.fill", sheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, options: {kind: "copy", direction: "down"}});
  expect(fill.status).toBe("committed"); if (fill.status !== "committed") throw Error("Expected fill commit");
  const after = runtime.snapshot().document(), rule = runtime.snapshot().dataValidation(sheetId, {row: 1, col: 0})!.rule;
  expect(rule.condition).toEqual({kind: "customFormula", formula: "=A2=B2", formulaAnchor: {row: 1, col: 0}});
  expect((await runtime.execute({kind: "cells.edit", sheetId, row: 1, col: 0, input: "7"})).status).toBe("rejected");
  await runtime.restore(fill.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
  await runtime.restore(fill.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  expect((await runtime.execute({kind: "cells.edit", sheetId, row: 1, col: 0, input: "9"})).status).toBe("committed");
  runtime.dispose();
});

import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookDataValidationReadModel, createWorkbookDataValidationCommand} from "../workbook-data-validation";

it.each(["move-reference", "shift-owner", "shift-reference"] as const)("projects validation templates after %s and preserves programs on edit", async operation => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), sheetId = "sheet-1";
  try {
    await session.execute({kind: "name.setFormula", name: "Limit", sheetId, baseCell: {row: 0, col: 0}, refersTo: "=5"});
    await session.execute({kind: "cells.edit", sheetId, row: 1, col: 1, input: "10"});
    await session.execute({kind: "dataValidation.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 0}}], allowBlank: false, invalidBehavior: "reject",
      condition: {kind: "number", mode: "decimal", operator: "equal", operand: {kind: "formula", formula: "=B2+Limit"}, formulaAnchor: {row: 0, col: 0}},
    }});
    // Capture structural programs before renaming so the later transfer must
    // replay the current name through the supplied registry.
    await session.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 10, count: 1});
    await session.execute({kind: "name.rename", name: "Limit", newName: "Threshold"});
    const movedReference = operation === "move-reference";
    const owner = operation === "shift-owner";
    expect((await session.execute(movedReference ? {kind: "range.move", sourceSheetId: sheetId,
      sourceRange: {start: {row: 1, col: 1}, end: {row: 1, col: 1}}, targetSheetId: sheetId, targetStart: {row: 3, col: 3}}
      : {kind: "range.shiftCells", sheetId, axis: "row", operation: "insert",
        range: {start: {row: owner ? 0 : 1, col: owner ? 0 : 1}, end: {row: owner ? 0 : 1, col: owner ? 0 : 1}}})).status).toBe("committed");
    const anchor = {row: owner ? 1 : 0, col: 0};
    session.select(sheetId, {activeCell: anchor, ranges: [{start: anchor, end: anchor}]});
    const before = session.snapshot(), rule = getWorkbookDataValidationReadModel(before).activeRule!;
    expect(rule.condition).toMatchObject({operand: {kind: "formula", formula: movedReference ? "=D4+Threshold" : owner ? "=B2+Threshold" : "=B3+Threshold"}, formulaAnchor: anchor});
    expect((await session.execute(createWorkbookDataValidationCommand(before, {
      ranges: rule.ranges, condition: rule.condition, allowBlank: rule.allowBlank, invalidBehavior: rule.invalidBehavior,
      inputMessage: {message: "Retained program"},
    }, rule.id))).status).toBe("committed");
    const after = session.snapshot().workbook.document();
    expect(after.sheets[sheetId].dataValidationRules![0].formulaBindings).toEqual(before.workbook.document().sheets[sheetId].dataValidationRules![0].formulaBindings);
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
    expect((await session.execute({kind: "cells.edit", sheetId, ...anchor, input: "15"})).status).toBe("committed");
    expect((await session.execute({kind: "cells.edit", sheetId, ...anchor, input: "14"})).status).toBe("rejected");
  } finally {session.dispose();}
});

it("projects the sorted anchor while preserving nonuniform validation programs", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), sheetId = "sheet-1";
  try {
    await session.execute({kind: "name.setFormula", name: "Limit", sheetId, baseCell: {row: 0, col: 0}, refersTo: "=5"});
    await session.execute({kind: "cells.editMany", sheetId, writes: [
      {row: 0, col: 0, input: "1"}, {row: 1, col: 0, input: "9"}, {row: 2, col: 0, input: "3"},
      ...[0, 1, 2, 3, 4, 5].map(row => ({row, col: 1, input: "10"})),
    ]});
    await session.execute({kind: "dataValidation.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 0}}], allowBlank: true, invalidBehavior: "reject",
      condition: {kind: "customFormula", formula: "=B2>Limit", formulaAnchor: {row: 0, col: 0}},
    }});
    await session.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 2, count: 1});
    await session.execute({kind: "name.rename", name: "Limit", newName: "Threshold"});
    await session.execute({kind: "cells.edit", sheetId, row: 2, col: 1, input: "10"});
    expect((await session.execute({kind: "range.sort", sheetId, hasHeaders: false,
      range: {start: {row: 0, col: 0}, end: {row: 3, col: 0}}, keys: [{kind: "value", col: 0, order: "desc"}]})).status).toBe("committed");
    const before = session.snapshot(), rule = getWorkbookDataValidationReadModel(before).activeRule!;
    expect(rule.condition).toMatchObject({formula: "=B3>Threshold", formulaAnchor: {row: 0, col: 0}});
    expect(before.workbook.cell(sheetId, {row: 0, col: 0})?.value).toEqual({kind: "number", value: 9});
    expect((await session.execute(createWorkbookDataValidationCommand(before, {
      ranges: rule.ranges, condition: rule.condition, allowBlank: rule.allowBlank, invalidBehavior: rule.invalidBehavior,
      inputMessage: {message: "Sorted program"},
    }, rule.id))).status).toBe("committed");
    expect(session.snapshot().workbook.document().sheets[sheetId].dataValidationRules![0].formulaBindings)
      .toEqual(before.workbook.document().sheets[sheetId].dataValidationRules![0].formulaBindings);
    expect((await session.execute({kind: "cells.edit", sheetId, row: 0, col: 0, input: "8"})).status).toBe("committed");
    await session.execute({kind: "cells.edit", sheetId, row: 2, col: 1, input: "0"});
    expect((await session.execute({kind: "cells.edit", sheetId, row: 0, col: 0, input: "7"})).status).toBe("rejected");
  } finally {session.dispose();}
});

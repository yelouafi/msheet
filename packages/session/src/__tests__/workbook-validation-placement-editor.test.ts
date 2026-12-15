import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {createWorkbookDataValidationEditor} from "../workbook-data-validation-editor";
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

it("keeps the anchor and P5b per-cell list programs in the editor after sort", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), sheetId = "sheet-1";
  try {
    expect((await session.execute({kind: "cells.editMany", sheetId,
      writes: ["a", "b", "c", "d", "e", "f"].map((input, row) => ({row, col: 7, input}))})).status).toBe("committed");
    expect((await session.execute({kind: "dataValidation.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 0}}], allowBlank: true, invalidBehavior: "reject",
      condition: {kind: "list", source: {kind: "reference", formula: "=H1:H3"}, formulaAnchor: {row: 0, col: 0}},
    }})).status).toBe("committed");
    expect((await session.execute({kind: "range.shiftCells", sheetId, axis: "row", operation: "insert",
      range: {start: {row: 1, col: 0}, end: {row: 1, col: 0}}})).status).toBe("committed");
    expect((await session.execute({kind: "cells.editMany", sheetId,
      writes: ["c", "d", "b", "e"].map((input, row) => ({row, col: 0, input}))})).status).toBe("committed");
    const rules = session.snapshot().workbook.document().sheets[sheetId].dataValidationRules;
    expect((await session.execute({kind: "range.sort", sheetId, hasHeaders: false,
      range: {start: {row: 0, col: 0}, end: {row: 3, col: 0}}, keys: [{kind: "value", col: 0, order: "asc"}]})).status).toBe("committed");
    const editor = createWorkbookDataValidationEditor(session);
    try {
      for (const [row, rangeText] of ["H1:H3", "H2:H4", "H2:H4", "H3:H5"].entries()) {
        const cell = {row, col: 0}; session.select(sheetId, {activeCell: cell, ranges: [{start: cell, end: cell}]});
        expect(editor.recapture()).toBe(true);
        expect(editor.read()?.sourceRange).toEqual({sheetId, rangeText});
        expect(editor.read()?.activeRule?.condition).toMatchObject({formulaAnchor: {row: 0, col: 0}});
      }
    } finally {editor.dispose();}
    const anchor = {row: 0, col: 0}; session.select(sheetId, {activeCell: anchor, ranges: [{start: anchor, end: anchor}]});
    const before = session.snapshot(), rule = getWorkbookDataValidationReadModel(before).activeRule!;
    expect(before.workbook.document().sheets[sheetId].dataValidationRules).toBe(rules); expect(rules).toHaveLength(1);
    expect(rule.condition).toEqual({kind: "list", source: {kind: "reference", formula: "=H1:H3"}, formulaAnchor: {row: 0, col: 0}});
    expect([0, 1, 2, 3].map(row => before.workbook.cell(sheetId, {row, col: 0})?.value)).toEqual(["b", "c", "d", "e"]);
    const expected = [["a", "b", "c"], ["b", "c", "d"], ["b", "c", "d"], ["c", "d", "e"]];
    expect([0, 1, 2, 3].map(row => before.workbook.dataValidation(sheetId, {row, col: 0})?.list?.values)).toEqual(expected);
    expect((await session.execute(createWorkbookDataValidationCommand(before, {
      ranges: rule.ranges, condition: rule.condition, allowBlank: rule.allowBlank, invalidBehavior: rule.invalidBehavior,
      inputMessage: {message: "Sorted program"},
    }, rule.id))).status).toBe("committed");
    const after = session.snapshot().workbook.document();
    expect(after.sheets[sheetId].dataValidationRules![0].formulaBindings).toEqual(rules![0].formulaBindings);
    expect([0, 1, 2, 3].map(row => session.snapshot().workbook.dataValidation(sheetId, {row, col: 0})?.list?.values)).toEqual(expected);
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
    expect((await session.execute({kind: "cells.edit", sheetId, row: 2, col: 0, input: "b"})).status).toBe("committed");
    expect((await session.execute({kind: "cells.edit", sheetId, row: 2, col: 0, input: "e"})).status).toBe("rejected");
    const depth = session.snapshot().history.undoDepth;
    // The earlier edit makes another sort necessary; its repeat adds no history.
    await session.execute({kind: "range.sort", sheetId, hasHeaders: false,
      range: {start: {row: 0, col: 0}, end: {row: 3, col: 0}}, keys: [{kind: "value", col: 0, order: "asc"}]});
    const sortedDepth = session.snapshot().history.undoDepth;
    expect(sortedDepth).toBe(depth + 1);
    expect((await session.execute({kind: "range.sort", sheetId, hasHeaders: false,
      range: {start: {row: 0, col: 0}, end: {row: 3, col: 0}}, keys: [{kind: "value", col: 0, order: "asc"}]})).status).toBe("unchanged");
    expect(session.snapshot().history.undoDepth).toBe(sortedDepth);
  } finally {session.dispose();}
});

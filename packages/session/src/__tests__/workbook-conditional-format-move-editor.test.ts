import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookConditionalFormatReadModel, createWorkbookConditionalFormatCommand} from "../workbook-conditional-format";

it.each([false, true])("projects moved conditional-format formulas and preserves them on edit (cross-sheet: %s)", async crossSheet => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), sourceSheetId = "sheet-1", targetSheetId = crossSheet ? "sheet-2" : sourceSheetId;
  try {
    if (crossSheet) await session.execute({kind: "sheet.create", name: "Target"});
    await session.execute({kind: "cells.editMany", sheetId: sourceSheetId, writes: [
      {row: 0, col: 0, input: "10"}, {row: 1, col: 0, input: "20"},
    ]});
    await session.execute({kind: "conditionalFormat.create", sheetId: sourceSheetId, definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: 1, col: 0}}],
      condition: {type: "formula", formula: "=A1>15"}, format: {bold: true},
    }});
    expect((await session.execute({kind: "range.move", sourceSheetId,
      sourceRange: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, targetSheetId, targetStart: {row: 3, col: 3}})).status).toBe("committed");
    session.activateSheet(targetSheetId);
    const before = session.snapshot(), rule = getWorkbookConditionalFormatReadModel(before).rules[0].rule;
    expect(rule.condition).toEqual({type: "formula", formula: "=D4>15"});
    expect(rule.formulaAnchor).toEqual({row: 3, col: 3});
    const range = {start: {row: 3, col: 3}, end: {row: 4, col: 3}};
    expect(before.workbook.formats(targetSheetId, range).map(entry => entry.format?.bold)).toEqual([undefined, true]);
    expect((await session.execute(createWorkbookConditionalFormatCommand(before, {
      ranges: rule.ranges, condition: rule.condition, format: {...rule.format, italic: true},
    }, rule.id))).status).toBe("committed");
    const after = session.snapshot().workbook.document();
    expect(after.sheets[targetSheetId].conditionalFormats![0].formulaBindings)
      .toEqual(before.workbook.document().sheets[targetSheetId].conditionalFormats![0].formulaBindings);
    expect(session.snapshot().workbook.formats(targetSheetId, range).map(entry => entry.format?.italic)).toEqual([undefined, true]);
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
  } finally {session.dispose();}
});

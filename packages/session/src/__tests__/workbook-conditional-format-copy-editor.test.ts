import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookConditionalFormatReadModel, createWorkbookConditionalFormatCommand} from "../workbook-conditional-format";

it.each([false, true])("projects copied conditional-format formulas and preserves them on edit (cross-sheet: %s)", async crossSheet => {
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
    expect((await session.execute({kind: "range.copy", sourceSheetId,
      sourceRange: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, targetSheetId, targetStart: {row: 3, col: 3}})).status).toBe("committed");
    session.activateSheet(targetSheetId);
    const before = session.snapshot(), rule = getWorkbookConditionalFormatReadModel(before).rules.find(entry => entry.rule.ranges[0].start.col === 3)!.rule;
    expect(rule.condition).toEqual({type: "formula", formula: "=D4>15"});
    expect(rule.formulaAnchor).toEqual({row: 3, col: 3});
    const range = {start: {row: 3, col: 3}, end: {row: 4, col: 3}};
    expect(before.workbook.formats(targetSheetId, range).map(entry => entry.format?.bold)).toEqual([undefined, true]);
    expect((await session.execute(createWorkbookConditionalFormatCommand(before, {
      ranges: rule.ranges, condition: rule.condition, format: {...rule.format, italic: true},
    }, rule.id))).status).toBe("committed");
    const after = session.snapshot().workbook.document();
    expect(after.sheets[targetSheetId].conditionalFormats!.find(entry => entry.id === rule.id)!.formulaBindings)
      .toEqual(before.workbook.document().sheets[targetSheetId].conditionalFormats!.find(entry => entry.id === rule.id)!.formulaBindings);
    expect(session.snapshot().workbook.formats(targetSheetId, range).map(entry => entry.format?.italic)).toEqual([undefined, true]);
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
  } finally {session.dispose();}
});

it("projects tiled format-paste formulas after assembling one shared rule population", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), sheetId = "sheet-1";
  try {
    await session.execute({kind: "cells.editMany", sheetId, writes: [
      {row: 0, col: 0, input: "10"}, {row: 1, col: 0, input: "20"},
      ...[10, 20, 10, 20].map((value, offset) => ({row: 3 + offset, col: 3, input: String(value)})),
    ]});
    await session.execute({kind: "conditionalFormat.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: 1, col: 0}}], condition: {type: "formula", formula: "=A1>15"}, format: {bold: true},
    }});
    session.select(sheetId, {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 1, col: 0}}]});
    session.copySelection();
    const range = {start: {row: 3, col: 3}, end: {row: 6, col: 3}};
    session.select(sheetId, {activeCell: range.start, ranges: [range]});
    const before = session.snapshot().workbook.document();
    expect((await session.pasteSpecial({mode: "formats", operation: "none", transpose: false, skipBlanks: false})).status).toBe("committed");
    const rules = getWorkbookConditionalFormatReadModel(session.snapshot()).rules.filter(entry => entry.rule.ranges[0].start.col === 3);
    expect(rules).toHaveLength(1);
    expect(rules[0].rule.condition).toEqual({type: "formula", formula: "=D4>15"});
    expect(rules[0].rule.ranges).toEqual([range]);
    expect(session.snapshot().workbook.formats(sheetId, range).map(entry => entry.format?.bold)).toEqual([undefined, true, undefined, true]);
    const after = session.snapshot().workbook.document();
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
  } finally {session.dispose();}
});

it("shows the copied sheet namespace in a bound rule and keeps its values independent", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  try {
    await session.execute({kind: "sheet.rename", sheetId: "sheet-1", name: "Data"});
    await session.execute({kind: "cells.edit", sheetId: "sheet-1", row: 0, col: 0, input: "10"});
    await session.execute({kind: "conditionalFormat.create", sheetId: "sheet-1", definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], condition: {type: "formula", formula: "=Data!A1>5"}, format: {bold: true},
    }});
    await session.execute({kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "row", operation: "insert", index: 0, count: 1});
    expect((await session.execute({kind: "sheet.duplicate", sheetId: "sheet-1", beforeSheetId: null})).status).toBe("committed");
    session.activateSheet("sheet-2");
    const rule = getWorkbookConditionalFormatReadModel(session.snapshot()).rules[0].rule;
    expect(rule.condition).toEqual({type: "formula", formula: "='Data (2)'!A2>5"});
    await session.execute({kind: "cells.edit", sheetId: "sheet-1", row: 1, col: 0, input: "0"});
    expect(session.snapshot().workbook.formats("sheet-2", rule.ranges[0])[0].format?.bold).toBe(true);
  } finally {session.dispose();}
});

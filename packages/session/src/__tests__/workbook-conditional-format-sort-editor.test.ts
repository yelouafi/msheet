import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookConditionalFormatReadModel, createWorkbookConditionalFormatCommand} from "../workbook-conditional-format";

it("shows the sorted anchor's formula without losing nonuniform reference programs on edit", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), sheetId = "sheet-1";
  try {
    await session.execute({kind: "cells.editMany", sheetId, writes: [
      {row: 0, col: 0, input: "1"}, {row: 1, col: 0, input: "9"}, {row: 2, col: 0, input: "3"},
    ]});
    await session.execute({kind: "conditionalFormat.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 0}}],
      condition: {type: "formula", formula: "=B2>5"}, format: {bold: true},
    }});
    await session.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 2, count: 1});
    expect((await session.execute({kind: "range.sort", sheetId, hasHeaders: false,
      range: {start: {row: 0, col: 0}, end: {row: 3, col: 0}}, keys: [{kind: "value", col: 0, order: "desc"}]})).status).toBe("committed");
    await session.execute({kind: "cells.edit", sheetId, row: 2, col: 1, input: "10"});
    const before = session.snapshot(), rule = getWorkbookConditionalFormatReadModel(before).rules[0].rule;
    expect(rule.condition).toEqual({type: "formula", formula: "=B3>5"});
    expect(before.workbook.cell(sheetId, {row: 0, col: 0})?.value).toEqual({kind: "number", value: 9});
    const point = {start: {row: 0, col: 0}, end: {row: 0, col: 0}};
    expect(before.workbook.formats(sheetId, point)[0].format?.bold).toBe(true);
    const colors = before.workbook.formats(sheetId, rule.ranges[0]).map(entry => entry.format?.bold);
    expect((await session.execute(createWorkbookConditionalFormatCommand(before, {
      ranges: rule.ranges, condition: rule.condition, format: {...rule.format, italic: true},
    }, rule.id))).status).toBe("committed");
    const after = session.snapshot().workbook.document();
    expect(after.sheets[sheetId].conditionalFormats![0].formulaBindings)
      .toEqual(before.workbook.document().sheets[sheetId].conditionalFormats![0].formulaBindings);
    expect(session.snapshot().workbook.formats(sheetId, rule.ranges[0]).map(entry => entry.format?.italic)).toEqual(colors);
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
  } finally {session.dispose();}
});

import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookConditionalFormatReadModel, getWorkbookConditionalFormatPivotScopeReadModel, createWorkbookConditionalFormatCommand} from "../workbook-conditional-format";

it.each(["rows", "cells"] as const)("projects the Pivot formula template after inserting %s and preserves its reference program on a style edit", async operation => {
  const session = createWorkbookSession({rows: 30, cols: 10}, () => {}), sheetId = "sheet-2";
  try {
    await session.execute({kind: "sheet.create", name: "Report"});
    await session.execute({kind: "cells.editMany", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: "Group"}, {row: 0, col: 1, input: "Amount"},
      {row: 1, col: 0, input: "East"}, {row: 1, col: 1, input: "3"},
      {row: 2, col: 0, input: "West"}, {row: 2, col: 1, input: "7"},
    ]});
    expect((await session.execute({kind: "pivot.create", name: "Sales", sheetId, anchor: {row: 0, col: 0},
      source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}},
        fieldIds: ["group", "amount"], refreshPolicy: "onSourceChange"},
      definition: {rowFieldIds: ["group"], columnFieldIds: [], filters: [], grandTotalMode: "off",
        measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]},
    })).status).toBe("committed");
    expect(getWorkbookConditionalFormatPivotScopeReadModel(session.snapshot(), {kind: "pivotTableValues", pivotTableId: "pivot-1", measureId: "sum"}))
      .toEqual({pivotTableName: "Report!Sales", measureCaption: "Sum", scope: {kind: "pivotTableValues", pivotTableId: "pivot-1", measureId: "sum"}});
    expect((await session.execute({kind: "conditionalFormat.create", sheetId, definition: {ranges: [],
      scope: {kind: "pivotTableValues", pivotTableId: "pivot-1", measureId: "sum"},
      condition: {type: "formula", formula: "=B2>5"}, format: {bold: true},
    }})).status).toBe("committed");
    expect((await session.execute(operation === "rows"
      ? {kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 0, count: 1}
      : {kind: "range.shiftCells", sheetId, axis: "row", operation: "insert", range: {start: {row: 0, col: 0}, end: {row: 0, col: 1}}})).status).toBe("committed");
    session.activateSheet(sheetId);
    const before = session.snapshot(), rule = getWorkbookConditionalFormatReadModel(before).rules[0].rule;
    expect(rule.condition).toEqual({type: "formula", formula: "=B3>5"});
    const range = {start: {row: 2, col: 1}, end: {row: 3, col: 1}};
    expect(before.workbook.formats(sheetId, range).map(entry => entry.format?.bold)).toEqual([undefined, true]);
    const program = before.workbook.document().sheets[sheetId].conditionalFormats![0].pivotFormulas;
    expect((await session.execute(createWorkbookConditionalFormatCommand(before, {
      ranges: [], scope: rule.scope, condition: rule.condition, format: {...rule.format, italic: true},
    }, rule.id))).status).toBe("committed");
    const after = session.snapshot().workbook.document();
    expect(after.sheets[sheetId].conditionalFormats![0].pivotFormulas).toEqual(program);
    expect(session.snapshot().workbook.formats(sheetId, range).map(entry => entry.format?.italic)).toEqual([undefined, true]);
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
  } finally {session.dispose();}
});

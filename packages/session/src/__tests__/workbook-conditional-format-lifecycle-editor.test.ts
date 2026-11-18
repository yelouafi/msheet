import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookConditionalFormatReadModel, createWorkbookConditionalFormatCommand} from "../workbook-conditional-format";

it.each([false, true])("shows renamed and deleted references without resetting retained rule programs (Pivot: %s)", async pivot => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), sheetId = "sheet-2";
  try {
    await session.execute({kind: "sheet.create", name: "Report"});
    await session.execute({kind: "sheet.create", name: "Rates"});
    await session.execute({kind: "cells.editMany", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: "Group"}, {row: 0, col: 1, input: "Amount"},
      {row: 1, col: 0, input: "East"}, {row: 1, col: 1, input: "3"},
    ]});
    await session.execute({kind: "cells.edit", sheetId: "sheet-3", row: 0, col: 0, input: "10"});
    await session.execute({kind: "name.setFormula", name: "Limit", sheetId: "sheet-1", baseCell: {row: 0, col: 0}, refersTo: "=5"});
    if (pivot) expect((await session.execute({kind: "pivot.create", name: "Sales", sheetId, anchor: {row: 0, col: 0},
      source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, fieldIds: ["group", "amount"], refreshPolicy: "onSourceChange"},
      definition: {rowFieldIds: ["group"], columnFieldIds: [], filters: [], grandTotalMode: "off",
        measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]},
    })).status).toBe("committed");
    await session.execute({kind: "conditionalFormat.create", sheetId, definition: {
      ranges: pivot ? [] : [{start: {row: 1, col: 1}, end: {row: 1, col: 1}}],
      ...(pivot ? {scope: {kind: "pivotTableValues" as const, pivotTableId: "pivot-1", measureId: "sum"}} : {}),
      condition: {type: "formula", formula: "=Rates!$A$1>Limit"}, format: {bold: true},
    }});
    await session.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 0, count: 1});
    session.activateSheet(sheetId);
    expect((await session.execute({kind: "name.rename", name: "Limit", newName: "Threshold"})).status).toBe("committed");
    expect(getWorkbookConditionalFormatReadModel(session.snapshot()).rules[0].rule.condition)
      .toEqual({type: "formula", formula: "=Rates!$A$1>Threshold"});
    expect((await session.execute({kind: "sheet.rename", sheetId: "sheet-3", name: "New Rates"})).status).toBe("committed");
    const before = session.snapshot(), rule = getWorkbookConditionalFormatReadModel(before).rules[0].rule;
    expect(rule.condition).toEqual({type: "formula", formula: "='New Rates'!$A$1>Threshold"});
    expect(before.workbook.formats(sheetId, rule.ranges[0])[0].format?.bold).toBe(true);
    expect((await session.execute(createWorkbookConditionalFormatCommand(before, {
      ranges: pivot ? [] : rule.ranges, scope: rule.scope, condition: rule.condition, format: {...rule.format, italic: true},
    }, rule.id))).status).toBe("committed");
    const styled = session.snapshot().workbook.document().sheets[sheetId].conditionalFormats![0];
    const original = before.workbook.document().sheets[sheetId].conditionalFormats![0];
    expect(pivot ? styled.pivotFormulas : styled.formulaBindings).toEqual(pivot ? original.pivotFormulas : original.formulaBindings);
    expect((await session.execute({kind: "sheet.delete", sheetId: "sheet-3"})).status).toBe("committed");
    expect(getWorkbookConditionalFormatReadModel(session.snapshot()).rules[0].rule.condition)
      .toEqual({type: "formula", formula: "=#REF!>Threshold"});
    expect(session.snapshot().workbook.formats(sheetId, rule.ranges[0])[0].format?.bold).not.toBe(true);
    const deleted = session.snapshot().workbook.document();
    await session.undo(); expect(getWorkbookConditionalFormatReadModel(session.snapshot()).rules[0].rule.condition).toEqual(rule.condition);
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(deleted);
  } finally {session.dispose();}
});

it.each([
  ["conditionalFormat.clearRanges", false], ["cells.clearFormatting", false], ["cells.clearAll", false],
  ["conditionalFormat.clearRanges", true], ["cells.clearFormatting", true], ["cells.clearAll", true],
] as const)("retains formula semantics after %s removes an anchor (bound: %s)", async (kind, bound) => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), sheetId = "sheet-1";
  try {
    await session.execute({kind: "name.setFormula", name: "Limit", sheetId, baseCell: {row: 0, col: 0}, refersTo: "=5"});
    await session.execute({kind: "cells.edit", sheetId, row: 2, col: 1, input: "10"});
    await session.execute({kind: "conditionalFormat.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 0}}], condition: {type: "formula", formula: "=B2>Limit"}, format: {bold: true},
    }});
    await session.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: bound ? 1 : 0, count: 1});
    await session.execute({kind: "name.rename", name: "Limit", newName: "Threshold"});
    expect((await session.execute({kind, sheetId, ranges: [{start: {row: bound ? 0 : 1, col: 0}, end: {row: bound ? 0 : 1, col: 0}}]})).status).toBe("committed");
    const before = session.snapshot(), rule = getWorkbookConditionalFormatReadModel(before).rules[0].rule;
    // Uniform structural edits collapse. An unbound rule retains its explicit
    // anchor after clear; a retained program projects to its first survivor.
    expect(getWorkbookConditionalFormatReadModel(before).rules).toHaveLength(1);
    expect(rule.formulaAnchor).toEqual({row: 1, col: 0});
    expect(rule.ranges).toEqual([{start: {row: bound ? 1 : 2, col: 0}, end: {row: 3, col: 0}}]);
    expect(rule.condition).toEqual({type: "formula", formula: bound ? "=B4>Threshold" : "=B3>Threshold"});
    const bindings = before.workbook.document().sheets[sheetId].conditionalFormats![0].formulaBindings;
    if (bound) { expect(bindings).toHaveLength(1); expect(bindings![0].bindings).toHaveLength(2); }
    else expect(bindings).toBeUndefined();
    expect(before.workbook.formats(sheetId, rule.ranges[0])[0].format?.bold).toBe(true);
    await session.execute(createWorkbookConditionalFormatCommand(before, {ranges: rule.ranges, condition: rule.condition, format: {...rule.format, italic: true}}, rule.id));
    expect(session.snapshot().workbook.document().sheets[sheetId].conditionalFormats![0].formulaBindings)
      .toEqual(before.workbook.document().sheets[sheetId].conditionalFormats![0].formulaBindings);
    expect(session.snapshot().workbook.formats(sheetId, rule.ranges[0])[0].format?.italic).toBe(true);
  } finally {session.dispose();}
});


it("preserves nonuniform conditional-format programs on editor format edits after a partial range move", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), sheetId = "sheet-1";
  try {
    await session.execute({kind: "cells.editMany", sheetId, writes: [
      {row: 0, col: 1, input: "10"}, {row: 1, col: 1, input: "10"}, {row: 2, col: 1, input: "10"}, {row: 4, col: 1, input: "0"},
    ]});
    await session.execute({kind: "conditionalFormat.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 0}}],
      condition: {type: "formula", formula: "=B1>5"}, format: {bold: true},
    }});
    expect((await session.execute({kind: "range.move", sourceSheetId: sheetId,
      sourceRange: {start: {row: 1, col: 0}, end: {row: 1, col: 0}}, targetSheetId: sheetId, targetStart: {row: 4, col: 0}})).status).toBe("committed");
    const before = session.snapshot(), model = getWorkbookConditionalFormatReadModel(before);
    expect(model.rules).toHaveLength(1);
    const rule = model.rules[0].rule;
    expect(rule.condition).toEqual({type: "formula", formula: "=B1>5"});
    expect(rule.ranges).toEqual([
      {start: {row: 0, col: 0}, end: {row: 0, col: 0}},
      {start: {row: 2, col: 0}, end: {row: 2, col: 0}},
      {start: {row: 4, col: 0}, end: {row: 4, col: 0}},
    ]);
    const bindings = before.workbook.document().sheets[sheetId].conditionalFormats![0].formulaBindings;
    expect(bindings).toHaveLength(1); expect(bindings![0].bindings).toHaveLength(3);
    expect((await session.execute(createWorkbookConditionalFormatCommand(before, {
      ranges: rule.ranges, condition: rule.condition, format: {...rule.format, italic: true},
    }, rule.id))).status).toBe("committed");
    const after = session.snapshot();
    expect(after.workbook.document().sheets[sheetId].conditionalFormats![0].formulaBindings).toEqual(bindings);
    // A5 retains =B2>5 after the move; uniform fallback =B5>5 would be false.
    expect([0, 2, 4].map(row => after.workbook.format(sheetId, {row, col: 0}).format?.italic)).toEqual([true, true, true]);
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {session.dispose();}
});

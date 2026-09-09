import {expect, it} from "vitest";
import {loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookDataValidationReadModel, createWorkbookDataValidationCommand} from "../workbook-data-validation";

it.each([[false, false], [false, true], [true, false], [true, true]])("projects moved validation formulas and preserves programs on message edits (custom: %s, cross-sheet: %s)", async (custom, crossSheet) => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), sourceSheetId = "sheet-1", targetSheetId = crossSheet ? "sheet-2" : sourceSheetId;
  try {
    if (crossSheet) await session.execute({kind: "sheet.create", name: "Target"});
    await session.execute({kind: "name.setFormula", name: "Limit", sheetId: sourceSheetId, baseCell: {row: 0, col: 0}, refersTo: "=5"});
    await session.execute({kind: "cells.editMany", sheetId: sourceSheetId, writes: [
      {row: 0, col: 0, input: "15"}, {row: 1, col: 0, input: "25"}, {row: 0, col: 1, input: "10"}, {row: 1, col: 1, input: "20"},
    ]});
    await session.execute({kind: "dataValidation.create", sheetId: sourceSheetId, definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: 1, col: 0}}], allowBlank: false, invalidBehavior: "reject",
      condition: custom ? {kind: "customFormula", formula: "=A1>Limit", formulaAnchor: {row: 0, col: 0}}
        : {kind: "number", mode: "decimal", operator: "equal", operand: {kind: "formula", formula: "=B1+Limit"}, formulaAnchor: {row: 0, col: 0}},
    }});
    await session.execute({kind: "sheet.spliceAxis", sheetId: sourceSheetId, axis: "row", operation: "insert", index: 0, count: 1});
    await session.execute({kind: "name.rename", name: "Limit", newName: "Threshold"});
    expect((await session.execute({kind: "range.move", sourceSheetId,
      sourceRange: {start: {row: 1, col: 0}, end: {row: 2, col: 1}}, targetSheetId, targetStart: {row: 3, col: 3}})).status).toBe("committed");
    session.select(targetSheetId, {activeCell: {row: 3, col: 3}, ranges: [{start: {row: 3, col: 3}, end: {row: 4, col: 3}}]});
    const before = session.snapshot(), rule = getWorkbookDataValidationReadModel(before).activeRule!;
    expect(rule.condition).toMatchObject(custom ? {formula: "=D4>Threshold", formulaAnchor: {row: 3, col: 3}}
      : {operand: {kind: "formula", formula: "=E4+Threshold"}, formulaAnchor: {row: 3, col: 3}});
    expect((await session.execute(createWorkbookDataValidationCommand(before, {
      ranges: rule.ranges, condition: rule.condition, allowBlank: rule.allowBlank, invalidBehavior: rule.invalidBehavior,
      inputMessage: {message: "Moved rule"},
    }, rule.id))).status).toBe("committed");
    const after = session.snapshot().workbook.document();
    expect(after.sheets[targetSheetId].dataValidationRules!.find(entry => entry.id === rule.id)!.formulaBindings)
      .toEqual(before.workbook.document().sheets[targetSheetId].dataValidationRules!.find(entry => entry.id === rule.id)!.formulaBindings);
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
    await session.execute({kind: "cells.edit", sheetId: targetSheetId, row: 3, col: 4, input: "11"});
    expect((await session.execute({kind: "cells.edit", sheetId: targetSheetId, row: 3, col: 3, input: custom ? "6" : "16"})).status).toBe("committed");
    expect((await session.execute({kind: "cells.edit", sheetId: targetSheetId, row: 3, col: 3, input: custom ? "3" : "15"})).status).toBe("rejected");
    const document = JSON.parse(JSON.stringify(session.snapshot().workbook.document()));
    const loaded = loadWorkbookRuntime(document, {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error("Expected moved rule reload");
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(document);
      await loaded.runtime.execute({kind: "cells.write", sheetId: targetSheetId, writes: [{row: 3, col: 4, input: "12"}]});
      expect((await loaded.runtime.execute({kind: "cells.write", sheetId: targetSheetId,
        writes: [{row: 3, col: 3, input: custom ? "7" : "17"}]})).status).toBe("committed");
      expect((await loaded.runtime.execute({kind: "cells.write", sheetId: targetSheetId,
        writes: [{row: 3, col: 3, input: custom ? "3" : "16"}]})).status).toBe("rejected");
    } finally {loaded.runtime.dispose();}
  } finally {session.dispose();}
});

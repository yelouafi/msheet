import {expect, it} from "vitest";
import {loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookDataValidationReadModel, createWorkbookDataValidationCommand} from "../workbook-data-validation";

it.each([[false, false], [false, true], [true, false], [true, true]])("projects copied validation formulas and preserves programs on message edits (custom: %s, cross-sheet: %s)", async (custom, crossSheet) => {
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
    expect((await session.execute({kind: "range.copy", sourceSheetId,
      sourceRange: {start: {row: 1, col: 0}, end: {row: 2, col: 1}}, targetSheetId, targetStart: {row: 3, col: 3}})).status).toBe("committed");
    session.select(targetSheetId, {activeCell: {row: 3, col: 3}, ranges: [{start: {row: 3, col: 3}, end: {row: 4, col: 3}}]});
    const before = session.snapshot(), rule = getWorkbookDataValidationReadModel(before).activeRule!;
    expect(rule.condition).toMatchObject(custom ? {formula: "=D4>Threshold", formulaAnchor: {row: 3, col: 3}}
      : {operand: {kind: "formula", formula: "=E4+Threshold"}, formulaAnchor: {row: 3, col: 3}});
    expect((await session.execute(createWorkbookDataValidationCommand(before, {
      ranges: rule.ranges, condition: rule.condition, allowBlank: rule.allowBlank, invalidBehavior: rule.invalidBehavior,
      inputMessage: {message: "Copied rule"},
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
    if (loaded.status !== "loaded") throw new Error("Expected copied rule reload");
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

it("uses the copied sheet namespace in bound validation formulas", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  try {
    await session.execute({kind: "sheet.rename", sheetId: "sheet-1", name: "Data"});
    await session.execute({kind: "cells.edit", sheetId: "sheet-1", row: 0, col: 0, input: "10"});
    await session.execute({kind: "dataValidation.create", sheetId: "sheet-1", definition: {
      ranges: [{start: {row: 0, col: 1}, end: {row: 0, col: 1}}], allowBlank: false, invalidBehavior: "reject",
      condition: {kind: "number", mode: "decimal", operator: "equal", operand: {kind: "formula", formula: "=Data!A1"}, formulaAnchor: {row: 0, col: 1}},
    }});
    await session.execute({kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "row", operation: "insert", index: 0, count: 1});
    expect((await session.execute({kind: "sheet.duplicate", sheetId: "sheet-1", beforeSheetId: null})).status).toBe("committed");
    session.select("sheet-2", {activeCell: {row: 1, col: 1}, ranges: [{start: {row: 1, col: 1}, end: {row: 1, col: 1}}]});
    const rule = getWorkbookDataValidationReadModel(session.snapshot()).activeRule!;
    expect(rule.condition).toMatchObject({operand: {kind: "formula", formula: "='Data (2)'!A2"}});
    await session.execute({kind: "cells.edit", sheetId: "sheet-1", row: 1, col: 0, input: "0"});
    expect((await session.execute({kind: "cells.edit", sheetId: "sheet-2", row: 1, col: 1, input: "10"})).status).toBe("committed");
    expect((await session.execute({kind: "cells.edit", sheetId: "sheet-2", row: 1, col: 1, input: "0"})).status).toBe("rejected");
  } finally {session.dispose();}
});

it.each(["tiled", "transpose", "regions"] as const)("keeps one editable validation owner after %s paste", async mode => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), sheetId = "sheet-1";
  try {
    await session.execute({kind: "name.setFormula", name: "Limit", sheetId, baseCell: {row: 0, col: 0}, refersTo: "=5"});
    await session.execute({kind: "cells.editMany", sheetId, writes: [{row: 0, col: 0, input: "10"}, {row: 1, col: 0, input: "20"}, {row: 2, col: 0, input: "30"}]});
    await session.execute({kind: "dataValidation.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 0}}], allowBlank: false, invalidBehavior: "reject",
      condition: {kind: "customFormula", formula: "=A1>Limit", formulaAnchor: {row: 0, col: 0}},
    }});
    await session.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 0, count: 1});
    await session.execute({kind: "name.rename", name: "Limit", newName: "Threshold"});
    const sourceRanges = mode === "regions" ? [1, 3].map(row => ({start: {row, col: 0}, end: {row, col: 0}}))
      : [{start: {row: 1, col: 0}, end: {row: 2, col: 0}}];
    session.select(sheetId, {activeCell: sourceRanges[0].start, ranges: sourceRanges}); session.copySelection();
    const range = {start: {row: 5, col: 3}, end: {row: mode === "transpose" ? 5 : mode === "regions" ? 7 : 8, col: mode === "transpose" ? 4 : 3}};
    session.select(sheetId, {activeCell: range.start, ranges: [range]});
    const original = session.snapshot().workbook.document();
    const result = mode === "regions" ? await session.pasteClipboard()
      : await session.pasteSpecial({mode: "validation", operation: "none", transpose: mode === "transpose", skipBlanks: false});
    expect(result.status).toBe("committed");
    const before = session.snapshot(), rules = getWorkbookDataValidationReadModel(before).rules;
    expect(rules).toHaveLength(1);
    const rule = rules[0];
    expect(rule.condition).toMatchObject({formula: "=D6>Threshold", formulaAnchor: {row: 5, col: 3}});
    const pasted = before.workbook.document();
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(original);
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(pasted);
    expect((await session.execute(createWorkbookDataValidationCommand(session.snapshot(), {
      ranges: rule.ranges, condition: rule.condition, allowBlank: rule.allowBlank, invalidBehavior: rule.invalidBehavior,
      inputMessage: {message: "Pasted validation"},
    }, rule.id))).status).toBe("committed");
    expect(session.snapshot().workbook.document().sheets[sheetId].dataValidationRules!.find(entry => entry.id === rule.id)!.formulaBindings)
      .toEqual(pasted.sheets[sheetId].dataValidationRules!.find(entry => entry.id === rule.id)!.formulaBindings);
    const points = mode === "transpose" ? [{row: 5, col: 3}, {row: 5, col: 4}]
      : (mode === "regions" ? [5, 7] : [5, 6, 7, 8]).map(row => ({row, col: 3}));
    for (const point of points) {
      expect((await session.execute({kind: "cells.edit", sheetId, ...point, input: "6"})).status).toBe("committed");
      expect((await session.execute({kind: "cells.edit", sheetId, ...point, input: "3"})).status).toBe("rejected");
    }
  } finally {session.dispose();}
});

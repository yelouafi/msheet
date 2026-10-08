import {loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookDataValidationReadModel, createWorkbookDataValidationCommand} from "../workbook-data-validation";

it.each([false, true])("edits validation messages without resetting nonuniform formula programs (custom: %s)", async custom => {
  const session = createWorkbookSession({rows: 20, cols: 8}, () => {}), sheetId = "sheet-1";
  try {
    await session.execute({kind: "name.setFormula", name: "Limit", sheetId, baseCell: {row: 0, col: 0}, refersTo: "=5"});
    await session.execute({kind: "cells.editMany", sheetId, writes: [{row: 1, col: 1, input: "10"}, {row: 2, col: 1, input: "20"}]});
    expect((await session.execute({kind: "dataValidation.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 0}}], allowBlank: false, invalidBehavior: "reject",
      condition: custom ? {kind: "customFormula", formula: "=B2>Limit", formulaAnchor: {row: 0, col: 0}}
        : {kind: "number", mode: "decimal", operator: "equal", operand: {kind: "formula", formula: "=B2+Limit"}, formulaAnchor: {row: 0, col: 0}},
    }})).status).toBe("committed");
    await session.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 1, count: 1});
    await session.execute({kind: "name.rename", name: "Limit", newName: "Threshold"});
    const before = session.snapshot(), rule = getWorkbookDataValidationReadModel(before).activeRule!;
    expect(rule.condition).toMatchObject(custom ? {formula: "=B3>Threshold"} : {operand: {kind: "formula", formula: "=B3+Threshold"}});
    const result = await session.execute(createWorkbookDataValidationCommand(before, {
      ranges: rule.ranges, condition: rule.condition, allowBlank: rule.allowBlank, invalidBehavior: rule.invalidBehavior,
      inputMessage: {title: "Checked", message: "Use the source value"},
    }, rule.id));
    expect(result.status).toBe("committed");
    const after = session.snapshot().workbook.document();
    expect(after.sheets[sheetId].dataValidationRules![0].formulaBindings)
      .toEqual(before.workbook.document().sheets[sheetId].dataValidationRules![0].formulaBindings);
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
    expect((await session.execute({kind: "cells.edit", sheetId, row: 2, col: 0, input: "25"})).status).toBe("committed");
    if (!custom) expect((await session.execute({kind: "cells.edit", sheetId, row: 2, col: 0, input: "5"})).status).toBe("rejected");
    await session.execute({kind: "cells.edit", sheetId, row: 3, col: 1, input: "0"});
    expect((await session.execute({kind: "cells.edit", sheetId, row: 2, col: 0, input: "26"})).status).toBe("rejected");
  } finally {session.dispose();}
});

it("keeps coincident deleted-reference operands distinct across editing and reload", async () => {
  const session = createWorkbookSession({rows: 20, cols: 8}, () => {}), sheetId = "sheet-1";
  try {
    await session.execute({kind: "cells.editMany", sheetId, writes: [{row: 4, col: 0, input: "0"}, {row: 5, col: 0, input: "10"}]});
    await session.execute({kind: "dataValidation.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 2}, end: {row: 4, col: 2}}], allowBlank: false, invalidBehavior: "reject",
      condition: {kind: "number", mode: "decimal", operator: "between", operand: {kind: "formula", formula: "=A2"},
        operand2: {kind: "formula", formula: "=A3"}, formulaAnchor: {row: 0, col: 2}},
    }});
    expect((await session.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "delete", index: 1, count: 2})).status).toBe("committed");
    session.select(sheetId, {activeCell: {row: 0, col: 2}, ranges: [{start: {row: 0, col: 2}, end: {row: 0, col: 2}}]});
    const before = session.snapshot(), rule = getWorkbookDataValidationReadModel(before).activeRule!;
    expect(rule.condition).toMatchObject({operand: {kind: "formula", formula: "=#REF!"}, operand2: {kind: "formula", formula: "=(#REF!)"}});
    expect((await session.execute(createWorkbookDataValidationCommand(before, {
      ranges: rule.ranges, condition: rule.condition, allowBlank: rule.allowBlank, invalidBehavior: rule.invalidBehavior,
      inputMessage: {message: "Between the source values"},
    }, rule.id))).status).toBe("committed");
    expect(session.snapshot().workbook.document().sheets[sheetId].dataValidationRules![0].formulaBindings)
      .toEqual(before.workbook.document().sheets[sheetId].dataValidationRules![0].formulaBindings);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(session.snapshot().workbook.document())), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error("Expected reload");
    try {
      expect((await loaded.runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 2, input: "5"}]})).status).toBe("committed");
      expect((await loaded.runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 2, input: "11"}]})).status).toBe("rejected");
      expect((await loaded.runtime.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 0, count: 1})).status).toBe("committed");
      expect((await loaded.runtime.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 2, input: "6"}]})).status).toBe("committed");
      expect((await loaded.runtime.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 2, input: "11"}]})).status).toBe("rejected");
    } finally {loaded.runtime.dispose();}
  } finally {session.dispose();}
});

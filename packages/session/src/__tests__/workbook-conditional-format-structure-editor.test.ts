import {presentCellFormat} from "@msheet/core/cell-format";
import {expect, it} from "vitest";
import {loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookConditionalFormatReadModel, createWorkbookConditionalFormatCommand} from "../workbook-conditional-format";

it("shows projected conditional formulas and preserves split reference programs during a style-only edit", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), sheetId = "sheet-1";
  try {
    await session.execute({kind: "cells.editMany", sheetId, writes: [
      {row: 1, col: 1, input: "10"}, {row: 2, col: 1, input: "0"}, {row: 3, col: 1, input: "10"},
    ]});
    await session.execute({kind: "conditionalFormat.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 0}}],
      condition: {type: "formula", formula: "=B2>5"}, format: {bgColor: "#ff0000"},
    }});
    for (const index of [2, 0]) expect((await session.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index, count: 1})).status).toBe("committed");
    const before = session.snapshot(), model = getWorkbookConditionalFormatReadModel(before), rule = model.rules[0].rule;
    expect(rule.ranges).toEqual([{start: {row: 1, col: 0}, end: {row: 4, col: 0}}]);
    expect(rule.condition).toEqual({type: "formula", formula: "=B3>5"});
    const range = rule.ranges[0];
    const colors = before.workbook.formats(sheetId, range).map(entry => presentCellFormat(entry.format)?.bgColor);
    // The inserted row inherits a translated formula from its preceding row.
    expect(colors).toEqual(["#ff0000", undefined, "#ff0000", "#ff0000"]);
    const authored = before.workbook.document().sheets[sheetId].conditionalFormats![0];
    expect(authored.formulaBindings![0].bindings.length).toBeGreaterThan(1);
    const command = createWorkbookConditionalFormatCommand(before, {
      ranges: rule.ranges, condition: rule.condition, format: {...rule.format, bold: true},
    }, rule.id);
    expect((await session.execute(command)).status).toBe("committed");
    expect(session.snapshot().workbook.formats(sheetId, range).map(entry => presentCellFormat(entry.format)?.bgColor)).toEqual(colors);
    expect(getWorkbookConditionalFormatReadModel(session.snapshot()).rules[0].rule.condition).toEqual(rule.condition);
    const after = session.snapshot().workbook.document();
    expect(after.sheets[sheetId].conditionalFormats![0].formulaBindings).toEqual(authored.formulaBindings);
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
  } finally {session.dispose();}
});

it("keeps distinct operand programs when deleted references coincide at the displayed anchor", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), sheetId = "sheet-1";
  try {
    await session.execute({kind: "cells.editMany", sheetId, writes: [
      {row: 3, col: 2, input: "5"}, {row: 4, col: 0, input: "0"}, {row: 5, col: 0, input: "10"},
    ]});
    await session.execute({kind: "conditionalFormat.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 2}, end: {row: 4, col: 2}}],
      condition: {type: "cellValue", operator: "between", value: {kind: "formula", formula: "=A2"},
        value2: {kind: "formula", formula: "=A3"}}, format: {bold: true},
    }});
    expect((await session.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "delete", index: 1, count: 2})).status).toBe("committed");
    const before = session.snapshot(), rule = getWorkbookConditionalFormatReadModel(before).rules[0].rule;
    expect(rule.condition).toEqual({type: "cellValue", operator: "between",
      value: {kind: "formula", formula: "=#REF!"}, value2: {kind: "formula", formula: "=(#REF!)"}});
    const range = {start: {row: 1, col: 2}, end: {row: 1, col: 2}};
    expect(presentCellFormat(before.workbook.formats(sheetId, range)[0].format)?.bold).toBe(true);
    expect((await session.execute(createWorkbookConditionalFormatCommand(before, {
      ranges: rule.ranges, condition: rule.condition, format: {...rule.format, italic: true},
    }, rule.id))).status).toBe("committed");
    expect(presentCellFormat(session.snapshot().workbook.formats(sheetId, range)[0].format)).toMatchObject({bold: true, italic: true});
    expect(session.snapshot().workbook.document().sheets[sheetId].conditionalFormats![0].formulaBindings).toHaveLength(2);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(session.snapshot().workbook.document())), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error("Expected conditional-format programs to survive reload");
    try {
      expect(presentCellFormat(loaded.runtime.snapshot().formats(sheetId, range)[0].format)).toMatchObject({bold: true, italic: true});
      expect((await loaded.runtime.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 0, count: 1})).status).toBe("committed");
      expect(loaded.runtime.snapshot().sheet(sheetId).conditionalFormats?.[0].condition).toEqual(rule.condition);
      expect(presentCellFormat(loaded.runtime.snapshot().formats(sheetId, {start: {row: 2, col: 2}, end: {row: 2, col: 2}})[0].format))
        .toMatchObject({bold: true, italic: true});
    } finally {loaded.runtime.dispose();}
  } finally {session.dispose();}
});

it("uses the projected formula for newly covered cells and resets programs for an edited operand", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), sheetId = "sheet-1";
  try {
    await session.execute({kind: "cells.editMany", sheetId, writes: [
      {row: 1, col: 1, input: "10"}, {row: 2, col: 1, input: "0"}, {row: 3, col: 1, input: "10"},
    ]});
    await session.execute({kind: "conditionalFormat.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}],
      condition: {type: "formula", formula: "=B2>5"}, format: {bold: true},
    }});
    await session.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 0, count: 1});
    const rule = getWorkbookConditionalFormatReadModel(session.snapshot()).rules[0].rule;
    const ranges = [{start: {row: 1, col: 0}, end: {row: 3, col: 0}}];
    expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {
      ranges, condition: rule.condition, format: rule.format,
    }, rule.id))).status).toBe("committed");
    expect(session.snapshot().workbook.formats(sheetId, ranges[0]).map(entry => entry.format?.bold)).toEqual([true, undefined, true]);
    expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {
      ranges, condition: {type: "formula", formula: "=B3<5"}, format: rule.format,
    }, rule.id))).status).toBe("committed");
    expect(session.snapshot().workbook.formats(sheetId, ranges[0]).map(entry => entry.format?.bold)).toEqual([undefined, true, undefined]);
  } finally {session.dispose();}
});

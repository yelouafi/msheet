import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Must use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Must use current session");});
import {createWorkbookSession, loadWorkbookSession, type WorkbookSessionCommand} from "../runtime";

it.each(["Input Data", "O'Brien Data"])("rewrites sheet-qualified formulas, names and rules with exact history and reload: %s", async name => {
  const session = createWorkbookSession({rows: 15, cols: 10}, error => {throw error;});
  const report = "sheet-1", source = "sheet-2", cell = {row: 0, col: 0};
  const execute = async (command: WorkbookSessionCommand) => expect(await session.execute(command)).toMatchObject({status: "committed"});
  try {
    await execute({kind: "sheet.create", name: "Inputs"});
    await execute({kind: "cells.write", sheetId: source, writes: [{...cell, input: "10"}]});
    await execute({kind: "cells.write", sheetId: report, writes: [{...cell, input: "=Inputs!A1"}]});
    await execute({kind: "name.setFormula", name: "CrossSheet", sheetId: report, baseCell: cell, refersTo: "=Inputs!A1"});
    await execute({kind: "name.setRange", name: "InputCell", sheetId: source, start: cell, end: cell});
    await execute({kind: "conditionalFormat.create", sheetId: report, definition: {
      condition: {type: "formula", formula: "=Inputs!A1>0"}, format: {bgColor: "#abcdef"},
      ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}],
    }});
    await execute({kind: "dataValidation.create", sheetId: report, definition: {
      allowBlank: false, invalidBehavior: "reject", ranges: [{start: {row: 2, col: 0}, end: {row: 2, col: 0}}],
      condition: {kind: "customFormula", formula: "=Inputs!A1>0", formulaAnchor: {row: 2, col: 0}},
    }});
    const merge = {start: {row: 1, col: 0}, end: {row: 2, col: 1}};
    await execute({kind: "cells.merge", sheetId: source, range: merge, mode: "all", coveredContent: "reject"});
    const before = session.snapshot();
    await execute({kind: "sheet.rename", sheetId: source, name});
    const after = session.snapshot(), document = after.workbook.document(), formula = `='${name.replaceAll("'", "''")}'!A1`;
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    expect(after.workbook.sheet(source).name).toBe(name);
    expect(after.workbook.cell(report, cell)).toMatchObject({input: formula, value: {kind: "number", value: 10}});
    expect(document.sheets[report].conditionalFormats![0].condition).toEqual({type: "formula", formula: `${formula}>0`});
    expect(document.sheets[report].dataValidationRules![0].condition).toEqual({kind: "customFormula", formula: `${formula}>0`, formulaAnchor: {row: 2, col: 0}});
    expect(Object.values(document.namedRanges).find(entry => entry.name === "CrossSheet")).toMatchObject({refersTo: formula});
    expect(Object.values(document.namedRanges).find(entry => entry.name === "InputCell"))
      .toEqual(Object.values(before.workbook.document().namedRanges).find(entry => entry.name === "InputCell"));
    expect(document.sheets[source].merges).toEqual(before.workbook.document().sheets[source].merges);
    expect(after.workbook.formats(report, {start: {row: 1, col: 0}, end: {row: 1, col: 0}})[0]?.format?.bgColor).toBe("#abcdef");
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(document);
    const loaded = loadWorkbookSession(document, {}, error => {throw error;});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(loaded.session.snapshot().workbook.document()).toEqual(document);
      expect(loaded.session.snapshot().workbook.cell(report, cell)?.value).toEqual({kind: "number", value: 10});
      expect(await loaded.session.execute({kind: "cells.edit", sheetId: source, ...cell, input: "0"})).toMatchObject({status: "committed"});
      expect(await loaded.session.execute({kind: "cells.edit", sheetId: report, row: 2, col: 0, input: "invalid"})).toMatchObject({status: "rejected", code: "dataValidation"});
    } finally {loaded.session.dispose();}
  } finally {session.dispose();}
});

it("preserves an open formula draft and rejects its stale commit after an intervening rename", async () => {
  const session = createWorkbookSession({rows: 10, cols: 8}, error => {throw error;});
  try {
    expect(await session.execute({kind: "sheet.create", name: "Inputs"})).toMatchObject({status: "committed"});
    session.beginEdit("=Inputs!A1+1");
    const draft = session.snapshot().editing;
    expect(await session.execute({kind: "sheet.rename", sheetId: "sheet-2", name: "Input Data"})).toMatchObject({status: "committed"});
    const renamed = session.snapshot();
    expect(renamed.editing).toEqual(draft);
    expect(await session.commitEdit()).toMatchObject({status: "rejected", code: "staleRevision"});
    expect(session.snapshot().editing).toMatchObject({input: "=Inputs!A1+1", status: "editing", rejectionCode: "staleRevision"});
    expect(session.snapshot().workbook.document()).toEqual(renamed.workbook.document());
    expect(session.snapshot().history).toEqual(renamed.history);
  } finally {session.dispose();}
});

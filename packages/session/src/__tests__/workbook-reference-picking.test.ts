import { expect, it } from "vitest";
import { createWorkbookSession } from "../workbook-session";
import { getWorkbookFormulaAssistReadModel } from "../workbook-formula-assist";
import { FULL_PRESET_FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";
const sheetId = "sheet-1";
it("picks whole headers, extends their axis with keyboard input, and resets anchors when switching reference kinds", async () => {
  const session = createWorkbookSession({rows: 10, cols: 30}, () => {});
  session.beginEdit("=SUM("); const before = session.snapshot();
  await session.selectHeader(sheetId, {kind: "column", index: 26});
  expect(session.snapshot().editing?.input).toBe("=SUM(AA1:AA10");
  await session.selectHeader(sheetId, {kind: "column", index: 28}, true);
  expect(session.snapshot().editing?.input).toBe("=SUM(AA1:AC10");
  session.moveFormulaReference("right", true);
  expect(session.snapshot().editing?.input).toBe("=SUM(AA1:AD10");
  await session.selectHeader(sheetId, {kind: "row", index: 4}, true);
  expect(session.snapshot().editing?.input).toBe("=SUM(A5:AD5");
  await session.selectHeader(sheetId, {kind: "row", index: 2}, true);
  expect(session.snapshot().editing?.input).toBe("=SUM(A5:AD3");
  session.pickFormulaReference(sheetId, {row: 1, col: 1}, true);
  expect(session.snapshot().editing?.input).toBe("=SUM(B2");
  expect(session.snapshot().editing?.reference?.axis).toBeUndefined();
  expect(session.snapshot().workbook).toBe(before.workbook);
  expect(session.snapshot().history).toBe(before.history);
  expect(before.editing?.input).toBe("=SUM("); session.dispose();
});

it("quotes cross-sheet whole-axis references and does not replace them with names or merged-cell anchors", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10, formulaFunctionPacks: FULL_PRESET_FORMULA_FUNCTION_PACKS}, () => {});
  await session.createSheet("O'Brien Data"); const target = session.snapshot().activeSheetId;
  await session.execute({kind: "cells.merge", sheetId: target, range: {start: {row: 0, col: 0}, end: {row: 0, col: 2}}, mode: "all", coveredContent: "reject"});
  await session.execute({kind: "cells.write", sheetId: target, writes: [{row: 1, col: 1, input: "7"}]});
  session.activateSheet(sheetId); session.beginEdit("=SUM(");
  await session.selectHeader(target, {kind: "column", index: 1});
  expect(session.snapshot().editing?.input).toBe("=SUM('O''Brien Data'!B1:B10");
  const before = session.snapshot();
  await expect(session.selectHeader(target, {kind: "column", index: 99})).rejects.toThrow();
  expect(session.snapshot()).toBe(before);
  session.insertEditText(")");
  expect((await session.commitEdit())?.status).toBe("committed");
  expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.value).toEqual({kind: "number", value: 7});
  session.dispose();
});
it("replaces a picked span as its range extends and keeps the draft outside history", () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {}); session.beginEdit("=SUM()"); session.setEditSelection(5, 5);
  const before = session.snapshot();
  expect(session.pickFormulaReference(sheetId, {row: 1, col: 1})).toBe(true);
  expect(session.snapshot().editing?.input).toBe("=SUM(B2)");
  expect(session.pickFormulaReference(sheetId, {row: 3, col: 2}, true)).toBe(true);
  expect(session.snapshot().editing?.input).toBe("=SUM(B2:C4)");
  expect(session.pickFormulaReference(sheetId, {row: 4, col: 4})).toBe(true);
  expect(session.snapshot().editing?.input).toBe("=SUM(E5)");
  expect(getWorkbookFormulaAssistReadModel(session.snapshot()).status).toBe("inactive");
  expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toBe(before.history);
  session.insertEditText("+1"); expect(session.snapshot().editing).toMatchObject({input: "=SUM(E5+1)", reference: null});
  session.dispose();
});
it("qualifies cross-sheet references and prefers matching names", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.createSheet("O'Brien Data"); const target = session.snapshot().activeSheetId; session.activateSheet(sheetId);
  session.beginEdit("="); session.pickFormulaReference(target, {row: 1, col: 2});
  expect(session.snapshot().editing?.input).toBe("='O''Brien Data'!C2");
  expect(session.snapshot().editing?.sheetId).toBe(sheetId);
  session.cancelEdit(); await session.execute({kind: "name.setRange", name: "Sales", sheetId: target, start: {row: 1, col: 2}});
  session.beginEdit("="); session.pickFormulaReference(target, {row: 1, col: 2});
  expect(session.snapshot().editing?.input).toBe("=Sales"); session.dispose();
});
it("resolves merged targets, rejects invalid picks atomically and clears reference state on caret movement", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "cells.merge", sheetId, range: {start: {row: 1, col: 1}, end: {row: 2, col: 2}}, mode: "all", coveredContent: "reject"});
  session.beginEdit("="); session.pickFormulaReference(sheetId, {row: 2, col: 2});
  expect(session.snapshot().editing?.input).toBe("=B2"); const before = session.snapshot();
  expect(session.pickFormulaReference("missing", {row: 0, col: 0})).toBe(false);
  expect(session.pickFormulaReference(sheetId, {row: 99, col: 0})).toBe(false); expect(session.snapshot()).toBe(before);
  session.setEditSelection(1, 1); expect(session.snapshot().editing?.reference).toBeNull();
  session.dispose();
});
it("preserves a newer picked reference when an older edit commits", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  session.beginEdit("=1"); const pending = session.commitEdit();
  expect(session.pickFormulaReference(sheetId, {row: 1, col: 0})).toBe(false);
  session.beginEdit("="); session.pickFormulaReference(sheetId, {row: 1, col: 0}); await pending;
  expect(session.snapshot().editing?.input).toBe("=A2");
  session.finishFormulaReference(); expect(session.snapshot().editing?.reference).toBeNull(); session.dispose();
});

it("uses structured references for a picked table column", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Amount"}]});
  await session.execute({kind: "table.create", sheetId, name: "Sales", start: {row: 0, col: 0}, end: {row: 2, col: 1}});
  session.goTo("F6"); session.beginEdit("=SUM(");
  session.pickFormulaReference(sheetId, {row: 1, col: 0});
  session.pickFormulaReference(sheetId, {row: 2, col: 0}, true);
  expect(session.snapshot().editing?.input).toBe("=SUM(Sales[Amount]");
  session.dispose();
});

it("moves and extends keyboard references without moving the edited cell", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 1, hidden: true}]});
  session.beginEdit("=1+"); const before = session.snapshot();
  expect(session.moveFormulaReference("down")).toBe(true);
  expect(session.snapshot().editing?.input).toBe("=1+A3");
  session.moveFormulaReference("right", true); expect(session.snapshot().editing?.input).toBe("=1+A3:B3");
  session.moveFormulaReference("left", true); expect(session.snapshot().editing?.input).toBe("=1+A3");
  expect(session.snapshot().selection).toBe(before.selection); expect(session.snapshot().history).toBe(before.history);
  session.dispose();
});
it("leaves arrows with text editing inside strings, structured references and ordinary text", () => {
  const session = createWorkbookSession({}, () => {});
  for (const input of ['="unfinished(', "='Sheet(", '=Table[Column(', "=123", "plain+", '=IF("a""b(', "=1+"]) {
    session.beginEdit(input); const before = session.snapshot();
    if (input === "=1+") { expect(session.canPickFormulaReference()).toBe(true); continue; }
    expect(session.canPickFormulaReference()).toBe(false);
    expect(session.moveFormulaReference("right")).toBe(false); expect(session.snapshot()).toBe(before);
  }
  session.setEditSelection(1, 1); expect(session.canPickFormulaReference()).toBe(false);
  session.dispose();
});
it("uses the localized separator and the current picked sheet for subsequent arrows", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.createSheet("Other Sheet"); const other = session.snapshot().activeSheetId; session.activateSheet(sheetId);
  await session.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR", functionLanguage: "fr", decimalSeparator: ","}});
  session.beginEdit("=SOMME(1;"); expect(session.canPickFormulaReference()).toBe(true);
  session.pickFormulaReference(other, {row: 1, col: 1}); session.moveFormulaReference("down", true);
  expect(session.snapshot().editing?.input).toBe("=SOMME(1;'Other Sheet'!B2:B3");
  expect(session.snapshot().editing?.sheetId).toBe(sheetId); session.dispose();
});

it("picks Pivot values semantically and switches to a normal reference when extending a range", async () => {
  const { FORMULA_FUNCTION_PACK } = await import("@msheet/formula-pack-reference");
  const session = createWorkbookSession({rows: 20, cols: 10, formulaFunctionPacks: [FORMULA_FUNCTION_PACK]}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "Region"}, {row: 0, col: 1, input: "Sales"},
    {row: 1, col: 0, input: "North"}, {row: 1, col: 1, input: "10"},
  ]});
  expect((await session.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 0, col: 4},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, fieldIds: ["region", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: [{id: "total", sourceFieldId: "sales", caption: "Total Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
  session.beginEdit("=");
  expect(session.pickFormulaReference(sheetId, {row: 1, col: 5})).toBe(true);
  expect(session.snapshot().editing?.input).toBe('=GETPIVOTDATA("Total Sales",$E$1,"Region","North")');
  session.pickFormulaReference(sheetId, {row: 2, col: 5}, true);
  expect(session.snapshot().editing?.input).toBe("=F2:F3");
  session.pickFormulaReference(sheetId, {row: 1, col: 5}, true);
  expect(session.snapshot().editing?.input).toBe('=GETPIVOTDATA("Total Sales",$E$1,"Region","North")');
  session.dispose();
});

it("allows reference picking after a doubled-quote string and refuses it inside one", () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  try {
    session.beginEdit('="a""b"&');
    expect(session.canPickFormulaReference()).toBe(true);
    expect(session.pickFormulaReference(sheetId, {row: 1, col: 1})).toBe(true);
    expect(session.snapshot().editing?.input).toBe('="a""b"&B2');
    session.cancelEdit();
    session.beginEdit('="a""b');
    const inside = session.snapshot();
    expect(session.canPickFormulaReference()).toBe(false);
    expect(session.moveFormulaReference("right")).toBe(false);
    expect(session.snapshot()).toBe(inside);
    expect(session.snapshot().editing?.input).toBe('="a""b');
  } finally {session.dispose();}
});

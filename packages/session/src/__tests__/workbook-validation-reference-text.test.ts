import {afterEach, expect, it} from "vitest";
import {createWorkbookSession, type WorkbookSession} from "../workbook-session";
import {createWorkbookDataValidationEditor} from "../workbook-data-validation-editor";
const id = "sheet-1", sessions: WorkbookSession[] = [];
const area = (row: number, col = 0, last = row) => ({start: {row, col}, end: {row: last, col}});
afterEach(() => {for (const session of sessions.splice(0)) session.dispose();});
function fixture(cols = 10) {const session = createWorkbookSession({rows: 20, cols}, () => {}); sessions.push(session); return session;}
async function seed(session: WorkbookSession, formula = "=H1:H3") {
  expect((await session.execute({kind: "cells.write", sheetId: id, writes: ["a", "b", "c", "d", "e"].map((input, row) => ({row, col: 7, input}))})).status).toBe("committed");
  expect((await session.execute({kind: "dataValidation.create", sheetId: id, definition: {ranges: [area(0, 0, 2)],
    condition: {kind: "list", source: {kind: "reference", formula}, formulaAnchor: {row: 0, col: 0}}, allowBlank: true, invalidBehavior: "reject"}})).status).toBe("committed");
}
it.each([false, true])("typed relative source uses target top-left with active A2=%s", async activeA2 => {
  const session = fixture();
  session.select(id, {activeCell: {row: activeA2 ? 1 : 0, col: 0}, ranges: [area(0, 0, 2)]});
  await session.execute({kind: "cells.write", sheetId: id, writes: [{row: 1, col: 7, input: "b"}, {row: 3, col: 7, input: "d"}]});
  const editor = createWorkbookDataValidationEditor(session);
  expect(await editor.dispatchCommand({kind: "applyListRule", source: editor.referenceSourceFromText(id, "H1:H3")!})).toEqual({ok: true, changed: true});
  const rules = session.snapshot().workbook.sheet(id).dataValidationRules;
  expect(rules).toHaveLength(1);
  expect(rules![0].condition).toEqual({kind: "list", source: {kind: "reference", formula: "=H1:H3"}, formulaAnchor: {row: 0, col: 0}});
  expect(session.snapshot().workbook.dataValidation(id, {row: 1, col: 0})?.list).toEqual({values: ["b", "d"]});
  editor.dispose();
});
it.each([
  ["$H1:H$3", "=$H1:H$3", "$H1:H$3"], ["h1:h3", "=H1:H3", "H1:H3"],
  [" =h1:h3 ", "=H1:H3", "H1:H3"], ["C:C", "=C:C", "C:C"], ["$c:$c", "=$C:$C", "$C:$C"],
  ["$5:$5", "=$5:$5", "$5:$5"], ["$C:C", "=$C:C", "$C:C"], ["5:$5", "=5:$5", "5:$5"],
  ["C1:C1048576", "=C1:C1048576", "C1:C1048576"], ["H$3:H1", "=H$3:H1", "H$3:H1"],
])("reference text round-trips %s without changing its span", async (input, formula, text) => {
  const session = fixture(), editor = createWorkbookDataValidationEditor(session);
  const source = editor.referenceSourceFromText(id, input);
  expect(source).toEqual({kind: "reference", formula});
  expect(await editor.dispatchCommand({kind: "applyListRule", source: source!})).toEqual({ok: true, changed: true});
  expect(editor.read()?.rules).toHaveLength(1);
  expect(editor.read()?.sourceRange).toEqual({sheetId: id, rangeText: text}); editor.dispose();
});
it("qualifies typed text with the selected sheet serializer", async () => {
  const session = fixture(), editor = createWorkbookDataValidationEditor(session);
  expect((await session.createSheet("My Data")).status).toBe("committed");
  expect(editor.referenceSourceFromText("sheet-2", "H1:H3")).toEqual({kind: "reference", formula: "='My Data'!H1:H3"}); editor.dispose();
});
it.each(["en-US", "fr-FR"])("rejects non-area text in %s without publishing", async locale => {
  const session = fixture(); await session.execute({kind: "workbook.setSettings", settings: {locale}});
  const editor = createWorkbookDataValidationEditor(session), before = session.snapshot().workbook;
  for (const text of ["SUM(H1:H3)", "Names", "H1:H3,J1", "H1:H3;J1", "Sheet2!H1:H3", "5", "Table1[Col]", "H1:H3 H2", "H1:H3:J5", "Sheet1:Sheet2!A1", "(H1:H3)"])
    expect(editor.referenceSourceFromText(id, text), text).toBeNull();
  expect(session.snapshot().workbook).toBe(before); expect(before.sheet(id).dataValidationRules).toHaveLength(0); editor.dispose();
});
it.each([false, true])("display and message-only save use actual list at A2 (bound=%s)", async bound => {
  const session = fixture(); await seed(session);
  if (bound) expect((await session.execute({kind: "range.shiftCells", sheetId: id, axis: "row", operation: "insert", range: area(1, 7)})).status).toBe("committed");
  await session.selectCell(id, {row: 1, col: 0});
  const editor = createWorkbookDataValidationEditor(session), text = bound ? "H3:H5" : "H2:H4";
  expect(editor.read()?.sourceRange).toEqual({sheetId: id, rangeText: text});
  expect(await editor.dispatchCommand({kind: "applyListRule", source: editor.referenceSourceFromText(id, text)!, errorMessage: {message: "Choose again"}})).toEqual({ok: true, changed: true});
  expect(session.snapshot().workbook.dataValidation(id, {row: 1, col: 0})?.list).toEqual({values: ["b", "c", "d"]});
  expect(session.snapshot().workbook.sheet(id).dataValidationRules).toHaveLength(2); editor.dispose();
});
it.each([false, true])("typing template at A2 replaces the displayed source (bound=%s)", async bound => {
  const session = fixture(); await seed(session);
  if (bound) await session.execute({kind: "range.shiftCells", sheetId: id, axis: "row", operation: "insert", range: area(1, 7)});
  await session.selectCell(id, {row: 1, col: 0}); const editor = createWorkbookDataValidationEditor(session);
  expect(await editor.dispatchCommand({kind: "applyListRule", source: editor.referenceSourceFromText(id, "H1:H3")!})).toEqual({ok: true, changed: true});
  expect(session.snapshot().workbook.sheet(id).dataValidationRules).toHaveLength(2);
  expect(session.snapshot().workbook.dataValidation(id, {row: 1, col: 0})?.list).toEqual({values: bound ? ["a", "b"] : ["a", "b", "c"]}); editor.dispose();
});
it("display uses target origin even with active A2", async () => {
  const session = fixture(); await seed(session);
  session.select(id, {activeCell: {row: 1, col: 0}, ranges: [area(0, 0, 2)]});
  const editor = createWorkbookDataValidationEditor(session);
  expect(editor.read()?.sourceRange).toEqual({sheetId: id, rangeText: "H1:H3"}); editor.dispose();
});
it.each([["=C:C", "C:C", "empty"], ["=C1:C1048576", "#REF!", "deletedRange"], ["=H1048575:H1048576", "#REF!", "deletedRange"]])("A2 display and unchanged save preserve grid-edge source %s", async (formula, text, error) => {
  const session = fixture(); await seed(session, formula); await session.selectCell(id, {row: 1, col: 0});
  const editor = createWorkbookDataValidationEditor(session);
  expect(editor.read()?.sourceRange).toEqual({sheetId: id, rangeText: text});
  expect(await editor.dispatchCommand({kind: "applyListRule", source: editor.referenceSourceFromText(id, text)!, errorMessage: {message: "Keep"}})).toEqual({ok: true, changed: true});
  const rules = session.snapshot().workbook.sheet(id).dataValidationRules; expect(rules).toHaveLength(2);
  expect(rules![1].condition).toEqual({kind: "list", source: {kind: "reference", formula}, formulaAnchor: {row: 0, col: 0}});
  expect(session.snapshot().workbook.dataValidation(id, {row: 1, col: 0})?.list).toEqual({values: [], error}); editor.dispose();
});
it("suggestion text uses the same absolute source text as a pick", async () => {
  const session = fixture();
  await session.execute({kind: "cells.write", sheetId: id, writes: [{row: 1, col: 5, input: "x"}, {row: 2, col: 5, input: "y"}]});
  session.select(id, {activeCell: {row: 1, col: 3}, ranges: [area(1, 3, 9)]});
  const editor = createWorkbookDataValidationEditor(session);
  expect(editor.read()?.listSuggestion).toEqual({sheetId: id, rangeText: "$F$2:$F$3"});
  expect(editor.sourceRangeFromPick({sheetId: id, ranges: [area(1, 5, 2)]})).toEqual({sheetId: id, rangeText: "$F$2:$F$3"}); editor.dispose();
});
it("typing the bound rule template resets its coordinate basis at A2", async () => {
  const session = fixture(); await seed(session);
  expect((await session.execute({kind: "range.shiftCells", sheetId: id, axis: "row", operation: "insert", range: area(1, 7)})).status).toBe("committed");
  await session.selectCell(id, {row: 1, col: 0}); const editor = createWorkbookDataValidationEditor(session);
  expect(editor.read()?.sourceRange).toEqual({sheetId: id, rangeText: "H3:H5"});
  expect(await editor.dispatchCommand({kind: "applyListRule", source: editor.referenceSourceFromText(id, "H1:H4")!})).toEqual({ok: true, changed: true});
  expect(session.snapshot().workbook.sheet(id).dataValidationRules).toHaveLength(2);
  expect(session.snapshot().workbook.dataValidation(id, {row: 1, col: 0})?.list).toEqual({values: ["a", "b", "c"]}); editor.dispose();
});
it("retyped formula matching the displayed formula retains bound lists", async () => {
  const session = fixture(); await seed(session);
  await session.execute({kind: "range.shiftCells", sheetId: id, axis: "row", operation: "insert", range: area(1, 7)});
  await session.selectCell(id, {row: 1, col: 0}); const editor = createWorkbookDataValidationEditor(session);
  expect(await editor.dispatchCommand({kind: "applyListRule", source: editor.referenceSourceFromText(id, "=h3:h5")!, errorMessage: {message: "Keep"}})).toEqual({ok: true, changed: true});
  expect(session.snapshot().workbook.sheet(id).dataValidationRules).toHaveLength(2);
  expect(session.snapshot().workbook.dataValidation(id, {row: 1, col: 0})?.list).toEqual({values: ["b", "c", "d"]}); editor.dispose();
});
it("picked H1:H3 inserts and stores an absolute source", async () => {
  const session = fixture(), editor = createWorkbookDataValidationEditor(session);
  const pick = editor.sourceRangeFromPick({sheetId: id, ranges: [area(0, 7, 2)]});
  expect(pick).toEqual({sheetId: id, rangeText: "$H$1:$H$3"});
  expect(await editor.dispatchCommand({kind: "applyListRule", source: editor.referenceSourceFromText(id, pick!.rangeText)!})).toEqual({ok: true, changed: true});
  expect(session.snapshot().workbook.sheet(id).dataValidationRules).toHaveLength(1);
  expect(editor.read()?.activeRule?.condition).toEqual({kind: "list", source: {kind: "reference", formula: "=$H$1:$H$3"}, formulaAnchor: {row: 0, col: 0}}); editor.dispose();
});
it.each([false, true])("bound rule outside target origin preserves lists, replaces text and undoes exactly (multi-range=%s)", async multiple => {
  const session = fixture();
  expect((await session.execute({kind: "cells.write", sheetId: id, writes: ["a", "b", "c", "d", "e"].map((input, row) => ({row, col: 7, input}))})).status).toBe("committed");
  expect((await session.execute({kind: "dataValidation.create", sheetId: id, definition: {ranges: [area(1, 0, 2)],
    condition: {kind: "list", source: {kind: "reference", formula: "=H1:H3"}, formulaAnchor: {row: 1, col: 0}},
    allowBlank: true, invalidBehavior: "reject"}})).status).toBe("committed");
  expect((await session.execute({kind: "range.shiftCells", sheetId: id, axis: "row", operation: "insert", range: area(1, 7)})).status).toBe("committed");
  session.select(id, {activeCell: {row: 1, col: 0}, ranges: multiple ? [area(1, 2), area(1, 0, 2)] : [area(0, 0, 2)]});
  const editor = createWorkbookDataValidationEditor(session), before = session.snapshot().workbook;
  expect(before.sheet(id).dataValidationRules).toHaveLength(1);
  expect(before.dataValidation(id, {row: 1, col: 0})?.rule.formulaBindings).toHaveLength(1);
  expect(before.sheet(id).dataValidationRules![0].condition).toEqual({kind: "list", source: {kind: "reference", formula: "=H1:H4"}, formulaAnchor: {row: 1, col: 0}});
  expect(before.dataValidation(id, {row: 1, col: 0})?.list).toEqual({values: ["a", "b", "c"]});
  expect(before.dataValidation(id, {row: 2, col: 0})?.list).toEqual({values: ["b", "c", "d"]});
  const text = multiple ? "J1:J4" : "#REF!";
  expect(editor.read()?.sourceRange).toEqual({sheetId: id, rangeText: text});
  const source = editor.referenceSourceFromText(id, text);
  expect(source).toEqual({kind: "reference", formula: "=H1:H4"});
  expect(await editor.dispatchCommand({kind: "applyListRule", source: source!, errorMessage: {message: "Keep lists"}})).toEqual({ok: true, changed: true});
  const saved = session.snapshot().workbook, rules = saved.sheet(id).dataValidationRules;
  expect(rules).toHaveLength(1);
  expect(rules![0].ranges).toHaveLength(multiple ? 2 : 1);
  expect(rules![0].condition).toEqual({kind: "list", source: {kind: "reference", formula: "=H1:H4"}, formulaAnchor: {row: 1, col: 0}});
  expect(rules![0].errorMessage).toEqual({message: "Keep lists"});
  expect(saved.dataValidation(id, {row: 1, col: 0})?.list).toEqual({values: ["a", "b", "c"]});
  expect(saved.dataValidation(id, {row: 2, col: 0})?.list).toEqual({values: ["b", "c", "d"]});
  await session.undo();
  expect(session.snapshot().workbook.document()).toEqual(before.document());
  expect(editor.read()?.sourceRange).toEqual({sheetId: id, rangeText: text});
  expect(await editor.dispatchCommand({kind: "applyListRule", source: editor.referenceSourceFromText(id, "$H1:$H3")!})).toEqual({ok: true, changed: true});
  const replaced = session.snapshot().workbook;
  expect(replaced.sheet(id).dataValidationRules).toHaveLength(1);
  expect(replaced.sheet(id).dataValidationRules![0].condition).toEqual({kind: "list", source: {kind: "reference", formula: "=$H1:$H3"}, formulaAnchor: {row: multiple ? 1 : 0, col: multiple ? 2 : 0}});
  expect(replaced.dataValidation(id, {row: 1, col: 0})?.rule.formulaBindings).toBeUndefined();
  expect(replaced.dataValidation(id, {row: 1, col: 0})?.list).toEqual({values: multiple ? ["a", "b"] : ["b", "c"]});
  expect(replaced.dataValidation(id, {row: 2, col: 0})?.list).toEqual({values: multiple ? ["b", "c"] : ["b", "c", "d"]});
  await session.undo();
  expect(session.snapshot().workbook.document()).toEqual(before.document());
  expect(session.snapshot().workbook.sheet(id).dataValidationRules).toHaveLength(1);
  expect(session.snapshot().workbook.dataValidation(id, {row: 1, col: 0})?.list).toEqual({values: ["a", "b", "c"]});
  expect(session.snapshot().workbook.dataValidation(id, {row: 2, col: 0})?.list).toEqual({values: ["b", "c", "d"]});
  editor.dispose();
});
it("horizontal mixed references display at B2 and survive a message-only save", async () => {
  const session = fixture(11);
  expect((await session.execute({kind: "cells.write", sheetId: id, writes: [
    {row: 1, col: 7, input: "h2"}, {row: 1, col: 8, input: "i2"}, {row: 1, col: 9, input: "j2"}, {row: 1, col: 10, input: "k2"},
    {row: 2, col: 7, input: "h3"}, {row: 2, col: 8, input: "i3"}, {row: 2, col: 9, input: "j3"}, {row: 2, col: 10, input: "k3"},
  ]})).status).toBe("committed");
  expect((await session.execute({kind: "dataValidation.create", sheetId: id, definition: {
    ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 2}}], condition: {kind: "list", source: {kind: "reference", formula: "=$H1:J$3"},
      formulaAnchor: {row: 0, col: 0}}, allowBlank: true, invalidBehavior: "reject",
  }})).status).toBe("committed");
  await session.selectCell(id, {row: 1, col: 1});
  const editor = createWorkbookDataValidationEditor(session);
  expect(editor.read()?.sourceRange).toEqual({sheetId: id, rangeText: "$H2:K$3"});
  expect(session.snapshot().workbook.dataValidation(id, {row: 1, col: 1})?.list).toEqual({values: ["h2", "i2", "j2", "k2", "h3", "i3", "j3", "k3"]});
  expect(await editor.dispatchCommand({kind: "applyListRule", source: editor.referenceSourceFromText(id, "$H2:K$3")!, errorMessage: {message: "Keep columns"}})).toEqual({ok: true, changed: true});
  expect(session.snapshot().workbook.sheet(id).dataValidationRules).toHaveLength(2);
  expect(session.snapshot().workbook.dataValidation(id, {row: 1, col: 1})?.list).toEqual({values: ["h2", "i2", "j2", "k2", "h3", "i3", "j3", "k3"]});
  editor.dispose();
});
it.each([["h1", "=H1", "H1"], ["$h1", "=$H1", "$H1"]])("single-cell source %s round-trips and resolves each target cell", async (input, formula, text) => {
  const session = fixture();
  expect((await session.execute({kind: "cells.write", sheetId: id, writes: [{row: 0, col: 7, input: "first"}, {row: 1, col: 7, input: "second"}]})).status).toBe("committed");
  session.select(id, {activeCell: {row: 0, col: 0}, ranges: [area(0, 0, 1)]});
  const editor = createWorkbookDataValidationEditor(session), source = editor.referenceSourceFromText(id, input);
  expect(source).toEqual({kind: "reference", formula});
  expect(await editor.dispatchCommand({kind: "applyListRule", source: source!})).toEqual({ok: true, changed: true});
  const workbook = session.snapshot().workbook;
  expect(workbook.sheet(id).dataValidationRules).toHaveLength(1);
  expect(workbook.sheet(id).dataValidationRules![0].condition).toEqual({kind: "list", source: {kind: "reference", formula}, formulaAnchor: {row: 0, col: 0}});
  expect(editor.read()?.sourceRange).toEqual({sheetId: id, rangeText: text});
  expect(workbook.dataValidation(id, {row: 0, col: 0})?.list).toEqual({values: ["first"]});
  expect(workbook.dataValidation(id, {row: 1, col: 0})?.list).toEqual({values: ["second"]});
  expect(workbook.validationListFormulaAt(id, workbook.sheet(id).dataValidationRules![0].id, {row: 1, col: 0})).toBe(input === "h1" ? "=H2" : "=$H2");
  await session.selectCell(id, {row: 1, col: 0});
  expect(editor.recapture()).toBe(true);
  expect(editor.read()?.sourceRange).toEqual({sheetId: id, rangeText: input === "h1" ? "H2" : "$H2"});
  editor.dispose();
});

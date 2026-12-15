import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {createWorkbookDataValidationEditor} from "../workbook-data-validation-editor";
import {getWorkbookReferencePickReadModel} from "../workbook-reference-pick";

it("recapture displays H4 at A4 and saving that text preserves the stored condition", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  const fullRange = {start: {row: 0, col: 0}, end: {row: 9, col: 0}};
  expect((await session.execute({kind: "cells.write", sheetId: "sheet-1",
    writes: ["r1", "r2", "r3", "r4", "r5", "r6", "r7", "r8", "r9", "r10"].map((input, row) => ({row, col: 7, input}))})).status).toBe("committed");
  expect((await session.execute({kind: "dataValidation.create", sheetId: "sheet-1", definition: {ranges: [fullRange],
    condition: {kind: "list", source: {kind: "reference", formula: "=H1"}, formulaAnchor: {row: 0, col: 0}},
    allowBlank: true, invalidBehavior: "reject"}})).status).toBe("committed");
  session.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [fullRange]});
  const editor = createWorkbookDataValidationEditor(session);
  try {
    const before = session.snapshot().workbook.sheet("sheet-1").dataValidationRules;
    expect(before).toHaveLength(1);
    const conditionBytes = JSON.stringify(before![0].condition);
    expect(editor.read()?.sourceRange).toEqual({sheetId: "sheet-1", rangeText: "H1"});
    session.select("sheet-1", {activeCell: {row: 3, col: 0}, ranges: [{start: {row: 3, col: 0}, end: {row: 9, col: 0}}]});
    expect(editor.recapture()).toBe(true);
    const model = editor.read();
    expect(model?.selectionRangeText).toBe("A4:A10");
    expect(model?.sourceRange).toEqual({sheetId: "sheet-1", rangeText: "H4"});
    expect(await editor.dispatchCommand({kind: "applyListRule",
      source: editor.referenceSourceFromText(model!.sourceRange!.sheetId, model!.sourceRange!.rangeText)!,
      errorMessage: {message: "Choose again"}})).toEqual({ok: true, changed: true});
    const workbook = session.snapshot().workbook, rules = workbook.sheet("sheet-1").dataValidationRules;
    expect(rules).toHaveLength(2);
    expect(rules![1].ranges).toEqual([{start: {row: 3, col: 0}, end: {row: 9, col: 0}}]);
    expect(JSON.stringify(rules![1].condition)).toBe(conditionBytes);
    expect(rules![1].errorMessage).toEqual({message: "Choose again"});
    expect(workbook.dataValidation("sheet-1", {row: 3, col: 0})?.list).toEqual({values: ["r4"]});
    expect(workbook.dataValidation("sheet-1", {row: 4, col: 0})?.list).toEqual({values: ["r5"]});
  } finally {editor.dispose(); session.dispose();}
});

it("keeps a dialog's target while picking another worksheet and clearing after navigation", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  const editor = createWorkbookDataValidationEditor(session);
  session.beginReferencePick({targetId: "dv-formula", mode: "formula", allowMultiple: true, sheetPolicy: "any", ownerSheetId: editor.sheetId,
    input: {value: "", selectionStart: 0, selectionEnd: 0}});
  await session.createSheet("Other Sheet");
  expect(editor.read()?.activeSheetId).toBe("sheet-2");
  expect(getWorkbookReferencePickReadModel(session.snapshot())?.projection?.value).toBe("='Other Sheet'!A1");
  expect(session.commitReferencePick()).toMatchObject({status: "committed", sheetId: "sheet-2", reference: "'Other Sheet'!A1"});
  expect(session.snapshot().activeSheetId).toBe("sheet-1");
  expect(await editor.dispatchCommand({kind: "applyCustomFormulaRule", formula: "='Other Sheet'!A1>0"})).toEqual({ok: true, changed: true});
  expect(session.snapshot().workbook.sheet("sheet-1").dataValidationRules).toHaveLength(1);
  expect(session.snapshot().workbook.sheet("sheet-2").dataValidationRules).toHaveLength(0);
  expect(editor.parseRangeText("sheet-2", "A11")).toEqual({start: {row: 10, col: 0}, end: {row: 10, col: 0}});
  expect(editor.parseRangeText("missing", "A1")).toBeNull();
  expect(await editor.dispatchCommand({kind: "clearSelectedRules"})).toEqual({ok: true, changed: true});
  expect(session.snapshot().workbook.sheet("sheet-1").dataValidationRules).toHaveLength(0);
  await session.undo();
  await session.execute({kind: "sheet.delete", sheetId: "sheet-1"});
  expect(editor.read()).toMatchObject({targetLost: true, selectionRangeText: "#REF!", targetSheetId: "sheet-1"});
  expect(await editor.dispatchCommand({kind: "applyCheckboxRule"})).toEqual({ok: false, code: "targetLost"});
  session.dispose();
});
it("localizes authored operands and exposes scoped names and source errors", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR", functionLanguage: "fr"}});
  const editor = createWorkbookDataValidationEditor(session);
  await editor.dispatchCommand({kind: "applyNumericRule", mode: "decimal", operator: "between", operand: "1,5", operand2: "=SOMME(1,5;2)"});
  expect(editor.read()).toMatchObject({numericOperandText: "1,5", numericOperand2Text: "=SOMME(1,5;2)"});
  await session.execute({kind: "name.setRange", name: "Choices", sheetId: "sheet-1", start: {row: 0, col: 1}});
  expect(editor.read()?.namedRangeNames).toEqual(["Choices"]);
  await editor.dispatchCommand({kind: "applyListRule", source: {kind: "namedRange", name: "Missing"}});
  expect(editor.read()?.sourceError?.code).toBe("missingNamedRange");
  session.dispose();
});

const pickCases = [
  {name: "column C", gesture: "column", sheetId: "sheet-1", text: "$C:$C", range: {start: {row: 0, col: 2}, end: {row: 1048575, col: 2}}},
  {name: "Shift column E", gesture: "shift", sheetId: "sheet-1", text: "$C:$E", range: {start: {row: 0, col: 2}, end: {row: 1048575, col: 4}}},
  {name: "row 5", gesture: "row", sheetId: "sheet-1", text: "$5:$5", range: {start: {row: 4, col: 0}, end: {row: 4, col: 16383}}},
  {name: "corner", gesture: "all", sheetId: "sheet-1", text: "$A:$XFD", range: {start: {row: 0, col: 0}, end: {row: 1048575, col: 16383}}},
  {name: "cell drag", gesture: "drag", sheetId: "sheet-1", text: "$C$1:$C$10", range: {start: {row: 0, col: 2}, end: {row: 9, col: 2}}},
  {name: "column C on Sheet2", gesture: "column", sheetId: "sheet-2", text: "$C:$C", range: {start: {row: 0, col: 2}, end: {row: 1048575, col: 2}}},
] as const;
it.each(pickCases)("DV source pick $name commits and parses in worksheet space", async ({gesture, sheetId, text, range}) => {
  const session = createWorkbookSession({rows: 100, cols: 10}, () => {});
  const editor = createWorkbookDataValidationEditor(session);
  try {
    if (sheetId === "sheet-2") expect((await session.createSheet("Data 2")).status).toBe("committed");
    expect(session.snapshot().workbook.sheet(sheetId).rows).toBe(100);
    session.beginReferencePick({targetId: "dv-source", mode: "range", axes: "whole", sheetPolicy: "any", allowMultiple: false, ownerSheetId: "sheet-1"});
    if (gesture === "drag") {
      await session.selectCell(sheetId, {row: 0, col: 2});
      await session.selectCell(sheetId, {row: 9, col: 2}, true);
    } else if (gesture === "row") await session.selectHeader(sheetId, {kind: "row", index: 4});
    else if (gesture === "all") await session.selectHeader(sheetId, {kind: "all"});
    else {
      await session.selectHeader(sheetId, {kind: "column", index: 2});
      if (gesture === "shift") await session.selectHeader(sheetId, {kind: "column", index: 4}, true);
    }
    const pick = session.commitReferencePick();
    expect(pick.status).toBe("committed");
    if (pick.status !== "committed") throw new Error("Expected committed source pick");
    expect(pick.ranges).toHaveLength(1);
    const source = editor.sourceRangeFromPick(pick);
    expect(source).toEqual({sheetId, rangeText: text});
    if (!source) throw new Error("Expected source range");
    expect(editor.parseRangeText(source.sheetId, source.rangeText)).toEqual(range);
    expect(session.snapshot().referencePick).toBeNull();
  } finally {editor.dispose(); session.dispose();}
});

it("DV source helper rejects missing sheets, empty picks and multiple areas", () => {
  const session = createWorkbookSession({rows: 100, cols: 10}, () => {});
  const editor = createWorkbookDataValidationEditor(session);
  try {
    const range = {start: {row: 0, col: 2}, end: {row: 99, col: 2}, whole: "columns" as const};
    expect(editor.sourceRangeFromPick({sheetId: "missing", ranges: [range]})).toBeNull();
    expect(editor.sourceRangeFromPick({sheetId: "sheet-1", ranges: []})).toBeNull();
    expect(editor.sourceRangeFromPick({sheetId: "sheet-1", ranges: [range, range]})).toBeNull();
  } finally {editor.dispose(); session.dispose();}
});

it("DV flagged full-grid drag stays finite through commit, helper, parser and save", async () => {
  const session = createWorkbookSession({rows: 100, cols: 30}, () => {});
  const editor = createWorkbookDataValidationEditor(session);
  try {
    expect(session.snapshot().workbook.sheet("sheet-1").rows).toBe(100);
    session.beginReferencePick({targetId: "dv-source", mode: "range", axes: "whole", sheetPolicy: "any", allowMultiple: false, ownerSheetId: "sheet-1"});
    await session.selectCell("sheet-1", {row: 0, col: 2});
    await session.selectCell("sheet-1", {row: 99, col: 2}, true);
    const pick = session.commitReferencePick();
    expect(pick.status).toBe("committed");
    if (pick.status !== "committed") throw new Error("Expected committed finite drag");
    expect(pick.ranges).toEqual([{start: {row: 0, col: 2}, end: {row: 99, col: 2}}]);
    expect(pick.value).toBe("C1:C100");
    expect(session.snapshot().referencePick).toBeNull();
    const source = editor.sourceRangeFromPick(pick);
    expect(source).toEqual({sheetId: "sheet-1", rangeText: "$C$1:$C$100"});
    if (!source) throw new Error("Expected finite source");
    const range = editor.parseRangeText(source.sheetId, source.rangeText);
    expect(range).toEqual({start: {row: 0, col: 2}, end: {row: 99, col: 2}});
    if (!range) throw new Error("Expected parsed finite source");
    expect(await editor.dispatchCommand({kind: "applyListRule", source: editor.referenceSourceFromText(source.sheetId, source.rangeText)!})).toEqual({ok: true, changed: true});
    const rules = session.snapshot().workbook.sheet("sheet-1").dataValidationRules;
    expect(rules).toHaveLength(1);
    expect(rules?.[0].condition).toEqual({kind: "list", source: {kind: "reference", formula: "=$C$1:$C$100"}, formulaAnchor: {row: 0, col: 0}});
    expect(editor.read()?.rules).toHaveLength(1);
  } finally {editor.dispose(); session.dispose();}
});

it.each(["sheet-1", "sheet-2"])("DV header source on %s survives helper, parser and applyListRule", async sheetId => {
  const session = createWorkbookSession({rows: 100, cols: 10}, () => {});
  const editor = createWorkbookDataValidationEditor(session);
  try {
    if (sheetId === "sheet-2") expect((await session.createSheet("Data 2")).status).toBe("committed");
    expect(session.snapshot().workbook.sheet(sheetId).rows).toBe(100);
    session.beginReferencePick({targetId: "dv-source", mode: "range", axes: "whole", sheetPolicy: "any", allowMultiple: false, ownerSheetId: "sheet-1"});
    await session.selectHeader(sheetId, {kind: "column", index: 2});
    const pick = session.commitReferencePick();
    if (pick.status !== "committed") throw new Error("Expected committed source pick");
    const source = editor.sourceRangeFromPick(pick);
    expect(source).toEqual({sheetId, rangeText: "$C:$C"});
    const range = source && editor.parseRangeText(source.sheetId, source.rangeText);
    expect(range).toEqual({start: {row: 0, col: 2}, end: {row: 1048575, col: 2}});
    if (!source || !range) throw new Error("Expected parsed source");
    expect(await editor.dispatchCommand({kind: "applyListRule", source: editor.referenceSourceFromText(source.sheetId, source.rangeText)!})).toEqual({ok: true, changed: true});
    const rules = session.snapshot().workbook.sheet("sheet-1").dataValidationRules;
    expect(rules).toHaveLength(1);
    expect(rules?.[0].condition).toEqual({kind: "list", source: {kind: "reference", formula: sheetId === "sheet-1" ? "=$C:$C" : "='Data 2'!$C:$C"}, formulaAnchor: {row: 0, col: 0}});
    expect(editor.read()?.rules).toHaveLength(1);
  } finally {editor.dispose(); session.dispose();}
});

it.each([
  {formula: "=Missing!$H$1:$H$3", text: "=Missing!$H$1:$H$3", error: "missingSheet"},
  {formula: "=#REF!", text: "#REF!", error: "deletedRange"},
  {formula: "='Sheet 2'!#REF!", text: "#REF!", error: "deletedRange"},
  {formula: "=$H1:H$3", text: "$H1:H$3", error: "empty"},
])("preserves unchanged source $formula byte-identically on message edits", async ({formula, text, error}) => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  const editor = createWorkbookDataValidationEditor(session);
  try {
    expect(await editor.dispatchCommand({kind: "applyListRule", source: {kind: "reference", formula}})).toEqual({ok: true, changed: true});
    expect(editor.read()?.sourceRange).toEqual({sheetId: "sheet-1", rangeText: text});
    const source = editor.referenceSourceFromText("sheet-1", text);
    expect(source).toEqual({kind: "reference", formula});
    expect(await editor.dispatchCommand({kind: "applyListRule", source: source!, errorMessage: {message: "Choose again"}})).toEqual({ok: true, changed: true});
    const rules = session.snapshot().workbook.sheet("sheet-1").dataValidationRules;
    expect(rules).toHaveLength(1);
    expect(rules?.[0]).toMatchObject({condition: {source: {kind: "reference", formula}}, errorMessage: {message: "Choose again"}});
    expect(session.snapshot().workbook.dataValidation("sheet-1", {row: 0, col: 0})?.list?.error).toBe(error);
    expect(editor.referenceSourceFromText("sheet-1", "SUM(A1)")).toBeNull();
    expect(editor.referenceSourceFromText("sheet-1", "H2:H4")).toEqual({kind: "reference", formula: "=H2:H4"});
  } finally {editor.dispose(); session.dispose();}
});

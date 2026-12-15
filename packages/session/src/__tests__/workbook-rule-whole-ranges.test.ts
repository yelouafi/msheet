import {afterEach, expect, it} from "vitest";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {createWorkbookSession, loadWorkbookSession, type WorkbookSession} from "../workbook-session";
import {formatCellRange, formatConditionalFormatRanges, parseCellRangeText} from "../conditional-format-ranges";
import {getWorkbookConditionalFormatReadModel, parseWorkbookConditionalFormatRanges} from "../workbook-conditional-format";
import {getWorkbookDataValidationReadModel} from "../workbook-data-validation";
import {createWorkbookConditionalFormatEditor} from "../workbook-conditional-format-editor";
import {createWorkbookDataValidationEditor} from "../workbook-data-validation-editor";
import {getWorkbookReferenceHighlightsReadModel} from "../workbook-reference-highlights";

const id = "sheet-1", sessions: WorkbookSession[] = [];
afterEach(() => {for (const session of sessions.splice(0)) session.dispose();});
const area = (top: number, left: number, bottom: number, right: number) => ({start: {row: top, col: left}, end: {row: bottom, col: right}});
function fixture() {
  const session = createWorkbookSession({rows: 100, cols: 26}, error => {throw error;});
  sessions.push(session); return session;
}
const condition = {type: "cellValue", operator: "greaterThan", value: 5} as const;

it.each([
  ["C:C", [area(0, 2, 1048575, 2)]], ["$C:$E", [area(0, 2, 1048575, 4)]],
  ["5:5", [area(4, 0, 4, 16383)]], ["$5:$7", [area(4, 0, 6, 16383)]],
  ["1:1048576", [area(0, 0, 1048575, 16383)]], ["A:XFD", [area(0, 0, 1048575, 16383)]],
  ["=$C:$C", [area(0, 2, 1048575, 2)]], ["E:C", [area(0, 2, 1048575, 4)]],
  ["C:C, 5:5, A1:B2", [area(0, 2, 1048575, 2), area(4, 0, 4, 16383), area(0, 0, 1, 1)]],
  ["C200:C300", [area(199, 2, 299, 2)]], ["$B$2:$A$1", [area(0, 0, 1, 1)]], ["A1", [area(0, 0, 0, 0)]],
] as const)("P1 parses worksheet rule ranges: %s", (text, expected) => {
  expect(parseWorkbookConditionalFormatRanges(fixture().snapshot(), text)).toEqual(expected);
});

it.each(["C:C5", "C1:C", "0:0", "XFE:XFE", "1048577:1048577", "Sheet2!C:C", "C:C;5:5",
  "Data", "", "C:C,", ",C:C", "C:C,,5:5", "==C:C", "C:C, =5:5", "A1048577", "XFE1"])("P1 rejects invalid rule ranges: %s", text => {
  expect(parseWorkbookConditionalFormatRanges(fixture().snapshot(), text)).toBeNull();
});

it("P2 uses the fr separator for worksheet-space DV list sources", async () => {
  const session = fixture();
  expect((await session.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR"}})).status).toBe("committed");
  expect(parseWorkbookConditionalFormatRanges(session.snapshot(), "C:C; 5:5")).toEqual([area(0, 2, 1048575, 2), area(4, 0, 4, 16383)]);
  expect(parseWorkbookConditionalFormatRanges(session.snapshot(), "C:C, 5:5")).toBeNull();
  const editor = createWorkbookDataValidationEditor(session);
  try {
    expect(editor.parseRangeText(id, "D:D")).toEqual(area(0, 3, 1048575, 3));
    expect(editor.parseRangeText(id, "D200:D300")).toEqual(area(199, 3, 299, 3));
    expect(editor.parseRangeText(id, "D1:D5")).toEqual(area(0, 3, 4, 3));
    expect(parseCellRangeText("C:C", {rows: 100, cols: 26})).toBeNull();
  } finally {editor.dispose();}
});

it("D1 displays whole coverage and keeps edge-touching finite ranges explicit", () => {
  expect(formatCellRange(area(0, 2, 1048575, 2))).toBe("C:C");
  expect(formatCellRange(area(4, 0, 4, 16383))).toBe("5:5");
  expect(formatCellRange(area(0, 0, 1048575, 16383))).toBe("1:1048576");
  expect(formatCellRange(area(10, 2, 1048575, 2))).toBe("C11:C1048576");
  expect(formatConditionalFormatRanges([area(0, 2, 1048575, 2), area(0, 4, 4, 4)], ",")).toBe("C:C, E1:E5");
  expect(formatConditionalFormatRanges([area(0, 2, 1048575, 2), area(0, 4, 4, 4)], ";")).toBe("C:C; E1:E5");
});

it("S1 CF header create and clear cover the entire worksheet column without a remnant", async () => {
  const session = fixture(), editor = createWorkbookConditionalFormatEditor(session);
  try {
    await session.selectHeader(id, {kind: "column", index: 2});
    expect(getWorkbookConditionalFormatReadModel(session.snapshot())).toMatchObject({ranges: [area(0, 2, 1048575, 2)], selectionRangeText: "C:C"});
    expect(editor.getCurrentSelectionRanges()).toEqual([area(0, 2, 1048575, 2)]);
    expect(await editor.dispatchRuleCommand({kind: "addConditionalFormatRule", condition, format: {bold: true}})).toBe(true);
    expect(session.snapshot().workbook.sheet(id).conditionalFormats?.map(rule => rule.ranges)).toEqual([[area(0, 2, 1048575, 2)]]);
    expect(editor.read()?.clearSelected.enabled).toBe(true);
    expect(await editor.dispatchRuleCommand({kind: "clearSelectedConditionalFormatRules"})).toBe(true);
    expect(session.snapshot().workbook.sheet(id).conditionalFormats ?? []).toEqual([]);
  } finally {editor.dispose();}
});

it("S1 DV dialog header create and clear cover the entire worksheet column", async () => {
  const session = fixture(); await session.selectHeader(id, {kind: "column", index: 3});
  const editor = createWorkbookDataValidationEditor(session);
  try {
    expect(getWorkbookDataValidationReadModel(session.snapshot())).toMatchObject({ranges: [area(0, 3, 1048575, 3)], selectionRangeText: "D:D"});
    expect(editor.read()?.selectionRangeText).toBe("D:D");
    expect(await editor.dispatchCommand({kind: "applyCheckboxRule"})).toEqual({ok: true, changed: true});
    expect(session.snapshot().workbook.sheet(id).dataValidationRules?.map(rule => rule.ranges)).toEqual([[area(0, 3, 1048575, 3)]]);
    expect(editor.read()?.clearAvailable).toBe(true);
    expect(await editor.dispatchCommand({kind: "clearSelectedRules"})).toEqual({ok: true, changed: true});
    expect(session.snapshot().workbook.sheet(id).dataValidationRules ?? []).toEqual([]);
  } finally {editor.dispose();}
});

it("S1 widens Ctrl header areas independently and row headers across all columns", async () => {
  const session = fixture();
  await session.selectHeader(id, {kind: "column", index: 2});
  await session.selectHeader(id, {kind: "column", index: 4}, false, true);
  expect(getWorkbookConditionalFormatReadModel(session.snapshot())).toMatchObject({ranges: [area(0, 2, 1048575, 2), area(0, 4, 1048575, 4)], selectionRangeText: "C:C, E:E"});
  expect(getWorkbookDataValidationReadModel(session.snapshot()).ranges).toEqual([area(0, 2, 1048575, 2), area(0, 4, 1048575, 4)]);
  await session.selectCell(id, {row: 1, col: 6}, false, true);
  expect(getWorkbookConditionalFormatReadModel(session.snapshot()).ranges).toEqual([area(0, 2, 1048575, 2), area(0, 4, 1048575, 4), area(1, 6, 1, 6)]);
  expect(getWorkbookDataValidationReadModel(session.snapshot()).selectionRangeText).toBe("C:C, E:E, G2");
  await session.selectHeader(id, {kind: "row", index: 4});
  expect(getWorkbookConditionalFormatReadModel(session.snapshot())).toMatchObject({ranges: [area(4, 0, 4, 16383)], selectionRangeText: "5:5"});
  expect(getWorkbookDataValidationReadModel(session.snapshot()).selectionRangeText).toBe("5:5");
});

it("S1 read-model clear commands remove existing whole rules without a beyond-grid remnant", async () => {
  const session = fixture();
  expect((await session.execute({kind: "conditionalFormat.create", sheetId: id,
    definition: {ranges: [area(0, 2, 1048575, 2)], condition, format: {bold: true}}})).status).toBe("committed");
  expect((await session.execute({kind: "dataValidation.create", sheetId: id,
    definition: {ranges: [area(0, 2, 1048575, 2)], condition: {kind: "boolean"}, allowBlank: true, invalidBehavior: "reject"}})).status).toBe("committed");
  await session.selectHeader(id, {kind: "column", index: 2});
  const cf = getWorkbookConditionalFormatReadModel(session.snapshot()), dv = getWorkbookDataValidationReadModel(session.snapshot());
  expect(cf.rules).toHaveLength(1); expect(dv.rules).toHaveLength(1);
  expect(cf.clearSelected.enabled).toBe(true); expect(dv.clearSelected.enabled).toBe(true);
  expect((await session.execute(cf.clearSelected.command)).status).toBe("committed");
  expect((await session.execute(dv.clearSelected.command)).status).toBe("committed");
  expect(session.snapshot().workbook.sheet(id).conditionalFormats ?? []).toEqual([]);
  expect(session.snapshot().workbook.sheet(id).dataValidationRules ?? []).toEqual([]);
});

it("S3 manager edits whole Applies-to and native reload retains CF and DV coverage", async () => {
  const session = fixture(), cf = createWorkbookConditionalFormatEditor(session);
  try {
    expect(await cf.dispatchRuleCommand({kind: "addConditionalFormatRule", ranges: cf.parseRangeText("C:C")!, condition, format: {bold: true}})).toBe(true);
    expect(cf.read()?.rules).toHaveLength(1);
    expect(cf.read()?.rules[0].rangeText).toBe("C:C");
    expect(await cf.dispatchRuleCommand({kind: "updateConditionalFormatRule", ruleId: cf.read()!.rules[0].rule.id,
      ranges: cf.parseRangeText("C:D")!, condition, format: {italic: true}})).toBe(true);
    expect(cf.read()?.rules.map(row => row.rule.ranges)).toEqual([[area(0, 2, 1048575, 3)]]);
    await session.selectHeader(id, {kind: "column", index: 3});
    const dv = createWorkbookDataValidationEditor(session);
    try {expect(await dv.dispatchCommand({kind: "applyCheckboxRule"})).toEqual({ok: true, changed: true});} finally {dv.dispose();}
    const adapter = new RuntimeMsheetFormatAdapter({}), document = session.snapshot().workbook.document();
    const saved = await adapter.export(document), imported = await adapter.import(saved.bytes);
    expect(saved.diagnostics).toEqual([]); expect(imported.diagnostics).toEqual([]);
    const loaded = loadWorkbookSession(imported.document, {}, error => {throw error;});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error("Native reload failed");
    sessions.push(loaded.session);
    expect(loaded.session.snapshot().workbook.document()).toEqual(document);
    expect(loaded.session.snapshot().workbook.sheet(id).dataValidationRules?.map(rule => rule.ranges)).toEqual([[area(0, 3, 1048575, 3)]]);
  } finally {cf.dispose();}
});

it("D1 highlights whole and beyond-grid Applies-to in worksheet space", () => {
  const session = fixture(), editor = createWorkbookConditionalFormatEditor(session);
  try {
    editor.setReferenceHighlight({target: "applyRange", ranges: [area(0, 2, 1048575, 2), area(199, 4, 299, 4)]});
    const model = getWorkbookReferenceHighlightsReadModel(session.snapshot());
    expect(model.status).toBe("available");
    if (model.status !== "available") throw Error("Missing highlights");
    expect(model.refs).toHaveLength(2);
    expect(model.refs.map(ref => ({label: ref.label, sheet: ref.sheet, cells: ref.cells}))).toEqual([
      {label: "C:C", sheet: "Sheet1", cells: [{row: 0, col: 2}, {row: 1048575, col: 2}]},
      {label: "E200:E300", sheet: "Sheet1", cells: [{row: 199, col: 4}, {row: 299, col: 4}]},
    ]);
  } finally {editor.dispose();}
});

it("S1 CF selection subscription publishes worksheet-sized header ranges", async () => {
  const session = fixture(), editor = createWorkbookConditionalFormatEditor(session);
  const seen: {sheetId: string; ranges: unknown}[] = [];
  const unsubscribe = editor.subscribeSelectionRanges((ranges, sheetId) => seen.push({sheetId, ranges}));
  try {
    await session.selectHeader(id, {kind: "column", index: 2});
    expect(seen).toEqual([{sheetId: "sheet-1", ranges: [area(0, 2, 1048575, 2)]}]);
  } finally {unsubscribe(); editor.dispose();}
});

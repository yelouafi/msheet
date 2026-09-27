import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import type {WorkbookRangeDocument} from "@msheet/workbook-runtime";
import {createWorkbookSession} from "../runtime";
const range = {start: {row: 0, col: 0}, end: {row: 0, col: 0}};
const literal = {kind: "literal", input: "source", value: "source"};
const sheet = (d: WorkbookRangeDocument, patch: object) => [{...d, sheet: {...d.sheet, ...patch}}];
const cell = (d: WorkbookRangeDocument, patch: object) => sheet(d, {cells: [{row: 0, col: 0, data: {content: literal, ...patch}}]});
const cf = (d: WorkbookRangeDocument, patch: object) => sheet(d, {conditionalFormats: [{id: "hostile", priority: 0, ranges: [range], condition: {type: "formula", formula: "=TRUE"}, format: {}, ...patch}]});
const dv = (d: WorkbookRangeDocument, condition: object) => sheet(d, {dataValidationRules: [{id: "hostile-dv", ranges: [range], condition, invalidBehavior: "reject", allowBlank: true}]});
function thread() {
  const personId = "11111111-1111-4111-8111-111111111111";
  return {persons: [{id: personId, displayName: "Ada"}], comments: [{id: "22222222-2222-4222-8222-222222222222", personId, createdAt: "2026-08-22T10:00:00.000Z", text: "Review", mentions: [{id: "33333333-3333-4333-8333-333333333333", personId, startIndex: 0, length: 3}]}]};
}
const cases: [string, (d: WorkbookRangeDocument) => unknown][] = [
  ["null payload", () => null],
  ["empty regions", () => []],
  ["invalid clipboard mode", d => [{...d, clipboardMode: "move"}]],
  ["null sheet", d => [{...d, sheet: null}]],
  ["inverted bounds", d => [{...d, range: {start: {row: 2, col: 2}, end: {row: 1, col: 1}}}]],
  ["null cells", d => sheet(d, {cells: null})],
  ["out-of-range cell", d => sheet(d, {cells: [{row: 4, col: 4, data: {content: literal}}]})],
  ["malformed transfer input", d => cell(d, {content: {...literal, input: 42}})],
  ["non-boolean format flag", d => cell(d, {format: {bold: "yes"}})],
  ["invalid format union", d => cell(d, {format: {align: "diagonal"}})],
  ["malformed data-bar format", d => cell(d, {format: {dataBar: {color: "#123456", ratio: "wide", axisRatio: 0.5, axisColor: "#000000", direction: "positive", showValue: true}}})],
  ["malformed icon-set format", d => cell(d, {format: {iconSet: {iconSet: "3Arrows", iconIndex: 9, showValue: true}}})],
  ["malformed external hyperlink", d => cell(d, {hyperlink: {kind: "external", target: 42}})],
  ["malformed note author", d => cell(d, {note: {author: 42, text: "Review"}})],
  ["string-array comment thread", d => cell(d, {commentThread: {persons: ["bad-person"], comments: ["bad-comment"]}})],
  ["malformed comment person", d => {const t = thread(); t.persons[0].id = "not-a-uuid"; return cell(d, {commentThread: t});}],
  ["malformed comment timestamp", d => {const t = thread(); t.comments[0].createdAt = "yesterday"; return cell(d, {commentThread: t});}],
  ["malformed comment status", d => {const t = thread(); return cell(d, {commentThread: {...t, comments: [{...t.comments[0], done: "yes"}]}});}],
  ["malformed comment mention", d => {const t = thread(); t.comments[0].mentions[0].length = 99; return cell(d, {commentThread: t});}],
  ["non-finite calculated value", d => [{...d, values: [{row: 0, col: 0, data: {kind: "number", value: Number.NaN}}]}]],
  ["non-finite materialized value", d => cell(d, {content: {...literal, value: {kind: "number", value: Number.NaN}}})],
  ["formula materialization source", d => cell(d, {content: {...literal, source: {kind: "formula"}}})],
  ["unexpected transfer field", d => cell(d, {spill: {kind: "anchor", width: 1, height: 1}})],
  ["malformed nested hyperlink", d => cell(d, {hyperlink: {kind: "range", sheetId: d.sheet.id, range: null}})],
  ["primitive runtime provenance", d => [{...d, cutSource: {runtimeIdentity: "forged", runtimeRevision: 0}}]],
  ["fractional runtime revision", d => [{...d, cutSource: {runtimeIdentity: {}, runtimeRevision: 1.5}}]],
  ["malformed nested range store", d => cf(d, {ranges: null})],
  ["non-string conditional formula", d => cf(d, {condition: {type: "formula", formula: 42}, format: {bold: true}})],
  ["malformed conditional operand", d => cf(d, {condition: {type: "cellValue", operator: "greaterThan", value: {kind: "formula", formula: 42}}, format: {bold: true}})],
  ["malformed icon thresholds", d => cf(d, {condition: {type: "iconSet", iconSet: "3Arrows", thresholds: null}})],
  ["non-string validation formula", d => dv(d, {kind: "customFormula", formula: 42, formulaAnchor: {row: 0, col: 0}})],
  ["malformed validation operand", d => dv(d, {kind: "number", mode: "decimal", operator: "greaterThan", operand: {kind: "formula", formula: 42}, formulaAnchor: {row: 0, col: 0}})],
  ["malformed validation literal list", d => dv(d, {kind: "list", source: {kind: "literal", values: ["valid", 42]}})],
  ["non-canonical border key", d => sheet(d, {borderEdges: {"h:0:0:trailing": {end: {style: {color: "#123456", lineStyle: "solid", width: 1}, order: 0}}}})],
  ["malformed nested border style", d => sheet(d, {borderEdges: {"h:0:0": {end: {style: {color: "#123456", lineStyle: "solid", width: "wide"}, order: 0}}}})],
  ["out-of-footprint rule range", d => cf(d, {ranges: [{start: {row: 0, col: 0}, end: {row: 1, col: 0}}], format: {bold: true}})],
  ["non-finite column width", d => sheet(d, {columnWidths: {0: Number.NaN}})],
  ["malformed materialized temporal source", d => cell(d, {content: {kind: "literal", input: "current-clipboard", value: "current-clipboard", source: {kind: "temporal", temporalKind: "century"}}})],
];
it.each(cases)("rejects original malformed clipboard category: %s without publishing or replacing state", async (_label, malformed) => {
  const s = createWorkbookSession({rows: 10, cols: 10}, error => {throw error;});
  try {
    await s.pasteText("current-clipboard"); s.goTo("A1"); s.copySelection();
    const input = malformed(s.exportClipboardDocuments()![0]); const before = s.snapshot();
    const listener = vi.fn(); const unsubscribe = s.subscribe(listener);
    try {expect(await s.pasteClipboardDocuments(input)).toMatchObject({status: "rejected"});} finally {unsubscribe();}
    expect(s.snapshot()).toBe(before); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(listener).not.toHaveBeenCalled();
  } finally {s.dispose();}
});

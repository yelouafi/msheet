import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession} from "../runtime";
const sheetId = "sheet-1";
async function fixture(rows: number) {
  const s = createWorkbookSession({rows, cols: 8}, error => {throw error;});
  expect(await s.execute({kind: "workbook.batch", commands: [
    {kind: "cells.write", sheetId, writes: ["First", "Removed", "Last"].map((input, index) => ({row: 1, col: index + 1, input}))},
    {kind: "table.create", sheetId, name: "T", start: {row: 1, col: 1}, end: {row: 2, col: 3}, hasHeaders: true},
  ]})).toMatchObject({status: "committed"}); return s;
}
it.each(["conditional-format", "data-validation"] as const)("keeps original distinct-ID %s rules independent through column deletion/history", async ownerKind => {
  const s = await fixture(6);
  try {
    for (const [col, formula] of ["=1", "=T[Removed]>0"].entries()) {
      const start = {row: 0, col}, ranges = [{start, end: start}];
      expect(await s.execute(ownerKind === "conditional-format"
        ? {kind: "conditionalFormat.create", sheetId, definition: {ranges, condition: {type: "formula", formula}, format: {bold: true}}}
        : {kind: "dataValidation.create", sheetId, definition: {ranges, condition: {kind: "customFormula", formula, formulaAnchor: start}, allowBlank: true, invalidBehavior: "reject"}})).toMatchObject({status: "committed"});
    }
    const rules = () => (ownerKind === "conditional-format" ? s.snapshot().workbook.sheet(sheetId).conditionalFormats : s.snapshot().workbook.sheet(sheetId).dataValidationRules) ?? [];
    const ids = rules().map(rule => rule.id); expect(new Set(ids).size).toBe(2);
    await s.clearHistory(); s.select(sheetId, {activeCell: {row: 1, col: 2}, ranges: [{start: {row: 1, col: 2}, end: {row: 2, col: 2}}]}); const before = s.snapshot();
    expect(await s.execute({kind: "session.shiftSelectionCells", axis: "column", operation: "delete"})).toMatchObject({status: "committed"});
    expect(rules().map(rule => "type" in rule.condition ? rule.condition.type === "formula" ? rule.condition.formula : "unexpected" : rule.condition.kind === "customFormula" ? rule.condition.formula : "unexpected")).toEqual(["=1", "=#REF!>0"]);
    const after = s.snapshot(); expect(after.history).toMatchObject({undoDepth: 1, redoDepth: 0});
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document()); expect(rules().map(rule => rule.id)).toEqual(ids);
  } finally {s.dispose();}
});
it.each(["custom", "numeric"] as const)("preserves original %s validation anchor translation and invalidated table references through history", async conditionKind => {
  const s = await fixture(8), anchor = {row: 2, col: 2};
  try {
    expect(await s.execute({kind: "dataValidation.create", sheetId, definition: {allowBlank: true, invalidBehavior: "reject", ranges: [{start: anchor, end: {row: 2, col: 3}}], condition: conditionKind === "custom"
      ? {kind: "customFormula", formula: "=[@Removed]+A1", formulaAnchor: anchor}
      : {kind: "number", mode: "wholeNumber", operator: "between", operand: {kind: "formula", formula: "=[@Removed]+A1"}, operand2: {kind: "formula", formula: "=[@Removed]+B1"}, formulaAnchor: anchor}}})).toMatchObject({status: "committed"});
    const ruleId = s.snapshot().workbook.sheet(sheetId).dataValidationRules![0].id;
    await s.clearHistory(); s.select(sheetId, {activeCell: {row: 1, col: 2}, ranges: [{start: {row: 1, col: 2}, end: anchor}]}); const before = s.snapshot();
    expect(await s.execute({kind: "session.shiftSelectionCells", axis: "column", operation: "delete"})).toMatchObject({status: "committed"});
    const assertRule = () => {
      const rule = s.snapshot().workbook.sheet(sheetId).dataValidationRules!.find(candidate => candidate.id === ruleId);
      expect(rule?.ranges).toEqual([{start: anchor, end: anchor}]);
      expect(rule?.condition).toEqual(conditionKind === "custom" ? {kind: "customFormula", formula: "=#REF!+B1", formulaAnchor: anchor}
        : {kind: "number", mode: "wholeNumber", operator: "between", operand: {kind: "formula", formula: "=#REF!+B1"}, operand2: {kind: "formula", formula: "=#REF!+C1"}, formulaAnchor: anchor});
    };
    assertRule(); const after = s.snapshot(); expect(after.history).toMatchObject({undoDepth: 1, redoDepth: 0});
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document()); assertRule();
  } finally {s.dispose();}
});

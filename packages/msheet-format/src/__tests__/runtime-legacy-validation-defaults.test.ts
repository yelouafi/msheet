import {expect, it} from "vitest";
import {SpreadsheetEngine} from "@msheet/workbook";
import {RuntimeMsheetFormatAdapter} from "../runtime-msheet-adapter";
const adapter = new RuntimeMsheetFormatAdapter({});
it.each([0, 1])("migrates numeric operands and omitted validation defaults with directional ranges in native version %s", async version => {
  const engine = new SpreadsheetEngine({rows: 60, cols: 16, persistence: null}), sheetId = engine.getState().sheetOrder[0]!;
  const dvRange = {start: {row: 2, col: 1}, end: {row: 1, col: 1}}, cfRange = {start: {row: 3, col: 2}, end: {row: 2, col: 2}};
  expect(engine.addNumericDataValidationRule(sheetId, {ranges: [dvRange], mode: "decimal", operator: "greaterThan", operand: 1})).toBe("dv-1");
  expect(engine.addConditionalFormatRule(sheetId, {ranges: [cfRange], condition: {type: "cellValue", operator: "greaterThan", value: 0}, format: {bold: true}})).toBe("cf-1");
  const document = JSON.parse(JSON.stringify(engine.createWorkbookDocument())), sheet = document.sheets[sheetId], rule = sheet.dataValidationRules[0];
  rule.condition.operand = 1; delete rule.invalidBehavior; delete rule.allowBlank; rule.ranges = [dvRange];
  sheet.conditionalFormats[0].ranges = [cfRange];
  const style = {color: "#111827", width: 1, lineStyle: "solid"}; sheet.borderEdges["h:1:0"] = style;
  const bytes = (input: unknown) => new TextEncoder().encode(JSON.stringify({format: "msheet", version,
    [version === 0 ? "workbook" : "document"]: input}));
  const imported = await adapter.import(bytes(document)), restored = imported.document.sheets[sheetId];
  expect(restored.dataValidationRules?.[0]).toMatchObject({ranges: [dvRange], allowBlank: true, invalidBehavior: "reject",
    condition: {operand: {kind: "literal", value: 1}}});
  expect(restored.conditionalFormats?.[0].ranges).toEqual([cfRange]);
  expect(restored.borderEdges["h:1:0"]).toEqual({start: {style, order: 0}, end: {style, order: 0}});
  expect((await adapter.import((await adapter.export(imported.document)).bytes)).document).toEqual(imported.document);
  const between = structuredClone(document), betweenRule = between.sheets[sheetId].dataValidationRules[0];
  Object.assign(betweenRule, {allowBlank: false, invalidBehavior: "warn"});
  Object.assign(betweenRule.condition, {operator: "between", operand2: 4});
  const explicit = await adapter.import(bytes(between));
  expect(explicit.document.sheets[sheetId].dataValidationRules?.[0]).toMatchObject({allowBlank: false, invalidBehavior: "warn",
    condition: {operand: {kind: "literal", value: 1}, operand2: {kind: "literal", value: 4}}});
  for (const patch of [{allowBlank: null}, {allowBlank: "true"}, {invalidBehavior: null}, {invalidBehavior: "unknown"}]) {
    const malformed = structuredClone(document); Object.assign(malformed.sheets[sheetId].dataValidationRules[0], patch);
    await expect(adapter.import(bytes(malformed))).rejects.toMatchObject({code: "invalid-document"});
  }
});

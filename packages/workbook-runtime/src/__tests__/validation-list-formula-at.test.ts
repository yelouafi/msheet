import {afterEach, expect, it} from "vitest";
import {createWorkbookRuntime, type WorkbookRuntime} from "../index";
const id = "sheet-1", runtimes: WorkbookRuntime[] = [];
const area = (row: number, col = 0, last = row) => ({start: {row, col}, end: {row: last, col}});
afterEach(() => {for (const runtime of runtimes.splice(0)) runtime.dispose();});
async function fixture(formula = "=H1:H3") {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {}); runtimes.push(runtime);
  expect((await runtime.execute({kind: "cells.write", sheetId: id, writes: ["a", "b", "c", "d", "e"].map((input, row) => ({row, col: 7, input}))})).status).toBe("committed");
  expect((await runtime.execute({kind: "dataValidation.create", sheetId: id, definition: {ranges: [area(0, 0, 2)], condition: {kind: "list",
    source: {kind: "reference", formula}, formulaAnchor: {row: 0, col: 0}}, allowBlank: true, invalidBehavior: "reject"}})).status).toBe("committed");
  return runtime;
}
it("reads template and P5a-bound per-cell formulas from retained snapshots", async () => {
  const runtime = await fixture(), before = runtime.snapshot();
  expect(before.sheet(id).dataValidationRules).toHaveLength(1);
  expect(before.validationListFormulaAt(id, "rule-1", {row: 1, col: 0})).toBe("=H2:H4");
  expect(before.validationListFormulaAt(id, "absent", {row: 1, col: 0})).toBeNull();
  expect((await runtime.execute({kind: "range.shiftCells", sheetId: id, axis: "row", operation: "insert", range: area(1, 7)})).status).toBe("committed");
  expect(runtime.snapshot().validationListFormulaAt(id, "rule-1", {row: 1, col: 0})).toBe("=H3:H5");
  expect(runtime.snapshot().dataValidation(id, {row: 1, col: 0})?.list).toEqual({values: ["b", "c", "d"]});
  expect(before.validationListFormulaAt(id, "rule-1", {row: 1, col: 0})).toBe("=H2:H4");
});
it("translates the template outside bound coverage, including off-grid references", async () => {
  const runtime = await fixture();
  expect((await runtime.execute({kind: "dataValidation.update", sheetId: id, ruleId: "rule-1", definition: {
    ranges: [area(1, 0, 2)], condition: {kind: "list", source: {kind: "reference", formula: "=H1:H3"},
      formulaAnchor: {row: 1, col: 0}}, allowBlank: true, invalidBehavior: "reject",
  }})).status).toBe("committed");
  expect((await runtime.execute({kind: "range.shiftCells", sheetId: id, axis: "row", operation: "insert", range: area(1, 7)})).status).toBe("committed");
  const snapshot = runtime.snapshot(), rules = snapshot.sheet(id).dataValidationRules;
  expect(rules).toHaveLength(1);
  expect(snapshot.dataValidation(id, {row: 1, col: 0})?.rule.formulaBindings).toHaveLength(1);
  expect(snapshot.validationListFormulaAt(id, "rule-1", {row: 0, col: 0})).toBe("=#REF!");
  expect(snapshot.validationListFormulaAt(id, "rule-1", {row: 1, col: 2})).toBe("=J1:J4");
  expect(snapshot.validationListFormulaAt(id, "rule-1", {row: 19, col: 0})).toBe("=H19:H22");
  expect(snapshot.validationListFormulaAt(id, "rule-1", {row: 1, col: 0})).toBe("=H1:H4");
  expect(snapshot.dataValidation(id, {row: 1, col: 0})?.list).toEqual({values: ["a", "b", "c"]});
});
it.each([["=C:C", "=C:C"], ["=C1:C1048576", "=#REF!"], ["=$C:C", "=$C:C"], ["=5:$5", "=6:$5"]])("instantiates the authored reference span %s at A2", async (formula, expected) => {
  const runtime = await fixture(formula);
  expect(runtime.snapshot().sheet(id).dataValidationRules).toHaveLength(1);
  expect(runtime.snapshot().validationListFormulaAt(id, "rule-1", {row: 1, col: 0})).toBe(expected);
});
it.each(["dataValidation.apply", "dataValidation.update"] as const)("%s drops reference bindings when the anchor changes", async kind => {
  const runtime = await fixture();
  expect((await runtime.execute({kind: "range.shiftCells", sheetId: id, axis: "row", operation: "insert", range: area(1, 7)})).status).toBe("committed");
  expect(runtime.snapshot().sheet(id).dataValidationRules).toHaveLength(1);
  const rule = runtime.snapshot().dataValidation(id, {row: 1, col: 0})!.rule;
  expect(rule.condition).toEqual({kind: "list", source: {kind: "reference", formula: "=H1:H4"}, formulaAnchor: {row: 0, col: 0}});
  expect(rule.formulaBindings).toHaveLength(1);
  const definition = {ranges: [area(1)], condition: {kind: "list" as const, source: {kind: "reference" as const, formula: "=H1:H4"}, formulaAnchor: {row: 1, col: 0}}, allowBlank: true, invalidBehavior: "reject" as const};
  expect((await runtime.execute(kind === "dataValidation.apply" ? {kind, sheetId: id, sourceRuleId: rule.id, definition} : {kind, sheetId: id, ruleId: rule.id, definition})).status).toBe("committed");
  expect(runtime.snapshot().sheet(id).dataValidationRules).toHaveLength(kind === "dataValidation.apply" ? 2 : 1);
  expect(runtime.snapshot().dataValidation(id, {row: 1, col: 0})?.list).toEqual({values: ["a", "b", "c"]});
});

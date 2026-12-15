import {expect, it} from "vitest";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {prepareMoveRuleCollections} from "../prepare-move-rule-collections";
import {createMoveFormulaNameScope} from "../features/move-formula-name-scope";
import {createFormulaEnvironment} from "../formula-environment";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const range = (first: number, last = first, col = 0) => ({start: {row: first, col}, end: {row: last, col}});
async function fixture() {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Target"});
  await runtime.execute({kind: "sheet.create", name: "Refs"});
  expect((await runtime.execute({kind: "conditionalFormat.create", sheetId: "sheet-1", definition: {
    ranges: [range(0, 1)], condition: {type: "cellValue", operator: "greaterThan", value: 0}, format: {bold: true}}})).status).toBe("committed");
  for (const [sheetId, ranges] of [["sheet-1", [range(0, 1)]], ["sheet-2", [range(5, 5, 2)]]] as const) {
    expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: {ranges,
      condition: {kind: "boolean"}, allowBlank: true, invalidBehavior: "reject"}})).status).toBe("committed");
  }
  expect((await runtime.execute({kind: "dataValidation.create", sheetId: "sheet-3", definition: {ranges: [range(9)],
    condition: {kind: "list", source: {kind: "reference", formula: "=Sheet1!$A$1:$A$1"}, formulaAnchor: {row: 9, col: 0}},
    allowBlank: true, invalidBehavior: "reject"}})).status).toBe("committed");
  return runtime;
}
it("shares split identities across rule families and updates third-sheet list dependencies", async () => {
  const runtime = await fixture(), state = runtime.read().state;
  const nameScope = createMoveFormulaNameScope([], Object.values(state.document.sheets), "sheet-1", "sheet-2", null, budget());
  const result = prepareMoveRuleCollections(state, {bounds: {topLeft: {row: 0, col: 0}, bottomRight: {row: 0, col: 0}},
    start: {row: 5, col: 2}, nameScope}, budget(), createFormulaEnvironment([]));
  const source = result.collections[0], target = result.collections[1], refs = result.collections[2];
  expect(source.dataValidationRules[0].ranges).toEqual([range(1)]);
  expect(source.conditionalFormats[0].ranges).toEqual([range(1)]);
  expect(target.dataValidationRules).toHaveLength(1);
  expect(target.dataValidationRules[0].ranges).toEqual([range(5, 5, 2)]);
  expect(target.conditionalFormats[0].id).not.toBe(target.dataValidationRules[0].id);
  expect(result.nextRule).toBe(state.identities.nextRule + 2);
  expect(refs.dataValidationRules[0].condition).toEqual({kind: "list", source: {kind: "reference", formula: "=Target!$C$6:$C$6"}, formulaAnchor: {row: 9, col: 0}});
  expect(runtime.read().state).toBe(state);
});
it("rejects the complete preparation on work exhaustion without consuming identities", async () => {
  const runtime = await fixture(), state = runtime.read().state;
  const nameScope = createMoveFormulaNameScope([], Object.values(state.document.sheets), "sheet-1", "sheet-2", null, budget());
  expect(() => prepareMoveRuleCollections(state, {bounds: {topLeft: {row: 0, col: 0}, bottomRight: {row: 0, col: 0}},
    start: {row: 5, col: 2}, nameScope}, createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 1})), createFormulaEnvironment([]))).toThrow("maxMaterializedCells");
  expect(runtime.read().state).toBe(state);
});

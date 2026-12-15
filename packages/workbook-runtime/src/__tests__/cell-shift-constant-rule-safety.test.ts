import {expect, it} from "vitest";
import {createWorkbookRuntime} from "../index";
import {CellShift} from "../internal/cell-shift";
import {prepareCellShiftRuleBindings} from "../features/cell-shift-rule-bindings";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
const sheetId = "sheet-1";
async function fixture(kind: "conditionalFormat" | "dataValidation", formula: string, point = {row: 0, col: 0}) {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  const ranges = [{start: point, end: point}];
  const result = kind === "conditionalFormat"
    ? await runtime.execute({kind: "conditionalFormat.create", sheetId, definition: {ranges, condition: {type: "formula", formula}, format: {bold: true}}})
    : await runtime.execute({kind: "dataValidation.create", sheetId, definition: {ranges, condition: {kind: "customFormula", formula, formulaAnchor: point}, allowBlank: false, invalidBehavior: "reject"}});
  expect(result.status).toBe("committed");
  return runtime;
}

it("projects constant rule references in worksheet space without enumerating covered cells", () => {
  const host = {id: "report", name: "Report"}, target = {id: "data", name: "Data"};
  const range = {start: {row: 0, col: 0}, end: {row: 999_999, col: 0}};
  const shift = new CellShift("insert", "row", 20, 4, 2, 4, 4);
  const budget = () => createCalculationBudget(resolveCalculationLimits({maxCellReads: 1000, maxMaterializedCells: 1000}));
  const safe = prepareCellShiftRuleBindings({ranges: [range]}, ["=Data!$E$5>0"], range.start, host, target, shift, budget());
  expect(safe.ranges).toEqual([range]);
  expect(safe.slots[0].bindings).toHaveLength(1);
  const beyondGrid = prepareCellShiftRuleBindings({ranges: [range]}, ["=Data!$E$20>0"], range.start, host, target, shift, budget());
  expect(beyondGrid.slots).toHaveLength(1);
  expect(beyondGrid.slots[0].bindings).toHaveLength(1);
  expect(beyondGrid.slots[0].bindings[0].basis.formula).toBe("=Data!$E$22>0");
});
for (const kind of ["conditionalFormat", "dataValidation"] as const) {
  it(`rejects partial-lane constant deletion in ${kind} before and after binding history`, async () => {
    for (const history of [false, true]) {
      const runtime = await fixture(kind, "=SUM($D$5:$F$7)>0");
      try {
        if (history) {
          expect((await runtime.execute({kind: "range.copy", sourceSheetId: sheetId,
            sourceRange: {start: {row: 0, col: 0}, end: {row: 0, col: 0}}, targetSheetId: sheetId,
            targetStart: {row: 1, col: 0}})).status).toBe("committed");
          expect((await runtime.execute({kind: kind === "conditionalFormat" ? "conditionalFormat.clearRanges" : "dataValidation.clearRanges",
            sheetId, ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}]})).status).toBe("committed");
        }
        const sheet = runtime.snapshot().document().sheets[sheetId];
        const rules = kind === "conditionalFormat" ? sheet.conditionalFormats! : sheet.dataValidationRules!;
        expect(rules).toHaveLength(1);
        expect(rules[0].ranges).toEqual([{start: {row: history ? 1 : 0, col: 0}, end: {row: history ? 1 : 0, col: 0}}]);
        if (history) {
          expect(rules[0].formulaBindings).toHaveLength(1);
          expect(rules[0].formulaBindings![0].bindings).toHaveLength(1);
          expect(rules[0].formulaBindings![0].bindings[0].transforms)
            .toEqual([{kind: "translate", axis: "row", sourceStart: 0, destinationStart: 1}]);
        } else expect(rules[0].formulaBindings).toBeUndefined();
        const before = runtime.snapshot();
        expect(await runtime.execute({kind: "range.shiftCells", sheetId, axis: "row", operation: "delete",
          range: {start: {row: 4, col: 4}, end: {row: 5, col: 4}}})).toMatchObject({status: "rejected", code: "invalidCellShift",
            message: "Cell deletion would partially affect a formula reference range."});
        expect(runtime.snapshot()).toBe(before); expect(runtime.snapshot().document()).toEqual(before.document());
      } finally {runtime.dispose();}
    }
  });
  it(`accepts constant insertion references beyond the grid in ${kind}`, async () => {
    const runtime = await fixture(kind, "=$E$19+$E$20>0");
    try {
      expect((await runtime.execute({kind: "range.shiftCells", sheetId, axis: "row", operation: "insert",
        range: {start: {row: 4, col: 4}, end: {row: 5, col: 4}}})).status).toBe("committed");
      const sheet = runtime.snapshot().document().sheets[sheetId];
      const rules = kind === "conditionalFormat" ? sheet.conditionalFormats! : sheet.dataValidationRules!;
      expect(rules).toHaveLength(1); expect(rules[0].formulaBindings).toBeUndefined();
      expect(rules[0].condition).toMatchObject({formula: "=$E$21+$E$22>0"});
    } finally {runtime.dispose();}
  });
  it(`allows deletion of the complete ${kind} owner with an unsafe reference`, async () => {
    const runtime = await fixture(kind, "=SUM($D$5:$F$7)>0", {row: 4, col: 4});
    try {
      const before = runtime.snapshot().document();
      const result = await runtime.execute({kind: "range.shiftCells", sheetId, axis: "row", operation: "delete",
        range: {start: {row: 4, col: 4}, end: {row: 5, col: 4}}});
      expect(result.status).toBe("committed");
      if (result.status !== "committed") throw new Error("Expected owner removal");
      await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
    } finally {runtime.dispose();}
  });
}

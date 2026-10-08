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

it("checks constant rule references without enumerating a billion covered cells", () => {
  const host = {id: "report", name: "Report"}, target = {id: "data", name: "Data"};
  const range = {start: {row: 0, col: 0}, end: {row: 999_999_999, col: 0}};
  const shift = new CellShift("insert", "row", 20, 4, 2, 4, 4);
  const budget = () => createCalculationBudget(resolveCalculationLimits({maxCellReads: 1000, maxMaterializedCells: 1000}));
  const safe = prepareCellShiftRuleBindings({ranges: [range]}, ["=Data!$E$5>0"], range.start, host, target, shift, budget());
  expect(safe.ranges).toEqual([range]);
  expect(safe.slots[0].bindings).toHaveLength(1);
  expect(() => prepareCellShiftRuleBindings({ranges: [range]}, ["=Data!$E$20>0"], range.start, host, target, shift, budget()))
    .toThrow("worksheet boundary");
});
for (const kind of ["conditionalFormat", "dataValidation"] as const) {
  it.each([
    {operation: "insert" as const, formula: "=$E$19+$E$20>0"},
    {operation: "delete" as const, formula: "=SUM($D$5:$F$7)>0"},
  ])(`rejects unsafe $operation references in ${kind} before and after binding history`, async ({operation, formula}) => {
    for (const history of [false, true]) {
      const runtime = await fixture(kind, formula);
      try {
        if (history) expect((await runtime.execute({kind: "range.shiftCells", sheetId, axis: "row", operation: "insert",
          range: {start: {row: 10, col: 8}, end: {row: 10, col: 8}}})).status).toBe("committed");
        const before = runtime.snapshot(); let publications = 0; runtime.subscribe(() => publications++);
        expect(await runtime.execute({kind: "range.shiftCells", sheetId, axis: "row", operation,
          range: {start: {row: 4, col: 4}, end: {row: 5, col: 4}}})).toMatchObject({status: "rejected", code: "invalidCellShift"});
        expect(runtime.snapshot()).toBe(before); expect(publications).toBe(0);
      } finally {runtime.dispose();}
    }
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

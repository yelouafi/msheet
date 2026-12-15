import {expect, it} from "vitest";
import type {CellRange} from "@msheet/core/types";
import {createFormulaFunctionRegistry, translateFormulaReferences} from "@msheet/formula-language";
import {canCollapseRuleFormulaBindings, canonicalizeRuleFormulaBindings} from "../features/canonical-rule-formula-bindings";
import {prepareStructuralFormulaBindings, extendStructuralFormulaBindings, readStructuralFormulaBinding} from "../features/structural-formula-bindings";
import {createCalculationBudget, resolveCalculationLimits, createUnmeteredBudget} from "../model/calculation-limits";
import {AxisSplice} from "../internal/axis-splice";
import type {StructuralFormulaBinding} from "../model/rule-formula-binding";
import {mulberry32, generateSteps, runSequence, type HarnessStep} from "./helpers/differential-sequence";

const host = {id: "sheet-1", name: "Sheet1"}, other = {id: "sheet-2", name: "Sheet2"};
const area = (row: number, endRow: number, col = 2, endCol = col): CellRange => ({start: {row, col}, end: {row: endRow, col: endCol}});
const formulas = ["=C1>5", "=C2>5", "=SUM(C1:C3)>0", "=SUM(C$1:C1)>0", "=COUNTIF(C$1:C1,C1)>1", "=$C$5>0",
  "=SUM($F$11:$F$1048576)>0", "=SUM(F11:F1048576)>0", "=Sheet2!A1>0", "=SUM(A:A)>0", "=C1048576>0"];
const budget = createUnmeteredBudget;
function enumerate(bindings: readonly StructuralFormulaBinding[]) {
  const result: [number, number, string][] = [];
  for (const b of bindings) for (let row = b.range.start.row; row <= b.range.end.row; row++)
    for (let col = b.range.start.col; col <= b.range.end.col; col++) result.push([row, col, readStructuralFormulaBinding(b, {row, col}, budget())]);
  return result.sort((a, b) => a[0] - b[0] || a[1] - b[1]);
}

it.each([["row", undefined], ["row", 200000], ["col", undefined], ["col", 200000]] as const)("L11 seeded %s canonical bindings equal exact prepare/extend replay at every cell (maxCellReads=%s)", (axis, maxCellReads) => {
  const budget = () => createCalculationBudget(resolveCalculationLimits(maxCellReads === undefined ? {} : {maxCellReads}));
  expect(formulas).toHaveLength(11);
  const coverages = [[area(0, 399)], [area(1048000, 1048575)], [area(0, 399), area(1048000, 1048575)]];
  expect(coverages).toHaveLength(3);
  let comparisons = 0;
  for (let seed = 1; seed <= 30; seed++) {
    const random = mulberry32(seed), max = axis === "row" ? 1048576 : 16384;
    for (const formula of formulas) for (const ranges of coverages) {
      let exact: readonly StructuralFormulaBinding[] | undefined, canonical: readonly StructuralFormulaBinding[] | undefined;
      // Include zero, nearby references, adjacent refs, multi-cell and domain edges.
      const indices = [0, 1, 2, 4, 10, max - 4];
      for (let step = 0; step < 1 + seed % 4; step++) {
        const index = indices[Math.floor(random() * indices.length)], count = 1 + Math.floor(random() * 3);
        const splice = new AxisSplice(random() < 0.5 ? "insert" : "delete", max, index, count);
        const target = random() < 0.3 ? other : host;
        const basis = {formula, anchor: {row: 0, col: 2}, host, target};
        exact = exact ? extendStructuralFormulaBindings(exact, target, axis, splice, budget())
          : prepareStructuralFormulaBindings(basis, ranges, axis, splice, budget());
        const edited = canonical ? extendStructuralFormulaBindings(canonical, target, axis, splice, budget())
          : prepareStructuralFormulaBindings(basis, ranges, axis, splice, budget());
        canonical = canonicalizeRuleFormulaBindings(edited, host, axis, budget());
        const expected = enumerate(exact), actual = enumerate(canonical);
        expect(actual.length, JSON.stringify({axis, seed, formula, step, index, count})).toBe(expected.length);
        expect(actual, JSON.stringify({axis, seed, formula, step, index, count, target})).toEqual(expected);
        comparisons++;
      }
    }
  }
  expect(comparisons).toBe(2475);
}, 120000);

it("L11 verifies corners when translation at the source start has already lost a reference", () => {
  const range = area(0, 9, 2, 4), splice = new AxisSplice("delete", 1048576, 20, 1);
  const exact = prepareStructuralFormulaBindings({formula: "=A1>0", anchor: {row: 0, col: 4}, host, target: host}, [range], "row", splice, budget());
  const canonical = canonicalizeRuleFormulaBindings(exact, host, "row", budget());
  expect(canonical).toHaveLength(1);
  expect(canonical[0].transforms).toHaveLength(1);
  expect(enumerate(canonical)).toEqual(enumerate(exact));
  expect(readStructuralFormulaBinding(canonical[0], {row: 0, col: 2}, budget())).toBe("=#REF!>0");
  expect(readStructuralFormulaBinding(canonical[0], {row: 9, col: 4}, budget())).toBe("=A10>0");
});

it.each(["move", "table", "copy", "lane", "generated", "detached", "nameDonor"] as const)("L11 retains ineligible %s histories exactly", history => {
  const basis = {formula: "=C2>5", anchor: {row: 0, col: 2}, host, target: host};
  const binding: StructuralFormulaBinding = {basis, range: area(0, 9), transforms: history === "move" ? [{kind: "move", relocate: false,
    sourceRange: area(30, 31, 5), targetStart: {row: 40, col: 5}, nameScope: {sourceSheetId: host.id, targetSheetId: host.id,
      sourceSheetName: host.name, targetSheetName: host.name, sourceLocalNames: [], unresolvedSourceNames: [], shadowedWorkbookNames: [], workbookQualifier: null}}]
    : history === "table" ? [{kind: "renameTableColumns", tables: [{sheetId: host.id, tableName: "T", range: area(30, 31, 5), renames: [{oldColumnName: "Old", newColumnName: "New"}]}]}]
      : history === "copy" ? [{kind: "copy", axis: "row", sourceIndex: 0}] : []};
  const edited = extendStructuralFormulaBindings([binding], host, "row", new AxisSplice("delete", 1048576, 20, 1), budget());
  const withFlags = edited.map(b => ({...b, transforms: b.transforms.map(t => t.kind !== "structural" ? t : {...t,
    ...(history === "lane" ? {lane: {start: 2, end: 2}} : history === "generated" ? {generatedRegions: []}
      : history === "detached" ? {relocate: false as const} : history === "nameDonor" ? {retainNameDonor: true as const} : {})})}));
  const canonical = canonicalizeRuleFormulaBindings(withFlags, host, "row", budget());
  expect(canonical).toHaveLength(1);
  expect(canonical).toEqual(withFlags);
  expect(enumerate(canonical)).toEqual(enumerate(withFlags));
});

it.each([[11, undefined], [11, 200000], [42, undefined], [42, 200000], [73, undefined], [73, 200000]] as const)("L16 seeded non-self whole and edge CF/DV strictly reload every edit (seed %i maxCellReads=%s)", async (seed, maxCellReads) => {
  const config = {rows: 100, cols: 26, sheets: 2, length: 50, ...(maxCellReads === undefined ? {} : {calculationLimits: {maxCellReads}})};
  const generated = generateSteps(seed, config, ["worksheetFormulaCF", "worksheetFormulaDV", "structure", "history"]);
  const steps: HarnessStep[] = generated.map(step => {
    if (step.kind !== "conditionalFormat.create" && step.kind !== "dataValidation.create") return step;
    const start = step.definition.ranges[0].start;
    const formula = translateFormulaReferences("=C2>5", start.row, start.col - 2);
    return step.kind === "conditionalFormat.create" ? {...step, definition: {...step.definition, condition: {type: "formula", formula}}}
      : {...step, definition: {...step.definition, condition: {kind: "customFormula", formula, formulaAnchor: start}}};
  });
  expect(steps).toHaveLength(50);
  const rules = steps.filter(s => s.kind === "conditionalFormat.create" || s.kind === "dataValidation.create");
  expect(rules).toHaveLength(seed === 11 ? 26 : seed === 42 ? 28 : 25);
  const prefix: HarnessStep[] = [
    {kind: "conditionalFormat.create", sheetId: host.id, definition: {ranges: [area(0, 1048575)], condition: {type: "formula", formula: "=C2>5"}, format: {bold: true}}},
    {kind: "conditionalFormat.create", sheetId: host.id, definition: {ranges: [area(10, 1048575)], condition: {type: "formula", formula: "=C12>5"}, format: {italic: true}}},
    {kind: "dataValidation.create", sheetId: host.id, definition: {ranges: [area(0, 1048575, 3)], condition: {kind: "customFormula", formula: "=D2>5", formulaAnchor: {row: 0, col: 3}}, allowBlank: true, invalidBehavior: "reject"}},
    {kind: "dataValidation.create", sheetId: host.id, definition: {ranges: [area(10, 1048575, 4)], condition: {kind: "customFormula", formula: "=E12>5", formulaAnchor: {row: 10, col: 4}}, allowBlank: true, invalidBehavior: "reject"}},
    {kind: "sheet.spliceAxis", sheetId: host.id, axis: "row", operation: "insert", index: 0, count: 1},
    {kind: "sheet.spliceAxis", sheetId: host.id, axis: "row", operation: "delete", index: 2, count: 2},
  ];
  expect(prefix).toHaveLength(6);
  const rejections: string[] = [];
  expect(await runSequence([...prefix, ...steps], config, rejections)).toBeNull();
  expect(rejections).toEqual([]);
}, 120000);


it("retains rename-name replay without a registry and rebases it with a registry", () => {
  const initial: StructuralFormulaBinding = {range: area(0, 4), basis: {formula: "=Rate+C1", anchor: {row: 0, col: 2}, host, target: host},
    transforms: [{kind: "renameName", oldName: "Rate", newName: "Limit", scope: {kind: "workbook"}, workbookName: null,
      sheets: [{...host, hasLocalName: false}]}]};
  const edited = extendStructuralFormulaBindings([initial], host, "row", new AxisSplice("delete", 1048576, 20, 1), budget());
  expect(edited).toHaveLength(1);
  expect(canonicalizeRuleFormulaBindings(edited, host, "row", budget())).toEqual(edited);
  const registry = createFormulaFunctionRegistry([], {includeDefaultPacks: false});
  expect(canonicalizeRuleFormulaBindings(edited, host, "row", budget(), registry)).toEqual([{range: area(0, 4),
    basis: {formula: "=Limit+C1", anchor: {row: 0, col: 2}, host, target: host}, transforms: []}]);
});

it("collapses all slots together and retains distinct reference hosts", () => {
  const binding: StructuralFormulaBinding = {range: area(0, 4), basis: {formula: "=C1", anchor: {row: 0, col: 2}, host, target: host}, transforms: []};
  const slots = [{formula: "=C1", bindings: [binding]}, {formula: "=D1", bindings: [{...binding, basis: {...binding.basis, formula: "=#REF!"}}]}];
  expect(slots).toHaveLength(2);
  expect(canCollapseRuleFormulaBindings(slots.slice(0, 1), host, {row: 0, col: 2}, budget())).toBe(true);
  expect(canCollapseRuleFormulaBindings(slots, host, {row: 0, col: 2}, budget())).toBe(false);
  const edited = extendStructuralFormulaBindings([{...binding, basis: {...binding.basis, referenceHost: other}}], host, "row",
    new AxisSplice("delete", 1048576, 20, 1), budget());
  expect(edited).toHaveLength(1);
  expect(canonicalizeRuleFormulaBindings(edited, host, "row", budget())).toEqual(edited);
});


it("never collapses a transform-free binding whose basis anchor is off its start", () => {
  const slots = [{formula: "=C1", bindings: [{range: area(0, 4), basis: {formula: "=C1", anchor: {row: 0, col: 4}, host, target: host}, transforms: []}]}];
  expect(slots).toHaveLength(1); expect(slots[0].bindings).toHaveLength(1);
  expect(canCollapseRuleFormulaBindings(slots, host, {row: 0, col: 2}, budget())).toBe(false);
});


it.each(["row", "col"] as const)("L11 off-start second-area anchor keeps references valid only inside coverage (%s)", axis => {
  const ranges = axis === "row" ? [area(4, 9), area(0, 3)] : [area(2, 2, 4, 9), area(2, 2, 0, 3)];
  const anchor = axis === "row" ? {row: 1, col: 2} : {row: 2, col: 1};
  const formula = axis === "row" ? "=SUM(C1:C1048576)>0" : "=SUM(A3:XFD3)>0";
  const original = ranges.map(range => ({range, basis: {formula, anchor, host, target: host}, transforms: []}));
  const exact = extendStructuralFormulaBindings(original, host, axis, new AxisSplice("delete", axis === "row" ? 1048576 : 16384, 20, 1), budget());
  const canonical = canonicalizeRuleFormulaBindings(exact, host, axis, budget());
  expect(enumerate(exact)).toHaveLength(10);
  expect(enumerate(canonical)).toEqual(enumerate(exact));
  expect(enumerate(canonical).find(([row, col]) => axis === "row" ? row === 1 : col === 1)?.[2]).toBe(formula);
});

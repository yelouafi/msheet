import {expect, it} from "vitest";
import type {CellRange, CellCoord} from "@msheet/core/types";
import {createFormulaFunctionRegistry} from "@msheet/formula-language";
import {CellShift} from "../internal/cell-shift";
import {canonicalizeCellShiftRuleFormulaBindings, cellShiftRuleFormulaRegions} from "../features/canonical-rule-formula-bindings";
import {extendCellShiftFormulaBindings, shiftCapturedFormulaBindingReferences} from "../features/cell-shift-formula-bindings";
import {preflightMoveRuleBindings} from "../features/preflight-move-rule-bindings";
import {resolveStructuralFormulaBindingState} from "../features/structural-formula-bindings";
import {createCalculationBudget, resolveCalculationLimits, createUnmeteredBudget} from "../model/calculation-limits";
import type {StructuralFormulaBinding} from "../model/rule-formula-binding";
import type {Immutable} from "../internal/owned-data";
import {mulberry32, runSequence, type HarnessStep} from "./helpers/differential-sequence";

const host = {id: "sheet-1", name: "Sheet1"}, other = {id: "sheet-2", name: "Sheet2"};
const area = (r: number, c: number, er = r, ec = c): CellRange => ({start: {row: r, col: c}, end: {row: er, col: ec}});
const budget = createUnmeteredBudget, registry = createFormulaFunctionRegistry([], {includeDefaultPacks: false});
const formulas = ["=C1>5", "=C2>5", "=B2>5", "=SUM(B1:D1)>5", "=SUM(C$1:C1)>0", "=$C$3>0", "=SUM(C:C)>0", "=Sheet2!C1>0",
  "=C1048576>0", "=SUM($F$11:$F$1048576)>0", "=B5>0", "=SUM(Sheet1!C1:Sheet2!C1)>0", "=SUM(C1:C$25)>0", "=SUM(A1:A1048576)>0"];
function exhaustive(bindings: readonly Immutable<StructuralFormulaBinding>[]) {
  const states = new Map<string, ReturnType<typeof resolveStructuralFormulaBindingState>>();
  try {
    for (const b of bindings) for (let row = b.range.start.row; row <= b.range.end.row; row++)
      for (let col = b.range.start.col; col <= b.range.end.col; col++) {
        const key = `${row}:${col}`;
        if (states.has(key)) throw Error("overlapping bindings");
        states.set(key, resolveStructuralFormulaBindingState(b, {row, col}, budget(), registry));
      }
    return {states};
  } catch (error) {return {states, error};}
}

it("C11 seeded lane canonicalization and captured region validation equal exact replay at every cell", () => {
  expect(formulas).toHaveLength(14);
  const coverages = [[area(0, 2, 399)], [area(1048000, 2, 1048575)], [area(0, 2, 399), area(1048000, 2, 1048575)], [area(0, 0, 39, 5)], [area(0, 16360, 5, 16383)]];
  expect(coverages).toHaveLength(5);
  let cases = 0, capturedRejected = 0;
  for (let seed = 1; seed <= 30; seed++) {
    const random = mulberry32(seed), axis = seed % 2 ? "row" : "col", size = axis === "row" ? 1048576 : 16384;
    const kind = seed % 4 < 2 ? "insert" : "delete", count = 1 + seed % 3;
    const index = [0, 1, 3, 4, 5, 10, 24, size - count - 1, size - count][(seed - 1) % 9];
    const laneStart = Math.floor(random() * 5), laneWidth = 1 + seed % 3;
    const shift = new CellShift(kind, axis, size, index, count, laneStart, laneStart + laneWidth - 1);
    for (const formula of formulas) for (const ranges of coverages) for (const foreign of [false, true]) {
      // Off-start anchors deliberately preserve endpoints that disappear when
      // first translated to a coverage edge.
      const anchor: CellCoord = seed % 3 ? {...ranges[0].start, row: ranges[0].start.row + 1, col: ranges[0].start.col + 1} : ranges[0].start;
      const current = ranges.map(range => ({range, basis: {formula, anchor, host, target: foreign ? other : host}, transforms: []}));
      const target = foreign ? other : host;
      const exact = extendCellShiftFormulaBindings(current, target, shift, budget());
      const expected = exhaustive(exact), context = JSON.stringify({seed, formula, ranges, foreign, axis, kind, index, count, laneStart, laneWidth});
      expect(expected.error, context).toBeUndefined();
      const canonical = canonicalizeCellShiftRuleFormulaBindings(exact, host, budget(), registry);
      const actual = exhaustive(canonical);
      expect(actual.error, context).toBeUndefined();
      expect(actual.states.size, context).toBe(expected.states.size);
      expect(actual.states, context).toEqual(expected.states);
      const detached: StructuralFormulaBinding[] = current.map(b => ({...b, transforms: [{kind: "structural" as const, relocate: false as const, axis, target,
        sourceStart: b.range.start[axis], destinationStart: b.range.start[axis], lane: {start: laneStart, end: laneStart + laneWidth - 1},
        splice: {kind, size, index, count}}]}));
      const capturedExpected = exhaustive(detached);
      let error: unknown;
      try {preflightMoveRuleBindings([{formula, bindings: detached}], registry, budget(), true);} catch (e) {error = e;}
      expect(!!error, context).toBe(!!capturedExpected.error);
      if (capturedExpected.error) capturedRejected++;
      else {
        const result = shiftCapturedFormulaBindingReferences(current, target, shift, budget(), registry);
        const actualCaptured = exhaustive(result);
        expect(actualCaptured.error, context).toBeUndefined();
        expect(actualCaptured.states.size, context).toBe(capturedExpected.states.size);
        expect(actualCaptured.states, context).toEqual(capturedExpected.states);
      }
      cases++;
    }
  }
  expect(cases).toBe(4200);
  expect(capturedRejected).toBe(69);
}, 120000);

it("C10 ineligible generated-region whole lanes retain maxCellReads rejection", () => {
  const range = area(0, 2, 1048575), formula = "=C2>5";
  const pre: StructuralFormulaBinding = {range, basis: {formula, anchor: range.start, host, target: host}, transforms: [
    {kind: "structural", axis: "row", sourceStart: 0, destinationStart: 0, target: other,
      splice: {kind: "delete", size: 1048576, index: 2, count: 1}, generatedRegions: []},
  ]};
  const post = extendCellShiftFormulaBindings([pre], host, new CellShift("insert", "row", 1048576, 4, 1, 2, 2), budget());
  expect(post).toHaveLength(3);
  expect(post.map(b => cellShiftRuleFormulaRegions(b, host, budget(), registry))).toEqual([null, null, null]);
  expect(() => preflightMoveRuleBindings([{formula, bindings: post}], registry, budget(), true)).toThrow("Calculation limit exceeded: maxCellReads");
});

it("C10 rejects captured whole unions with ineligible histories before instance replay", () => {
  const formula = "=C2>5", range = area(0, 2, 1048575);
  const pre: StructuralFormulaBinding = {range, basis: {formula, anchor: range.start, host, target: host}, transforms: [
    {kind: "structural", axis: "row", sourceStart: 0, destinationStart: 0, target: other,
      splice: {kind: "delete", size: 1048576, index: 2, count: 1}, generatedRegions: []},
  ]};
  const shift = new CellShift("insert", "row", 1048576, 4, 1, 2, 2);
  const partitioned = extendCellShiftFormulaBindings([pre], host, shift, budget());
  expect(partitioned).toHaveLength(3);
  for (const limits of [{maxExpressionSteps: 1}, {}, {maxCellReads: 200000}])
    expect(() => shiftCapturedFormulaBindingReferences(partitioned, host, shift,
      createCalculationBudget(resolveCalculationLimits(limits)), registry)).toThrow("Calculation limit exceeded: maxCellReads");
});

it.each([11, 42, 73])("C12 seeded cell shifts over whole and edge rules strictly reload without rejections (seed=%s)", async seed => {
  const config = {rows: 100, cols: 26, sheets: 2, length: 30, calculationLimits: {maxCellReads: 200000}};
  const prefix: HarnessStep[] = [
    {kind: "conditionalFormat.create", sheetId: host.id, definition: {ranges: [area(0, 2, 1048575)], condition: {type: "formula", formula: "=C2>5"}, format: {bold: true}}},
    {kind: "conditionalFormat.create", sheetId: host.id, definition: {ranges: [area(10, 2, 1048575)], condition: {type: "formula", formula: "=C12>5"}, format: {italic: true}}},
    {kind: "dataValidation.create", sheetId: host.id, definition: {ranges: [area(0, 3, 1048575)], condition: {kind: "customFormula", formula: "=D2>0", formulaAnchor: {row: 0, col: 3}}, allowBlank: true, invalidBehavior: "warn"}},
  ];
  const random = mulberry32(seed);
  const shifts: HarnessStep[] = Array.from({length: 30}, (_, i) => {
    const axis = i % 2 ? "row" : "col", count = 1 + Math.floor(random() * 3), index = 1 + Math.floor(random() * 12), lane = Math.floor(random() * 5);
    return {kind: "range.shiftCells", sheetId: i % 5 ? host.id : other.id, axis: axis === "row" ? "row" : "column", operation: i % 4 < 2 ? "insert" : "delete",
      range: axis === "row" ? area(index, lane, index + count - 1, lane + count - 1) : area(lane, index, lane + count - 1, index + count - 1)};
  });
  expect(prefix).toHaveLength(3); expect(shifts).toHaveLength(30);
  const rejections: string[] = [];
  expect(await runSequence([...prefix, ...shifts], config, rejections)).toBeNull();
  expect(rejections).toEqual([]);
}, 120000);

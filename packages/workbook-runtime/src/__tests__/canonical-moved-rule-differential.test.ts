import {expect, it} from "vitest";
import type {CellRange} from "@msheet/core/types";
import {createFormulaFunctionRegistry} from "@msheet/formula-language";
import {canonicalizeMovedRuleFormulaBindings, movedRuleFormulaPair, movedRuleFormulaRegions} from "../features/canonical-rule-formula-bindings";
import {moveRuleFormulaBindings} from "../features/move-rule-formula-bindings";
import {createRuleFormulaSlots} from "../features/create-rule-formula-slots";
import {createMoveFormulaNameScope} from "../features/move-formula-name-scope";
import {preflightMoveRuleBindings} from "../features/preflight-move-rule-bindings";
import {resolveStructuralFormulaBindingState} from "../features/structural-formula-bindings";
import {createCalculationBudget, resolveCalculationLimits, createUnmeteredBudget} from "../model/calculation-limits";
import type {StructuralFormulaBinding} from "../model/rule-formula-binding";
import {mulberry32, generateSteps, runSequence, type HarnessStep} from "./helpers/differential-sequence";

const host = {id: "sheet-1", name: "Sheet1", rows: 100, cols: 26}, other = {...host, id: "sheet-2", name: "Sheet2"};
const area = (r: number, c: number, er = r, ec = c): CellRange => ({start: {row: r, col: c}, end: {row: er, col: ec}});
const budget = createUnmeteredBudget, registry = createFormulaFunctionRegistry([], {includeDefaultPacks: false});
const formulas = ["=C1>5", "=C2>5", "=E1>5", "=SUM(C1:C3)>0", "=SUM(C$1:C1)>0", "=$C$3>0", "=SUM(C:C)>0", "=Sheet2!C1>0",
  "=SUM($F$11:$F$1048576)>0", "=C1048576>0", "=B5>0", "=COUNTIF(C$1:C1,C1)>1"];
function cells(ranges: readonly CellRange[], visit: (cell: {row: number; col: number}) => void) {
  for (const range of ranges) for (let row = range.start.row; row <= range.end.row; row++)
    for (let col = range.start.col; col <= range.end.col; col++) visit({row, col});
}
function exhaustive(bindings: readonly StructuralFormulaBinding[]) {
  const states: ReturnType<typeof resolveStructuralFormulaBindingState>[] = [];
  let error: unknown;
  // Continue after errors: membership/throw-ness must be covered at every cell.
  for (const b of bindings) cells([b.range], cell => {
    try {states.push(resolveStructuralFormulaBindingState(b, cell, budget(), registry));} catch (e) {error ??= e;}
  });
  return {states, error};
}

it("M10 keeps mixed-absolute crossing cuts for C$1:C1 in the shared region grid", () => {
  const source = area(19, 0, 20), range = area(0, 2, 39);
  const nameScope = createMoveFormulaNameScope([], [host, other], host.id, host.id, null, budget());
  const pre: StructuralFormulaBinding = {range, basis: {formula: "=SUM(C$1:C1)>0", anchor: range.start,
    host: {id: host.id, name: host.name}, target: {id: host.id, name: host.name}}, transforms: []};
  const post: StructuralFormulaBinding = {...pre, transforms: [{kind: "move", sourceRange: source,
    targetStart: {row: 29, col: 1}, relocate: false, nameScope}]};
  const expected = [area(0, 2), area(1, 2, 10), area(11, 2, 18), area(19, 2, 20), area(21, 2, 28), area(29, 2), area(30, 2), area(31, 2, 39)];
  expect(movedRuleFormulaRegions({pre, post}, host, budget(), registry)).toEqual(expected);
  const canonical = canonicalizeMovedRuleFormulaBindings([{pre, post}], host, budget(), registry);
  expect(canonical).toHaveLength(8);
  expect(canonical.map(b => ({range: b.range, formula: b.basis.formula, transforms: b.transforms}))).toEqual(expected.map((range, i) => ({range,
    formula: ["=SUM(C$1:C1)>0", "=SUM(C$1:C2)>0", "=SUM(C$1:C12)>0", "=SUM(C$1:C20)>0", "=SUM(C$1:C22)>0", "=SUM(C$1:C30)>0", "=SUM(C$1:C31)>0", "=SUM(C$1:C32)>0"][i], transforms: []})));
});

it.each([undefined, 200000])("M10 seeded move regions equal exact replay and exhaustive preflight at every cell (maxCellReads=%s)", maxCellReads => {
  const budget = () => createCalculationBudget(resolveCalculationLimits(maxCellReads === undefined ? {} : {maxCellReads}));
  expect(formulas).toHaveLength(12);
  const coverages = [[area(0, 2, 399)], [area(1048000, 2, 1048575)], [area(0, 2, 399), area(1048000, 2, 1048575)], [area(0, 0, 39, 5)]];
  expect(coverages).toHaveLength(4);
  let cases = 0, successful = 0, rejected = 0;
  for (let seed = 1; seed <= 30; seed++) {
    const random = mulberry32(seed), row = [0, 1, 2, 4, 10, 1048000][Math.floor(random() * 6)];
    // Include disjoint, overlapping, overwrite, source containment, strip cuts,
    // cross-sheet and worksheet-wide cuts. Seeds vary size and displacement.
    const sources = [area(row, 2, row + 1 + seed % 4), area(row, 0, row + 4), area(0, 2, 1048575), area(4, 0, 4, 16383),
      area(row, seed % 6, row + 2, Math.min(5, seed % 6 + 1)), area(0, 2, 4)];
    const source = sources[(seed - 1) % sources.length], target = seed % 5 === 0 ? other : host;
    const start = source.end.row === 1048575 ? {row: 0, col: 4} : source.end.col === 16383 ? {row: 7, col: 0}
      : {row: seed % 3 === 0 ? row + 1 : seed % 3 === 1 ? 49 : row, col: seed % 4 === 0 ? 2 : 4};
    const scope = createMoveFormulaNameScope([], [host, other], host.id, target.id, null, budget());
    const move = {bounds: {topLeft: source.start, bottomRight: {row: source.end.row === 1048575 ? 99 : source.end.row, col: source.end.col === 16383 ? 25 : source.end.col}},
      formulaBounds: {topLeft: source.start, bottomRight: source.end}, start, nameScope: scope};
    for (const formula of formulas) for (const ranges of coverages) {
      const original = createRuleFormulaSlots([formula], ranges, ranges[0].start, host, budget())!;
      for (const relocate of [false, true]) {
        const before = relocate ? ranges.map(r => ({start: {row: Math.max(r.start.row, source.start.row), col: Math.max(r.start.col, source.start.col)},
          end: {row: Math.min(r.end.row, source.end.row), col: Math.min(r.end.col, source.end.col)}}))
          .filter(r => r.start.row <= r.end.row && r.start.col <= r.end.col) : ranges;
        if (!before.length) continue;
        const delta = relocate ? {row: start.row - source.start.row, col: start.col - source.start.col} : {row: 0, col: 0};
        const offset = (p: {row: number; col: number}) => ({row: p.row + delta.row, col: p.col + delta.col});
        const coverage = before.map(r => ({start: offset(r.start), end: offset(r.end)})), placementHost = relocate ? target : host;
        const exact = before.map((_r, i) => ({...original[0].bindings[0], range: coverage[i],
          basis: {...original[0].bindings[0].basis, host: {id: placementHost.id, name: placementHost.name}},
          transforms: [{kind: "move" as const, sourceRange: source, targetStart: start, relocate, nameScope: scope}]}));
        const expected = exhaustive(exact), context = JSON.stringify({seed, formula, ranges, source, start, target: target.id, relocate});
        let preflightError: unknown;
        try {preflightMoveRuleBindings([{formula, bindings: exact}], registry, budget());} catch (e) {preflightError = e;}
        expect(!!preflightError, context).toBe(!!expected.error);
        if (expected.error) {rejected++; cases++; continue;}
        const replay = moveRuleFormulaBindings(original, {kind: relocate ? "moved" : "retained", ranges: coverage, host: placementHost}, move, budget(), registry);
        expect(replay).toHaveLength(1); expect(replay[0].bindings).toHaveLength(coverage.length);
        const canonical = canonicalizeMovedRuleFormulaBindings(replay[0].bindings.map(b => movedRuleFormulaPair(b)!), placementHost, budget(), registry);
        expect(canonical.length, context).toBeGreaterThan(0);
        let index = 0;
        cells(coverage, cell => {
          const matches = canonical.filter(b => cell.row >= b.range.start.row && cell.row <= b.range.end.row && cell.col >= b.range.start.col && cell.col <= b.range.end.col);
          expect(matches, context).toHaveLength(1);
          expect(resolveStructuralFormulaBindingState(matches[0], cell, budget(), registry), context).toEqual(expected.states[index++]);
        });
        expect(index, context).toBe(coverage.reduce((n, r) => n + (r.end.row - r.start.row + 1) * (r.end.col - r.start.col + 1), 0));
        successful++; cases++;
      }
    }
  }
  expect({cases, successful, rejected}).toEqual({cases: 2340, successful: 2058, rejected: 282});
}, 120000);

it.each([false, true])("retains preserveReferenceHost programs even when all corner formula texts translate (cross=%s)", cross => {
  const destination = cross ? other : host;
  const source = area(0, 2, 4), range = area(0, 4, 4);
  const scope = createMoveFormulaNameScope([], [host, other], host.id, destination.id, null, budget());
  const post: StructuralFormulaBinding = {range, basis: {formula: "=C1", anchor: source.start, host: destination, target: host},
    transforms: [{kind: "move", relocate: true, preserveReferenceHost: true, sourceRange: source, targetStart: range.start, nameScope: scope}]};
  expect(canonicalizeMovedRuleFormulaBindings([movedRuleFormulaPair(post)!], destination, budget(), registry)).toEqual([post]);
  expect(resolveStructuralFormulaBindingState(post, range.start, budget(), registry).host).toEqual({id: host.id, name: host.name});
});

it.each([[11, undefined], [42, undefined], [73, undefined], [11, 200000], [42, 200000], [73, 200000]] as const)("M11 seeded moves over existing whole and edge rules strictly reload (seed=%s maxCellReads=%s)", async (seed, maxCellReads) => {
  const config = {rows: 100, cols: 26, sheets: 2, length: 30, ...(maxCellReads === undefined ? {} : {calculationLimits: {maxCellReads}})};
  const prefix: HarnessStep[] = [
    {kind: "conditionalFormat.create", sheetId: host.id, definition: {ranges: [area(0, 2, 1048575)], condition: {type: "formula", formula: "=C2>5"}, format: {bold: true}}},
    {kind: "conditionalFormat.create", sheetId: host.id, definition: {ranges: [area(10, 2, 1048575)], condition: {type: "formula", formula: "=C12>5"}, format: {italic: true}}},
    {kind: "dataValidation.create", sheetId: host.id, definition: {ranges: [area(0, 3, 1048575)], condition: {kind: "customFormula", formula: "=D2>0", formulaAnchor: {row: 0, col: 3}}, allowBlank: true, invalidBehavior: "warn"}},
  ];
  expect(prefix).toHaveLength(3);
  const moves = generateSteps(seed, config, ["move"]);
  expect(moves).toHaveLength(30);
  const rejections: string[] = [];
  expect(await runSequence([...prefix, ...moves], config, rejections)).toBeNull();
  expect(rejections.filter(entry => !entry.endsWith(":unchanged"))).toEqual([]);
  expect(rejections).toEqual(seed === 11 ? ["5:unchanged", "7:unchanged", "8:unchanged", "10:unchanged", "12:unchanged", "20:unchanged", "24:unchanged", "26:unchanged", "28:unchanged", "29:unchanged", "31:unchanged"]
    : seed === 42 ? ["4:unchanged", "6:unchanged", "7:unchanged", "8:unchanged", "10:unchanged", "12:unchanged", "17:unchanged", "18:unchanged", "20:unchanged", "21:unchanged", "23:unchanged", "24:unchanged", "26:unchanged", "28:unchanged", "30:unchanged", "31:unchanged", "32:unchanged"]
      : ["5:unchanged", "6:unchanged", "7:unchanged", "9:unchanged", "11:unchanged", "12:unchanged", "14:unchanged", "15:unchanged", "16:unchanged", "17:unchanged", "18:unchanged", "19:unchanged", "20:unchanged", "21:unchanged", "22:unchanged", "23:unchanged", "24:unchanged", "26:unchanged", "29:unchanged", "31:unchanged", "32:unchanged"]);
}, 120000);


it.each([
  {formula: "=SUM(C1:C1048576)>0", ranges: [area(4, 2, 9), area(0, 2, 2)], anchor: {row: 1, col: 2}},
  {formula: "=SUM(Sheet1!C1:Sheet2!C1)>0", ranges: [area(0, 0, 99)], anchor: {row: 0, col: 0}},
  {formula: "=SUM(C10:C$25)", ranges: [area(9, 0, 14)], anchor: {row: 9, col: 0}},
  {formula: "=SUM(C1:C$25)", ranges: [area(0, 0, 39)], anchor: {row: 0, col: 0}},
  {formula: "=SUM(C1:C$20)", ranges: [area(0, 0, 39)], anchor: {row: 0, col: 0}},
])("M10 off-start and mixed endpoint preflight equals exhaustive replay ($formula)", ({formula, ranges, anchor}) => {
  for (let seed = 1; seed <= 30; seed++) {
    const source = seed === 1 ? area(19, 2, 24) : seed === 2 ? area(19, 2, 20) : area(seed - 1, 2, seed + 2);
    const targetStart = seed === 1 ? {row: 9, col: 2} : {row: seed - 1, col: 4};
    const scope = createMoveFormulaNameScope([], [host, other], host.id, host.id, null, budget());
    const slots = createRuleFormulaSlots([formula], ranges, anchor, host, budget())!;
    expect(slots).toHaveLength(1); expect(slots[0].bindings).toHaveLength(formula === "=SUM(C1:C1048576)>0" ? 2 : 1);
    const post = slots[0].bindings.map(b => ({...b, transforms: [{kind: "move" as const, sourceRange: source, targetStart, relocate: false, nameScope: scope}]}));
    const expected = exhaustive(post), context = JSON.stringify({formula, seed});
    let error: unknown;
    try {preflightMoveRuleBindings([{formula, bindings: post}], registry, budget());} catch (e) {error = e;}
    expect(!!error, context).toBe(!!expected.error);
    if (expected.error) continue;
    const canonical = canonicalizeMovedRuleFormulaBindings(post.map(b => movedRuleFormulaPair(b)!), host, budget(), registry);
    const actual = exhaustive(canonical);
    expect(actual.error, context).toBeUndefined();
    expect(actual.states, context).toEqual(expected.states);
    expect(actual.states).toHaveLength(formula === "=SUM(C1:C1048576)>0" ? 9 : formula.includes("Sheet2") ? 100 : formula.includes("C10") ? 6 : 40);
  }
});


it("M10 strip-shrink equality keeps A10 safe but rejects the throwing A11 interior", () => {
  const formula = "=SUM(C10:C$25)", range = area(9, 0, 14);
  const nameScope = createMoveFormulaNameScope([], [host, other], host.id, host.id, null, budget());
  const identity = {id: host.id, name: host.name};
  const post: StructuralFormulaBinding = {range, basis: {formula, anchor: range.start, host: identity, target: identity}, transforms: [
    {kind: "move", sourceRange: area(19, 2, 24), targetStart: {row: 9, col: 2}, relocate: false, nameScope},
  ]};
  expect(resolveStructuralFormulaBindingState(post, range.start, budget(), registry).formula).toBe("=SUM(C10:C$19)");
  expect(() => resolveStructuralFormulaBindingState(post, {row: 10, col: 0}, budget(), registry)).toThrow("Cannot safely update");
  expect(exhaustive([post]).states).toHaveLength(1);
  expect(() => preflightMoveRuleBindings([{formula, bindings: [post]}], registry, budget())).toThrow("Cannot safely update");
});

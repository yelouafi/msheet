import {expect, it} from "vitest";
import {CellEditor} from "../internal/cell-store";
import type {AuthoredCell} from "../model/workbook";
import {inspectCellMerge, planCellMerge, type CellMergeInput} from "../features/cell-merge-plan";
import {createCalculationBudget, DEFAULT_CALCULATION_LIMITS} from "../model/calculation-limits";

it("matches merge execution eligibility and discard semantics over stored cells, existing merges and blockers", () => {
  const editor = new CellEditor<AuthoredCell>(null);
  for (let row = 0; row < 5; row++) for (let col = 0; col < 5; col++)
    if ((row + col) % 3 === 0) editor.set(row, col, {content: {kind: "literal", input: "", value: null}, format: {bold: true}});
  const cells = editor.finish().cells;
  const range = {start: {row: 0, col: 0}, end: {row: 4, col: 4}};
  const inputs: CellMergeInput[] = [
    {cells, calculated: null, merges: {}, blocked: [], grid: {rows: 5, cols: 5}},
    {cells, calculated: null, merges: {"0:0": {start: {row: 0, col: 0}, end: {row: 0, col: 4}}}, blocked: [], grid: {rows: 5, cols: 5}},
    {cells, calculated: null, merges: {"0:0": range}, blocked: [], grid: {rows: 5, cols: 5}},
    {cells, calculated: null, merges: {}, blocked: [range], grid: {rows: 5, cols: 5}},
  ];
  for (const input of inputs) for (const mode of ["all", "horizontal", "vertical"] as const) {
    const budget = () => createCalculationBudget(DEFAULT_CALCULATION_LIMITS);
    let plan: ReturnType<typeof planCellMerge>;
    try {plan = planCellMerge(input, range, mode, budget());}
    catch {expect(() => inspectCellMerge(input, range, mode, budget())).toThrow(TypeError); continue;}
    expect(inspectCellMerge(input, range, mode, budget())).toEqual({changed: plan.targets.length > 0, requiresDiscard: plan.covered.length > 0});
  }
});

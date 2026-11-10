import type {CellCoord, SelectionRange} from "@msheet/core/types";
import {translateFormulaReferences, type FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import {AxisSplice} from "../internal/axis-splice";
import {ownData, type Immutable} from "../internal/owned-data";
import type {CalculationBudget} from "../model/calculation-limits";
import type {RuleFormulaBindingSlot, StructuralFormulaBinding} from "../model/rule-formula-binding";
import {partitionStructuralFormulaAxis} from "./structural-formula-partitions";
import {resolveStructuralFormulaBindingState} from "./structural-formula-bindings";

type Host = StructuralFormulaBinding["basis"]["host"];
const sameHost = (a: Host, b: Host) => a.id === b.id && a.name === b.name;
const translate = (formula: string, from: Immutable<CellCoord>, to: Immutable<CellCoord>, budget: CalculationBudget) => {
  budget.charge("maxExpressionSteps", formula.length);
  return translateFormulaReferences(formula, to.row - from.row, to.col - from.col);
};

/** Only the just-appended whole-axis edit, optionally followed by its donor
 * copy, can be proven by these cuts. Older coordinate/table programs stay exact. */
function eligibleEdit(binding: Immutable<StructuralFormulaBinding>, registry?: FormulaFunctionRegistryReadView) {
  const transforms = binding.transforms;
  const copy = transforms[transforms.length - 1]?.kind === "copy" ? transforms[transforms.length - 1] : undefined;
  const index = transforms.length - (copy ? 2 : 1), step = transforms[index];
  if (!step || step.kind !== "structural" || step.lane || step.relocate === false || step.retainNameDonor || step.generatedRegions) return null;
  for (let i = 0; i < index; i++) {
    const kind = transforms[i].kind;
    if (kind === "renameName" ? !registry : !["renameSheet", "renameWorkbook", "renameTable", "deleteSheet"].includes(kind)) return null;
  }
  return {step, index, copy: copy?.kind === "copy" ? copy : undefined};
}

/** Semantic rebasing after CF/DV whole-axis edits; never called by decoding or
 * defined names. Verification is deliberately conservative: a failed rectangle
 * retains the exact replay, restricted to that rectangle. */
export function canonicalizeRuleFormulaBindings(bindings: readonly Immutable<StructuralFormulaBinding>[], host: Host,
  axis: "row" | "col", budget: CalculationBudget, registry?: FormulaFunctionRegistryReadView) {
  const result: Immutable<StructuralFormulaBinding>[] = [];
  for (const binding of bindings) {
    budget.charge("maxCellReads", 1);
    const eligible = eligibleEdit(binding, registry);
    if (!eligible || eligible.step.axis !== axis) { result.push(binding); continue; }
    const {step, index, copy} = eligible;
    const splice = new AxisSplice(step.splice.kind, step.splice.size, step.splice.index, step.splice.count);
    const displacement = step.destinationStart - step.sourceStart;
    // Structural cuts live in source space. Donor cuts describe translation
    // from the already-projected donor into the inherited destination band.
    const sourceRange = copy ? {start: {...binding.range.start, [axis]: copy.sourceIndex}, end: {...binding.range.end, [axis]: copy.sourceIndex}}
      : {start: {...binding.range.start, [axis]: binding.range.start[axis] - displacement},
        end: {...binding.range.end, [axis]: binding.range.end[axis] - displacement}};
    const prefix = {...binding, range: sourceRange, transforms: binding.transforms.slice(0, copy ? index + 1 : index)};
    const source = resolveStructuralFormulaBindingState(prefix, sourceRange.start, budget, registry);
    if (!sameHost(source.host, source.cellHost) || !sameHost(source.host, host)) { result.push(binding); continue; }
    const offset = copy ? 0 : displacement;
    const cuts = partitionStructuralFormulaAxis({formula: source.formula, anchor: sourceRange.start, host: source.host, target: step.target,
      start: binding.range.start[axis] - offset, end: binding.range.end[axis] - offset}, axis, splice, budget, !!copy);
    for (let i = 0; i + 1 < cuts.length; i++) {
      const range: SelectionRange = {start: {...binding.range.start, [axis]: cuts[i] + offset},
        end: {...binding.range.end, [axis]: cuts[i + 1] - 1 + offset}};
      const first = resolveStructuralFormulaBindingState(binding, range.start, budget, registry);
      let uniform = sameHost(first.host, host) && sameHost(first.cellHost, host);
      for (const q of [{row: range.start.row, col: range.end.col}, {row: range.end.row, col: range.start.col}, range.end]) {
        if (q.row === range.start.row && q.col === range.start.col) continue;
        const state = resolveStructuralFormulaBindingState(binding, q, budget, registry);
        if (!sameHost(state.host, host) || !sameHost(state.cellHost, host)
          || state.formula !== translate(first.formula, range.start, q, budget)) uniform = false;
      }
      budget.charge("maxMaterializedCells", 1);
      result.push(uniform ? {range, basis: {formula: first.formula, anchor: range.start, host, target: step.target}, transforms: []}
        : {...binding, range});
    }
  }
  const other = axis === "row" ? "col" : "row";
  result.sort((a, b) => {budget.charge("maxDependencyEdges", 1); return a.range.start[other] - b.range.start[other]
    || a.range.end[other] - b.range.end[other] || a.range.start[axis] - b.range.start[axis];});
  const merged: Immutable<StructuralFormulaBinding>[] = [];
  for (const b of result) {
    const a = merged[merged.length - 1];
    if (a && !a.transforms.length && !b.transforms.length && !a.basis.referenceHost && !b.basis.referenceHost
      && a.range.end[axis] + 1 === b.range.start[axis] && a.range.start[other] === b.range.start[other] && a.range.end[other] === b.range.end[other]
      && sameHost(a.basis.host, b.basis.host) && sameHost(a.basis.target, b.basis.target)
      && translate(a.basis.formula, a.basis.anchor, b.range.start, budget) === b.basis.formula) {
      merged[merged.length - 1] = {...a, range: {start: a.range.start, end: b.range.end}};
    } else merged.push(b);
  }
  return ownData(merged);
}

/** A rule is unbound only when every slot agrees with the projected editable
 * label. Earlier rectangles also require the reverse check to retain tombstones. */
export function canCollapseRuleFormulaBindings(slots: readonly Immutable<RuleFormulaBindingSlot>[], host: Host,
  anchor: Immutable<CellCoord>, budget: CalculationBudget) {
  return slots.every(slot => slot.bindings.every(b => {
    budget.charge("maxCellReads", 1);
    return !b.transforms.length && b.basis.anchor.row === b.range.start.row && b.basis.anchor.col === b.range.start.col
      && !b.basis.referenceHost && sameHost(b.basis.host, host)
      && translate(slot.formula, anchor, b.range.start, budget) === b.basis.formula
      && (anchor.row <= b.range.start.row && anchor.col <= b.range.start.col
        || translate(b.basis.formula, b.range.start, anchor, budget) === slot.formula);
  }));
}

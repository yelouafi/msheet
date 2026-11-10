import type {CellCoord, SelectionRange} from "@msheet/core/types";
import {moveReferenceCriticalCoordinates, translateFormulaReferences, type FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import {CellShift} from "../internal/cell-shift";
import {AxisSplice} from "../internal/axis-splice";
import {ownData, type Immutable} from "../internal/owned-data";
import type {CalculationBudget} from "../model/calculation-limits";
import type {RuleFormulaBindingSlot, StructuralFormulaBinding} from "../model/rule-formula-binding";
import {formulaEndpointCuts, partitionStructuralFormulaAxis} from "./structural-formula-partitions";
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
    // Text-only prefixes preserve reference offsets at the authored anchor.
    // Translating to a coverage edge first can irreversibly erase endpoints.
    const sourceAnchor = copy ? sourceRange.start : binding.basis.anchor;
    const prefix = {...binding, range: {start: sourceAnchor, end: sourceAnchor}, transforms: binding.transforms.slice(0, copy ? index + 1 : index)};
    const source = resolveStructuralFormulaBindingState(prefix, sourceAnchor, budget, registry);
    if (!sameHost(source.host, source.cellHost) || !sameHost(source.host, host)) { result.push(binding); continue; }
    const offset = copy ? 0 : displacement;
    const cuts = partitionStructuralFormulaAxis({formula: source.formula, anchor: sourceAnchor, host: source.host, target: step.target,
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
  return mergeCanonicalRuleFormulaBindings(result, axis, budget);
}

/** Shared merge for structural edits and grouped retained/moved pieces. */
export function mergeCanonicalRuleFormulaBindings(bindings: readonly Immutable<StructuralFormulaBinding>[],
  axis: "row" | "col", budget: CalculationBudget) {
  const result = [...bindings];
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

export type MovedRuleFormulaPair = {readonly pre: Immutable<StructuralFormulaBinding>; readonly post: Immutable<StructuralFormulaBinding>};

/** Recover caller coordinates before the final move, including the old host.
 * Relocation has already changed post.basis.host to the destination. */
export function movedRuleFormulaPair(post: Immutable<StructuralFormulaBinding>): MovedRuleFormulaPair | null {
  const step = post.transforms[post.transforms.length - 1];
  if (!step || step.kind !== "move") return null;
  const delta = {row: step.targetStart.row - step.sourceRange.start.row, col: step.targetStart.col - step.sourceRange.start.col};
  const source = (p: Immutable<CellCoord>) => ({row: p.row - delta.row, col: p.col - delta.col});
  return {post, pre: {...post, range: step.relocate ? {start: source(post.range.start), end: source(post.range.end)} : post.range,
    basis: step.relocate ? {...post.basis, host: {id: step.nameScope.sourceSheetId, name: step.nameScope.sourceSheetName}} : post.basis,
    transforms: post.transforms.slice(0, -1)}};
}

/** Complete endpoint regions in destination space. Move and lane proofs share
 * this grid and the same corner verification; only geometry providers differ. */
function endpointRegions(formula: string, anchor: Immutable<CellCoord>, sourceHost: Host,
  range: Immutable<SelectionRange>, delta: Readonly<CellCoord>,
  coordinates: {readonly row: readonly number[]; readonly col: readonly number[]}, budget: CalculationBudget) {
  const cuts = (axis: "row" | "col") => formulaEndpointCuts(formula, anchor, sourceHost.name, axis,
    coordinates[axis], range.start[axis], range.end[axis], budget).map(c => c + delta[axis]);
  const rows = cuts("row"), cols = cuts("col"), regions: SelectionRange[] = [];
  for (let r = 0; r + 1 < rows.length; r++) for (let c = 0; c + 1 < cols.length; c++) {
    budget.charge("maxMaterializedCells", 1);
    regions.push({start: {row: rows[r], col: cols[c]}, end: {row: rows[r + 1] - 1, col: cols[c + 1] - 1}});
  }
  return regions;
}
function eligiblePrefix(pre: Immutable<StructuralFormulaBinding>, registry?: FormulaFunctionRegistryReadView) {
  return pre.transforms.every(t => t.kind === "renameName" ? !!registry
    : ["renameSheet", "renameWorkbook", "renameTable", "deleteSheet"].includes(t.kind));
}

/** A null result requires exact enumeration; it is never a failed proof. */
export function movedRuleFormulaRegions({pre, post}: MovedRuleFormulaPair, host: Host,
  budget: CalculationBudget, registry?: FormulaFunctionRegistryReadView) {
  const step = post.transforms[post.transforms.length - 1];
  if (!step || step.kind !== "move" || step.preserveReferenceHost || post.transforms.length !== pre.transforms.length + 1
    || !eligiblePrefix(pre, registry)) return null;
  const anchor = pre.basis.anchor;
  const source = resolveStructuralFormulaBindingState({...pre, range: {start: anchor, end: anchor}}, anchor, budget, registry);
  if (!sameHost(source.host, source.cellHost)) return null;
  const destination = step.relocate ? {id: step.nameScope.targetSheetId, name: step.nameScope.targetSheetName} : source.host;
  if (!sameHost(destination, host)) return null;
  const coordinates = moveReferenceCriticalCoordinates({sourceSheetName: step.nameScope.sourceSheetName,
    targetSheetName: step.nameScope.targetSheetName, referenceHostSheetName: source.host.name, outputHostSheetName: host.name,
    sourceStart: step.sourceRange.start, sourceEnd: step.sourceRange.end, targetStart: step.targetStart});
  const delta = step.relocate ? {row: step.targetStart.row - step.sourceRange.start.row, col: step.targetStart.col - step.sourceRange.start.col} : {row: 0, col: 0};
  return endpointRegions(source.formula, anchor, source.host, pre.range, delta, coordinates, budget);
}

/** Lane host cuts are already binding edges. Captured lanes have no host cuts;
 * their complete endpoint grid also proves that validation throw-ness is constant. */
export function cellShiftRuleFormulaRegions(post: Immutable<StructuralFormulaBinding>, host: Host,
  budget: CalculationBudget, registry?: FormulaFunctionRegistryReadView): SelectionRange[] | null {
  const last = post.transforms[post.transforms.length - 1];
  const copy = last?.kind === "copy" ? last : undefined;
  const index = post.transforms.length - (copy ? 2 : 1), step = post.transforms[index];
  if (!step || step.kind !== "structural" || !step.lane || step.generatedRegions || step.retainNameDonor) return null;
  const pre = {...post, transforms: post.transforms.slice(0, index)};
  if (!eligiblePrefix(pre, registry)) return null;
  budget.charge("maxCellReads", 1);
  const anchor = pre.basis.anchor;
  const source = resolveStructuralFormulaBindingState({...pre, range: {start: anchor, end: anchor}}, anchor, budget, registry);
  if (!sameHost(source.host, source.cellHost) || !sameHost(source.host, host)) return null;
  if (copy) {
    const donor = {...post, range: {start: {...post.range.start, [copy.axis]: copy.sourceIndex},
      end: {...post.range.end, [copy.axis]: copy.sourceIndex}}, transforms: post.transforms.slice(0, -1)};
    const donors = cellShiftRuleFormulaRegions(donor, host, budget, registry);
    if (!donors) return null;
    return donors.flatMap(range => {
      const state = resolveStructuralFormulaBindingState(donor, range.start, budget, registry);
      const destination = {start: {...range.start, [copy.axis]: post.range.start[copy.axis]},
        end: {...range.end, [copy.axis]: post.range.end[copy.axis]}};
      return endpointRegions(state.formula, range.start, host, destination, {row: 0, col: 0}, {row: [], col: []}, budget);
    });
  }
  const delta = {row: 0, col: 0, [step.axis]: step.destinationStart - step.sourceStart};
  const range = {start: {row: post.range.start.row - delta.row, col: post.range.start.col - delta.col},
    end: {row: post.range.end.row - delta.row, col: post.range.end.col - delta.col}};
  const shift = new CellShift(step.splice.kind, step.axis, step.splice.size, step.splice.index, step.splice.count, step.lane.start, step.lane.end);
  return endpointRegions(source.formula, anchor, source.host, range, delta, shift.criticalCoordinates(), budget);
}

export function canonicalizeCellShiftRuleFormulaBindings(bindings: readonly Immutable<StructuralFormulaBinding>[], host: Host,
  budget: CalculationBudget, registry?: FormulaFunctionRegistryReadView) {
  const result = canonicalizeRegions(bindings.map(post => ({post, regions: cellShiftRuleFormulaRegions(post, host, budget, registry)})), host, budget, registry);
  return mergeCanonicalRuleFormulaBindings(mergeCanonicalRuleFormulaBindings(result, "row", budget), "col", budget);
}

/** Rebase only regions whose exact replay agrees at all four corners. */
export function canonicalizeMovedRuleFormulaBindings(pairs: readonly MovedRuleFormulaPair[], host: Host,
  budget: CalculationBudget, registry?: FormulaFunctionRegistryReadView) {
  return canonicalizeRegions(pairs.map(pair => ({post: pair.post, regions: movedRuleFormulaRegions(pair, host, budget, registry)})), host, budget, registry);
}

function canonicalizeRegions(pairs: readonly {post: Immutable<StructuralFormulaBinding>; regions: readonly SelectionRange[] | null}[],
  host: Host, budget: CalculationBudget, registry?: FormulaFunctionRegistryReadView) {
  const result: Immutable<StructuralFormulaBinding>[] = [];
  for (const pair of pairs) {
    const {regions} = pair;
    if (!regions) {result.push(pair.post); continue;}
    for (const range of regions) {
      const first = resolveStructuralFormulaBindingState(pair.post, range.start, budget, registry);
      let uniform = sameHost(first.host, host) && sameHost(first.cellHost, host);
      for (const q of [{row: range.start.row, col: range.end.col}, {row: range.end.row, col: range.start.col}, range.end]) {
        if (q.row === range.start.row && q.col === range.start.col) continue;
        const state = resolveStructuralFormulaBindingState(pair.post, q, budget, registry);
        if (!sameHost(state.host, host) || !sameHost(state.cellHost, host)
          || state.formula !== translate(first.formula, range.start, q, budget)) uniform = false;
      }
      budget.charge("maxMaterializedCells", 1);
      result.push(uniform ? {range, basis: {formula: first.formula, anchor: range.start, host: {id: host.id, name: host.name}, target: {id: host.id, name: host.name}}, transforms: []}
        : {...pair.post, range});
    }
  }
  return ownData(result);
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

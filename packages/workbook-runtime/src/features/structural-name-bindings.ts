import { decodeDocumentGeneratedReferenceRegions } from "./document-generated-reference-regions";
import type { GeneratedReferenceRegion } from "../model/generated-reference-region";
import { getNamedRangeScope } from "@msheet/core/named-ranges";
import type { NamedRange } from "@msheet/core/types";
import type { StructuralFormulaBinding } from "../model/rule-formula-binding";
import type { NameFormulaBinding } from "../model/name-formula-binding";
import type { AxisSplice } from "../internal/axis-splice";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { copyStructuralFormulaBinding, prepareStructuralFormulaBindings, extendStructuralFormulaBindings } from "./structural-formula-bindings";

type CallerSheet = {readonly id: string; readonly name: string; readonly gridRows: number; readonly gridCols: number};

/** Prepare historical caller coverage for one name. All caller sheets are
 * explicit data; no lookup callback or mutable workbook authority is retained.
 * New-sheet authorship and owner lifecycle settle separately. */
export function prepareStructuralNameBindings(name: Immutable<NamedRange>, callers: readonly CallerSheet[],
  target: {readonly id: string; readonly name: string}, axis: "row" | "col", splice: AxisSplice, budget: CalculationBudget, generatedRegions?: readonly GeneratedReferenceRegion[]) {
  if (name.refersTo === undefined || name.referenceError) throw new TypeError("Expected a valid formula name.");
  budget.charge("maxMaterializedCells", callers.length);
  const byId = new Map<string, CallerSheet>();
  for (const caller of callers) {
    budget.charge("maxCellReads", 1);
    if (!caller.id || !caller.name || byId.has(caller.id) || ![caller.gridRows, caller.gridCols].every(n => Number.isSafeInteger(n) && n >= 1 && n < Number.MAX_SAFE_INTEGER))
      throw new TypeError("Invalid named-formula caller sheet.");
    byId.set(caller.id, caller);
  }
  const scope = getNamedRangeScope(name);
  const local = scope.kind === "worksheet" ? byId.get(scope.sheetId) : undefined;
  if (scope.kind === "worksheet" && !local) throw new TypeError("Missing named-formula reference worksheet.");
  const result: Immutable<NameFormulaBinding>[] = [];
  for (const caller of callers) {
    const host = {id: caller.id, name: caller.name}, reference = local ?? caller;
    const basis = {formula: name.refersTo, anchor: name.baseCell ?? name.start,
      host, referenceHost: {id: reference.id, name: reference.name}, target: {id: target.id, name: target.name}};
    const range = {start: {row: 0, col: 0}, end: {row: caller.gridRows - 1, col: caller.gridCols - 1}};
    if (caller.id === target.id && splice.index === 0 && splice.count >= splice.size) {
      result.push(ownData({callerSheetId: caller.id, bindings: retainLeadingNameDonors([{basis, range, transforms: []}], target, axis, splice, budget, generatedRegions)}));
      continue;
    }
    const bindings = prepareStructuralFormulaBindings(basis, [range], axis, splice, budget, generatedRegions);
    result.push(ownData({callerSheetId: caller.id, bindings: inheritNameBoundary(bindings, caller.id, target.id, axis, splice, budget)}));
  }
  return ownData(result);
}

export function extendStructuralNameBindings(current: readonly Immutable<NameFormulaBinding>[],
  target: {readonly id: string; readonly name: string}, axis: "row" | "col", splice: AxisSplice, budget: CalculationBudget, generatedRegions?: readonly GeneratedReferenceRegion[]) {
  budget.charge("maxMaterializedCells", current.length);
  const callers = new Set<string>();
  return ownData(current.map(owner => {
    if (!owner.callerSheetId || callers.has(owner.callerSheetId)) throw new TypeError("Duplicate named-formula caller owner.");
    callers.add(owner.callerSheetId);
    for (const binding of owner.bindings) {
      budget.charge("maxCellReads", 1);
      if (binding.basis.host.id !== owner.callerSheetId) throw new TypeError("Named-formula caller ownership mismatch.");
    }
    if (owner.callerSheetId === target.id && splice.index === 0 && splice.count >= splice.size)
      return {callerSheetId: owner.callerSheetId, bindings: retainLeadingNameDonors(owner.bindings, target, axis, splice, budget, generatedRegions)};
    const bindings = extendStructuralFormulaBindings(owner.bindings, {id: target.id, name: target.name}, axis, splice, budget, generatedRegions);
    return {callerSheetId: owner.callerSheetId, bindings: inheritNameBoundary(bindings, owner.callerSheetId, target.id, axis, splice, budget)};
  }));
}

/** Unlike a range-owned rule, a name applies at every caller in its sheet.
 * Newly vacant boundaries inherit from the nearest surviving caller after the edit,
 * using its resolved history rather than the original formula label. */
function inheritNameBoundary(bindings: readonly Immutable<StructuralFormulaBinding>[], callerId: string, targetId: string,
  axis: "row" | "col", splice: AxisSplice, budget: CalculationBudget) {
  const discardedSuffix = splice.kind === "insert" && splice.index >= splice.size - splice.count;
  if (callerId !== targetId || splice.kind === "insert" && splice.index !== 0 && !discardedSuffix) return bindings;
  const removed = Math.min(splice.count, splice.size - splice.index);
  const start = splice.kind === "insert" ? splice.index : splice.size - removed;
  const end = splice.kind === "insert" && !discardedSuffix ? splice.count - 1 : splice.size - 1;
  const sourceIndex = splice.kind === "insert" && !discardedSuffix ? splice.count : start - 1;
  const result = [...bindings];
  budget.charge("maxMaterializedCells", bindings.length);
  for (const binding of bindings) {
    budget.charge("maxCellReads", 1);
    if (binding.range.start[axis] > sourceIndex || binding.range.end[axis] < sourceIndex) continue;
    result.push(copyStructuralFormulaBinding(binding, {
      start: {...binding.range.start, [axis]: start},
      end: {...binding.range.end, [axis]: end},
    }, axis, sourceIndex, budget));
  }
  return ownData(result);
}

/** With no surviving cells, retain the leading historical donor as a virtual
 * formula instance. Rewrite its references before copying into the blank axis,
 * so deleted references stay broken and prior edits/renames remain ordered. */
function retainLeadingNameDonors(current: readonly Immutable<StructuralFormulaBinding>[],
  target: {readonly id: string; readonly name: string}, axis: "row" | "col", splice: AxisSplice,
  budget: CalculationBudget, generatedRegions?: readonly GeneratedReferenceRegion[]) {
  const generated = generatedRegions?.length ? decodeDocumentGeneratedReferenceRegions(generatedRegions, axis, splice, budget) : undefined;
  const result: Immutable<StructuralFormulaBinding>[] = [];
  for (const binding of current) {
    budget.charge("maxCellReads", 1);
    if (binding.range.start[axis] !== 0) continue;
    budget.charge("maxMaterializedCells", binding.transforms.length + 2);
    const donor: StructuralFormulaBinding = {...binding,
      range: {start: binding.range.start, end: {...binding.range.end, [axis]: 0}},
      transforms: [...binding.transforms, {kind: "structural", axis, target: {id: target.id, name: target.name}, sourceStart: 0, destinationStart: 0,
        retainNameDonor: true, ...(generated === undefined ? {} : {generatedRegions: generated}),
        splice: {kind: splice.kind, size: splice.size, index: splice.index, count: splice.count}}]};
    result.push(copyStructuralFormulaBinding(donor,
      {start: donor.range.start, end: {...donor.range.end, [axis]: splice.size - 1}}, axis, 0, budget));
  }
  return ownData(result);
}

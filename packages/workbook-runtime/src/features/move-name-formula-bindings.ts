import {getNamedRangeScope} from "@msheet/core/named-ranges";
import type {CellCoord} from "@msheet/core/types";
import type {RectBounds} from "@msheet/core/bounds";
import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import type {AuthoredName} from "../model/workbook";
import type {NameFormulaBinding} from "../model/name-formula-binding";
import type {MoveFormulaNameScope} from "../model/move-formula-name-scope";
import type {CalculationBudget} from "../model/calculation-limits";
import {ownData, type Immutable} from "../internal/owned-data";
import {createRuleFormulaSlots} from "./create-rule-formula-slots";
import {moveRuleFormulaBindings} from "./move-rule-formula-bindings";
import {decodeDocumentFormulaBindings} from "./document-formula-binding";
import {getCopyRangeGeometry} from "./copy-range-geometry";
import {getRemainingRuleRanges} from "./range-transfer-coverage";
import {decodeDocumentNameBindings} from "./document-name-bindings";

type Caller = {readonly id: string; readonly name: string; readonly rows: number; readonly cols: number};
const coverage = (caller: Caller) => [{start: {row: 0, col: 0}, end: {row: caller.rows - 1, col: caller.cols - 1}}];

/** A name remains callable everywhere, including the vacated source cells.
 * Retained caller programs cover everything except the overwritten destination;
 * moved caller programs replace that destination coverage from the source history.
 * Root must settle grid growth before supplying complete caller histories. */
export function moveNameFormulaBindings(name: Immutable<AuthoredName>, callers: readonly Caller[],
  move: {readonly bounds: Immutable<RectBounds>; readonly start: Readonly<CellCoord>; readonly nameScope: MoveFormulaNameScope; readonly formulaBounds?: Immutable<RectBounds>},
  budget: CalculationBudget, registry: FormulaFunctionRegistryReadView) {
  if (name.refersTo === undefined || name.referenceError || name.source) throw new TypeError("Expected a valid formula-defined name.");
  const byId = new Map<string, Caller>();
  for (const caller of callers) {
    budget.charge("maxCellReads", 1); budget.charge("maxMaterializedCells", 1);
    if (!caller.id || !caller.name || byId.has(caller.id) || ![caller.rows, caller.cols]
      .every(value => Number.isSafeInteger(value) && value > 0 && value < Number.MAX_SAFE_INTEGER))
      throw new TypeError("Invalid formula-name caller catalog.");
    byId.set(caller.id, caller);
  }
  const source = byId.get(move.nameScope.sourceSheetId), target = byId.get(move.nameScope.targetSheetId);
  if (!source || !target || source.name !== move.nameScope.sourceSheetName || target.name !== move.nameScope.targetSheetName || !byId.has(name.sheetId))
    throw new TypeError("Missing or stale formula-name move host.");
  const {end} = getCopyRangeGeometry(source, target, move.bounds, move.start);
  const scope = getNamedRangeScope(name), local = scope.kind === "worksheet" ? byId.get(scope.sheetId) : undefined;
  if (scope.kind === "worksheet" && !local) throw new TypeError("Missing formula-name reference host.");
  const originals = new Map<string, Immutable<NameFormulaBinding>>();
  if (name.formulaBindings) for (const owner of name.formulaBindings) {
    budget.charge("maxCellReads", 1); budget.charge("maxMaterializedCells", 1);
    const caller = byId.get(owner.callerSheetId);
    if (!caller || originals.has(caller.id)) throw new TypeError("Invalid formula-name caller history.");
    originals.set(caller.id, ownData({callerSheetId: caller.id,
      bindings: decodeDocumentFormulaBindings(owner.bindings, caller.id, coverage(caller), caller, budget)}));
  }
  for (const caller of callers) {
    if (originals.has(caller.id)) continue;
    if (name.formulaBindings) throw new TypeError("Missing formula-name caller history.");
    const reference = local ?? caller;
    const slots = createRuleFormulaSlots([name.refersTo], coverage(caller), name.baseCell ?? name.start, caller, budget)!;
    originals.set(caller.id, ownData({callerSheetId: caller.id, bindings: slots[0].bindings.map(binding => ({...binding,
      basis: {...binding.basis, referenceHost: {id: reference.id, name: reference.name}}}))}));
  }
  const moved = moveRuleFormulaBindings([{formula: name.refersTo, bindings: originals.get(source.id)!.bindings}],
    {kind: "moved", ranges: [{start: move.start, end}], host: target, preserveReferenceHost: scope.kind === "worksheet"}, move, budget, registry)[0].bindings;
  const result: Immutable<NameFormulaBinding>[] = [];
  for (const caller of callers) {
    const full = coverage(caller), retained = caller.id === target.id
      ? getRemainingRuleRanges(full, caller, {topLeft: move.start, bottomRight: end}, budget) : full;
    const bindings = retained.length ? moveRuleFormulaBindings([{formula: name.refersTo, bindings: originals.get(caller.id)!.bindings}],
      {kind: "retained", ranges: retained, host: caller}, move, budget, registry)[0].bindings : [];
    budget.charge("maxMaterializedCells", 1 + bindings.length + (caller.id === target.id ? moved.length : 0));
    result.push(ownData({callerSheetId: caller.id, bindings: decodeDocumentFormulaBindings(
      caller.id === target.id ? [...bindings, ...moved] : bindings, caller.id, full, caller, budget)}));
  }
  budget.charge("maxMaterializedCells", callers.length);
  return decodeDocumentNameBindings(result, name, Object.fromEntries(callers.map(caller => [caller.id,
    {name: caller.name, gridRows: caller.rows, gridCols: caller.cols}])), budget);
}

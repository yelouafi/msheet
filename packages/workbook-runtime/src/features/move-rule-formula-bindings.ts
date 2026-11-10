import {MAX_ROWS, MAX_COLS} from "@msheet/core/cell-address";
import type {CellRange, CellCoord} from "@msheet/core/types";
import type {RectBounds} from "@msheet/core/bounds";
import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import type {MoveFormulaNameScope} from "../model/move-formula-name-scope";
import type {RuleFormulaBindingSlot, StructuralFormulaBinding} from "../model/rule-formula-binding";
import {ownData, type Immutable} from "../internal/owned-data";
import type {CalculationBudget} from "../model/calculation-limits";
import {restrictRuleFormulaBindings} from "./restrict-rule-formula-bindings";
import {decodeDocumentFormulaMove} from "./document-formula-move";
import {decodeDocumentFormulaBindings} from "./document-formula-binding";
import {canonicalizeMovedRuleFormulaBindings, movedRuleFormulaPair} from "./canonical-rule-formula-bindings";
import {preflightMoveRuleBindings} from "./preflight-move-rule-bindings";

/** Construct exact programs for one retained or moved rule placement. Original
 * formula labels and basis anchors remain intact. Coverage and formula replay
 * are validated before returning a plan. */
export function moveRuleFormulaBindings(slots: readonly Immutable<RuleFormulaBindingSlot>[], placement: {
  readonly kind: "retained" | "moved";
  readonly ranges: readonly Immutable<CellRange>[];
  readonly host: {readonly id: string; readonly name: string; readonly rows: number; readonly cols: number};
  readonly preserveReferenceHost?: boolean;
}, move: {readonly bounds: Immutable<RectBounds>; readonly start: Readonly<CellCoord>; readonly nameScope: MoveFormulaNameScope;
  /** Formula-rewrite geometry: the whole worksheet height (width) for a whole-column (row) cut. */
  readonly formulaBounds?: Immutable<RectBounds>},
  budget: CalculationBudget, registry: FormulaFunctionRegistryReadView) {
  const relocate = placement.kind === "moved", scope = move.nameScope;
  if (relocate && (placement.host.id !== scope.targetSheetId || placement.host.name !== scope.targetSheetName))
    throw new TypeError("Moved rule placement does not match the destination host.");
  const formulaBounds = move.formulaBounds ?? move.bounds;
  const step = decodeDocumentFormulaMove({kind: "move", sourceRange: {start: formulaBounds.topLeft, end: formulaBounds.bottomRight},
    targetStart: move.start, relocate, nameScope: scope,
    ...(placement.preserveReferenceHost === undefined ? {} : {preserveReferenceHost: placement.preserveReferenceHost})}, budget);
  const delta = {row: move.start.row - move.bounds.topLeft.row, col: move.start.col - move.bounds.topLeft.col};
  const offset = (cell: Readonly<CellCoord>, sign: number) => ({row: cell.row + sign * delta.row, col: cell.col + sign * delta.col});
  budget.charge("maxMaterializedCells", placement.ranges.length);
  const originalCoverage = placement.ranges.map(range => ({start: relocate ? offset(range.start, -1) : {...range.start},
    end: relocate ? offset(range.end, -1) : {...range.end}}));
  const restricted = restrictRuleFormulaBindings(slots, originalCoverage, budget);
  const result: RuleFormulaBindingSlot[] = [];
  for (const slot of restricted) {
    budget.charge("maxCellReads", 1);
    const bindings: Immutable<StructuralFormulaBinding>[] = [];
    for (const binding of slot.bindings) {
      const host = relocate ? {id: scope.sourceSheetId, name: scope.sourceSheetName} : placement.host;
      if (binding.basis.host.id !== host.id || binding.basis.host.name !== host.name)
        throw new TypeError("Rule move source binding has a different host.");
      budget.charge("maxMaterializedCells", binding.transforms.length + 2);
      bindings.push(ownData({...binding,
        range: relocate ? {start: offset(binding.range.start, 1), end: offset(binding.range.end, 1)} : binding.range,
        basis: relocate ? {...binding.basis, host: {id: placement.host.id, name: placement.host.name}} : binding.basis,
        transforms: [...binding.transforms, step]}));
    }
    // This detects holes, overlaps, out-of-grid placement and invalid historical
    // displacement across the entire coverage, without visiting grid cells.
    const verified = decodeDocumentFormulaBindings(bindings, placement.host.id, placement.ranges,
      {rows: MAX_ROWS, cols: MAX_COLS}, budget);
    result.push({formula: slot.formula, bindings: verified});
  }
  preflightMoveRuleBindings(result, registry, budget);
  return ownData(result);
}

/** Placement proof uses the exact move constructor above as its replay oracle. */
export function canonicalizeMovedRuleFormulaSlots(slots: readonly Immutable<RuleFormulaBindingSlot>[],
  host: StructuralFormulaBinding["basis"]["host"], budget: CalculationBudget, registry: FormulaFunctionRegistryReadView) {
  return ownData(slots.map(slot => ({...slot, bindings: canonicalizeMovedRuleFormulaBindings(slot.bindings.map(post => {
    const pair = movedRuleFormulaPair(post);
    if (!pair) throw new TypeError("Expected a just-appended rule move.");
    return pair;
  }), host, budget, registry)})));
}

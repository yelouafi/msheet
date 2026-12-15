import {MAX_ROWS, MAX_COLS} from "@msheet/core/cell-address";
import type {CellCoord} from "@msheet/core/types";
import type {RectBounds} from "@msheet/core/bounds";
import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import type {AuthoredConditionalFormatRule} from "../model/workbook";
import type {MoveFormulaNameScope} from "../model/move-formula-name-scope";
import type {RuleFormulaBindingSlot} from "../model/rule-formula-binding";
import type {CalculationBudget} from "../model/calculation-limits";
import {ownData, type Immutable} from "../internal/owned-data";
import {unionRuleRanges} from "../internal/row-range-permutation";
import {conditionalFormatFormulaBasis} from "./resolve-copy-rule-formula-bindings";
import {createRuleFormulaSlots} from "./create-rule-formula-slots";
import {canCollapseRuleFormulaBindings, mergeCanonicalRuleFormulaBindings} from "./canonical-rule-formula-bindings";
import {canonicalizeMovedRuleFormulaSlots, moveRuleFormulaBindings} from "./move-rule-formula-bindings";
import {decodeDocumentFormulaBindings} from "./document-formula-binding";
import {projectConditionalFormatFormulaLabels} from "./project-conditional-format-formula-labels";
import {preflightMoveRuleOwner} from "./preflight-move-rule-owner";
import type {MoveRulePlacement} from "./move-range-rule-placements";

type Rule = Immutable<AuthoredConditionalFormatRule>;
type Sheet = {readonly id: string; readonly name: string; readonly rows: number; readonly cols: number};

/** Compose all range-owned placements, including retained dependent rules.
 * Pieces of one identity retain one statistical population and priority.
 * Supply complete placement collections for every captured sheet; empty output
 * collections explicitly remove fully overwritten owners. Pivot-scoped rules
 * require the Pivot participant and are rejected here. */
export function moveConditionalFormatRules(placements: readonly MoveRulePlacement<Rule>[], sheets: readonly Sheet[],
  move: {readonly bounds: Immutable<RectBounds>; readonly start: Readonly<CellCoord>; readonly nameScope: MoveFormulaNameScope; readonly formulaBounds?: Immutable<RectBounds>},
  budget: CalculationBudget, registry: FormulaFunctionRegistryReadView) {
  const hosts = new Map<string, Sheet>();
  for (const sheet of sheets) {
    budget.charge("maxCellReads", 1);
    if (!sheet.id || !sheet.name || hosts.has(sheet.id)
      || ![sheet.rows, sheet.cols].every(value => Number.isSafeInteger(value) && value > 0))
      throw new TypeError("Invalid move rule host catalog.");
    hosts.set(sheet.id, sheet);
  }
  const source = hosts.get(move.nameScope.sourceSheetId), target = hosts.get(move.nameScope.targetSheetId);
  if (!source || !target || source.name !== move.nameScope.sourceSheetName || target.name !== move.nameScope.targetSheetName)
    throw new TypeError("Move rule scope does not match the captured hosts.");
  const groups = new Map<string, Map<string, {original: Rule; movedAnchor?: CellCoord;
    pieces: {rule: Rule; slots: readonly Immutable<RuleFormulaBindingSlot>[]; kind: MoveRulePlacement<Rule>["kind"]}[]}>>();
  for (const host of hosts.values()) groups.set(host.id, new Map());
  const checkedOwners = new Set<Rule>();
  for (const placement of placements) {
    budget.charge("maxCellReads", 1); budget.charge("maxMaterializedCells", 1);
    const host = hosts.get(placement.sheetId), original = placement.rule;
    if (!host || !placement.id.trim() || !placement.ranges.length) throw new TypeError("Invalid conditional-format move placement.");
    for (const range of placement.ranges) {
      budget.charge("maxCellReads", 1);
      if (range.sheet !== undefined || ![range.start.row, range.start.col, range.end.row, range.end.col]
        .every(value => Number.isSafeInteger(value) && value >= 0)
        || range.start.row > range.end.row || range.start.col > range.end.col
        || range.end.row >= MAX_ROWS || range.end.col >= MAX_COLS)
        throw new TypeError("Invalid conditional-format move coverage.");
    }
    if (original.scope) throw new TypeError("Pivot-scoped conditional formats require the Pivot move participant.");
    const {formulas, anchor} = conditionalFormatFormulaBasis(original, budget);

    if (formulas.length && !anchor) throw new TypeError("Conditional format has no formula basis.");
    const slots = original.formulaBindings ?? (anchor
      ? createRuleFormulaSlots(formulas, original.ranges, anchor, placement.kind === "moved" ? source : host, budget) : undefined);
    const expected = new Set(formulas);
    if ((slots?.length ?? 0) !== expected.size || slots?.some(slot => !expected.delete(slot.formula)))
      throw new TypeError("Conditional-format move bindings do not match its formulas.");
    if (slots && !checkedOwners.has(original)) {
      budget.charge("maxMaterializedCells", 1); checkedOwners.add(original);
      const originalHost = placement.kind === "moved" ? source : host;
      preflightMoveRuleOwner({kind: "conditionalFormat", id: original.id, sheetId: originalHost.id}, slots,
        {kind: "retained", ranges: original.ranges, host: originalHost}, move, budget, registry);
    }
    const moved = slots ? canonicalizeMovedRuleFormulaSlots(
      moveRuleFormulaBindings(slots, {...placement, host}, move, budget, registry), host, budget, registry) : [];
    const rule = ownData({...original, id: placement.id, ranges: placement.ranges,
      ...(anchor ? {formulaAnchor: anchor} : {}), ...(slots ? {formulaBindings: moved} : {})});
    let byId = groups.get(host.id);
    if (!byId) {byId = new Map(); groups.set(host.id, byId);}
    let group = byId.get(rule.id);
    if (!group) {group = {original, pieces: []}; byId.set(rule.id, group);}
    if (group.original !== original) throw new TypeError("Move rule identity combines different original owners.");
    if (placement.kind === "moved" && anchor && anchor.row >= move.bounds.topLeft.row && anchor.row <= move.bounds.bottomRight.row
      && anchor.col >= move.bounds.topLeft.col && anchor.col <= move.bounds.bottomRight.col) {
      group.movedAnchor = {row: move.start.row + anchor.row - move.bounds.topLeft.row,
        col: move.start.col + anchor.col - move.bounds.topLeft.col};
    }
    group.pieces.push({rule, slots: moved, kind: placement.kind});
  }
  const result: {sheetId: string; rules: Rule[]}[] = [];
  for (const [sheetId, byId] of groups) {
    const rules: Rule[] = [];
    for (const group of byId.values()) {
      const first = group.pieces[0];
      const ranges = unionRuleRanges(group.pieces.flatMap(piece => piece.rule.ranges.map(range => ({start: {...range.start}, end: {...range.end}}))), budget);
      const formulaBindings = first.slots.map(slot => ({formula: slot.formula,
        bindings: decodeDocumentFormulaBindings(mergeCanonicalRuleFormulaBindings(mergeCanonicalRuleFormulaBindings(
          group.pieces.flatMap(piece => piece.slots.find(candidate => candidate.formula === slot.formula)!.bindings), "row", budget), "col", budget),
          sheetId, ranges, {rows: MAX_ROWS, cols: MAX_COLS}, budget)}));
      budget.charge("maxMaterializedCells", 1);
      // Follow the moved anchor when its original cell belongs to this owner.
      // Split-off owners and overwritten anchors fall back to surviving coverage.
      const preferred = group.movedAnchor ?? (group.pieces.some(piece => piece.kind === "retained") ? first.rule.formulaAnchor : undefined);
      budget.charge("maxCellReads", ranges.length + group.pieces.length);
      const covered = preferred && ranges.some(range => preferred.row >= range.start.row && preferred.row <= range.end.row
        && preferred.col >= range.start.col && preferred.col <= range.end.col);
      const formulaAnchor = covered ? preferred : ranges[0].start;
      const projected = formulaBindings.length
        ? projectConditionalFormatFormulaLabels(first.rule.condition, formulaBindings, formulaAnchor, budget, registry) : null;
      rules.push(ownData({...first.rule, ranges, ...(projected ? {...projected, formulaAnchor,
        formulaBindings: canCollapseRuleFormulaBindings(projected.formulaBindings, hosts.get(sheetId)!, formulaAnchor, budget)
          ? undefined : projected.formulaBindings,
      } : first.rule.formulaBindings ? {formulaBindings} : {})}));
    }
    result.push({sheetId, rules});
  }
  return ownData(result);
}

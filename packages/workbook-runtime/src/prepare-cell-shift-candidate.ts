import { runPivotCalculationPlan, type PivotCalculationPlan } from "./internal/pivot-calculation-plan";
import { PivotSourceResolutionError } from "@msheet/pivot";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import type { WorkbookState } from "./model/workbook";
import type { ValidationStep } from "./model/validation-step";
import type { Preparation } from "./internal/command-coordinator";
import { CellShift } from "./internal/cell-shift";
import { ownData, type Immutable } from "./internal/owned-data";
import { CalculationLimitError, type CalculationBudget, type CalculationLimits } from "./model/calculation-limits";
import { checkCellShiftCommandProtection } from "./features/cell-shift-command-protection";
import { preflightMoveRuleBindings as preflightRuleFormulaBindings } from "./features/preflight-move-rule-bindings";
import { validateDocumentPivotPlacements } from "./features/document-pivot-placements";
import { restoreDocumentIdentities } from "./restore-document-identities";
import { prepareCellShiftWorkbookReferences } from "./prepare-cell-shift-workbook-references";
import {planCalculatedState} from "./prepare-calculated-state";
import { planWorkbookCandidate } from "./prepare-workbook-candidate";
import {preflightCellShiftFormulaOwners} from "./features/preflight-cell-shift-formula-owners";
import {AxisSplice, referenceAxisSplice} from "./internal/axis-splice";
import {projectStructuralRange} from "./internal/structural-range";

/** A complete private transaction. All participants share the original base,
 * budget and clock; only the dispatcher can publish the settled result. */
type CandidatePreparation = Preparation<WorkbookState> & {readonly validationSteps?: readonly Immutable<ValidationStep>[]};

export function prepareCellShiftCandidate(...args: Parameters<typeof planCellShiftCandidate>): CandidatePreparation {
  return runPivotCalculationPlan(planCellShiftCandidate(...args));
}

export function* planCellShiftCandidate(base: Immutable<WorkbookState>, sheetId: string,
  axis: "row" | "col", kind: "insert" | "delete", index: number, count: number, laneStart: number, laneEnd: number,
  registry: FormulaFunctionRegistryReadView, limits: CalculationLimits, budget: CalculationBudget):
  PivotCalculationPlan<CandidatePreparation> {
  try {
    const sheet = base.document.sheets[sheetId];
    if (!sheet) throw new TypeError("Missing cell shift target worksheet.");
    const shift = new CellShift(kind, axis, axis === "row" ? sheet.gridRows : sheet.gridCols, index, count, laneStart, laneEnd);
    if (laneEnd >= (axis === "row" ? sheet.gridCols : sheet.gridRows)) throw new TypeError("Cell shift lane exceeds the worksheet.");
    const denied = checkCellShiftCommandProtection(sheet, shift, budget);
    if (denied) return denied;
    // Coverage lives beyond the finite grid. Only a completely lost worksheet
    // interval prevents insertion; sheet-edge retention belongs to projection.
    const ruleSplice = referenceAxisSplice(new AxisSplice(kind, shift.size, index, count), axis);
    if (kind === "insert") for (const rules of [sheet.conditionalFormats, sheet.dataValidationRules]) {
      for (const rule of rules ?? []) {
        budget.charge("maxCellReads", 1);
        for (const range of rule.ranges) {
          budget.charge("maxCellReads", 1);
          if (shift.affects(range) && !projectStructuralRange(range, axis, ruleSplice, "worksheet"))
            throw new TypeError("Cell insertion would discard rule coverage.");
        }
      }
    }
    preflightCellShiftFormulaOwners(base.document.sheets, base.document.namedRanges, sheetId, shift, registry, budget);
    const reserved = restoreDocumentIdentities(base.document, base.calculation.pivots, base.identities.nextBorderOrder, budget);
    const authored = prepareCellShiftWorkbookReferences(base, sheetId, shift,
      Math.max(base.identities.nextTableColumn, reserved.nextTableColumn), Math.max(base.identities.nextPivotField, reserved.nextPivotField), budget, registry);
    for (const host of Object.values(authored.document.sheets)) {
      budget.charge("maxCellReads", 1);
      for (const rule of host.dataValidationRules ?? []) if (rule.formulaBindings) preflightRuleFormulaBindings(rule.formulaBindings, registry, budget, true);
      for (const rule of host.conditionalFormats ?? []) if (rule.formulaBindings) preflightRuleFormulaBindings(rule.formulaBindings, registry, budget, true);
    }
    for (const name of Object.values(authored.document.namedRanges)) for (const owner of name.formulaBindings ?? []) {
      budget.charge("maxCellReads", 1);
      preflightRuleFormulaBindings([{formula: name.refersTo!, bindings: owner.bindings}], registry, budget);
    }
    const calculated = (yield* planCalculatedState(ownData({...base, document: authored.document,
      identities: {...base.identities, nextTableColumn: authored.nextTableColumn, nextPivotField: authored.nextPivotField}}),
      authored.changes, registry, limits, budget));
    if (calculated.status !== "prepared") return calculated;
    // Scoped programs preflight against every settled result, including future
    // refreshes; ordinary rules and names were preflighted over caller coverage.
    const settled = yield* planWorkbookCandidate(base, ownData(calculated.state), registry, limits, budget);
    if (settled.status !== "prepared") return settled;
    const final = settled.state;
    validateDocumentPivotPlacements({owners: final.document.pivotTables, calculations: final.calculation.pivots,
      sources: final.document.pivotSources, sheets: final.document.sheets, calculatedCells: final.calculation.cells, tables: final.document.tables}, budget);
    return {...settled, validationSteps: ownData([{structuralSplice: {sheetId, axis, kind, size: shift.size, index, count,
      lane: {start: laneStart, end: laneEnd}}}])};
  } catch (error) {
    if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
    if (error instanceof PivotSourceResolutionError) return {status: "rejected", code: error.code, message: error.message};
    if (error instanceof TypeError) return {status: "rejected", code: "invalidCellShift", message: error.message};
    throw error;
  }
}

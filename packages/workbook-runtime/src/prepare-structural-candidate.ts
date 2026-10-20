import {MAX_ROWS, MAX_COLS} from "@msheet/core/cell-address";
import {growSheetGridState} from "./grow-sheet-grid-state";
import {mapAutomaticRows} from "./automatic-row-heights";
import { runPivotCalculationPlan, type PivotCalculationPlan } from "./internal/pivot-calculation-plan";
import type { ValidationStep } from "./model/validation-step";
import { checkStructuralCommandProtection } from "./features/structural-command-protection";
import { projectStructuralPivotAnchor } from "./features/structural-pivot-anchors";
import { decodeDocumentGeneratedReferenceRegions } from "./features/document-generated-reference-regions";
import { PivotSourceResolutionError } from "@msheet/pivot";
import { AxisSplice } from "./internal/axis-splice";
import { prepareStructuralPivotSchemas } from "./prepare-structural-pivot-schemas";
import { restoreDocumentIdentities } from "./restore-document-identities";
import { validateDocumentPivotPlacements } from "./features/document-pivot-placements";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import type { WorkbookState } from "./model/workbook";
import type { Preparation } from "./internal/command-coordinator";
import { ownData, type Immutable } from "./internal/owned-data";
import { CalculationLimitError, type CalculationBudget, type CalculationLimits } from "./model/calculation-limits";
import { planStructuralWorkbookTables } from "./prepare-structural-workbook-tables";
import { planCalculatedState } from "./prepare-calculated-state";
import { planMovedSpillClaims } from "./features/spill-claims";
import { planWorkbookCandidate } from "./prepare-workbook-candidate";

/** Private integration of structural participants with the normal calculation
 * lifecycle, called by the command dispatcher. Broader structural owner parity
 * remains under audit. The validation receipt moves pending explicit writes; this
 * operation itself introduces no user-input targets. The outer command boundary
 * validates those writes once after the full batch settles. Final Pivot placement
 * is checked against settled authored, calculated and generated owners below. */
type CandidatePreparation = Preparation<WorkbookState> & {readonly validationSteps?: readonly Immutable<ValidationStep>[]};

export function prepareStructuralCandidate(...args: Parameters<typeof planStructuralCandidate>): CandidatePreparation {
  return runPivotCalculationPlan(planStructuralCandidate(...args));
}

export function* planStructuralCandidate(base: Immutable<WorkbookState>, sheetId: string,
  axis: "row" | "col", kind: "insert" | "delete", index: number, count: number,
  registry: FormulaFunctionRegistryReadView, limits: CalculationLimits, now: Date, budget: CalculationBudget, expandTableId?: string): PivotCalculationPlan<CandidatePreparation> {
  try {
    const sheet = base.document.sheets[sheetId];
    if (!sheet) throw new TypeError("Missing structural target worksheet.");
    const splice = new AxisSplice(kind, axis === "row" ? sheet.gridRows : sheet.gridCols, index, count);
    const denied = checkStructuralCommandProtection(sheet, axis, splice, budget);
    if (denied) return denied;
    if (kind === "insert") base = growSheetGridState(base, sheetId, {
      rows: axis === "row" ? Math.min(sheet.gridRows + count, MAX_ROWS) : sheet.gridRows,
      cols: axis === "col" ? Math.min(sheet.gridCols + count, MAX_COLS) : sheet.gridCols,
    }, budget);
    return yield* planStructuralCandidateWithoutGrowth(base, sheetId, axis, kind, index, count, registry, limits, now, budget, expandTableId);
  } catch (error) { return structuralRejection(error); }
}

/** Complete structural pipeline on an already sized detached base. Never grows;
 * module-private integration seam also used by the independent composition test. */
export function* planStructuralCandidateWithoutGrowth(base: Immutable<WorkbookState>, sheetId: string,
  axis: "row" | "col", kind: "insert" | "delete", index: number, count: number,
  registry: FormulaFunctionRegistryReadView, limits: CalculationLimits, now: Date, budget: CalculationBudget, expandTableId?: string): PivotCalculationPlan<CandidatePreparation> {
  try {
    const sheet = base.document.sheets[sheetId];
    const splice = new AxisSplice(kind, axis === "row" ? sheet.gridRows : sheet.gridCols, index, count);
    const reserved = restoreDocumentIdentities(base.document, base.calculation.pivots, base.identities.nextBorderOrder, budget);
    const nextPivotField = Math.max(base.identities.nextPivotField, reserved.nextPivotField);
    const generatedRegions = decodeDocumentGeneratedReferenceRegions(Object.values(base.document.pivotTables).flatMap(pivot => {
      budget.charge("maxCellReads", 1);
      if (pivot.sheetId !== sheetId) return [];
      const layout = base.calculation.pivots[pivot.id]?.layout;
      if (!layout) throw new TypeError("Missing retained structural Pivot result.");
      // Generated output moves as one owner; worksheet edits cannot insert into
      // or delete any portion of it, even if recalculation could recreate it.
      const first = pivot.anchor[axis], last = first + Math.max(1, axis === "row" ? layout.height : layout.width) - 1;
      if (kind === "insert" ? index > first && index <= last : index <= last && index + count > first)
        throw new TypeError("Worksheet axis splice cannot edit inside Pivot output.");
      if (splice.mapIndex(first) === null || splice.mapIndex(last) === null)
        throw new TypeError("Worksheet axis splice would discard Pivot output.");
      if (!layout.width || !layout.height) return [];
      budget.charge("maxMaterializedCells", 1);
      return [{id: pivot.id, range: {start: pivot.anchor,
        end: {row: pivot.anchor.row + layout.height - 1, col: pivot.anchor.col + layout.width - 1}},
        destination: projectStructuralPivotAnchor(pivot.anchor, axis, splice)}];
    }), axis, splice, budget);
    const document = prepareStructuralPivotSchemas(base, sheetId, axis, splice, budget);
    const authored = yield* planStructuralWorkbookTables(document, sheetId, axis, kind, index, count,
      base.identities.nextTableColumn, budget, nextPivotField, generatedRegions, expandTableId, registry);
    const calculated = (yield* planCalculatedState(ownData({...base, document: authored.document,
      identities: {...base.identities, nextTableColumn: authored.nextTableColumn, nextPivotField: authored.nextPivotField}}), authored.changes, registry, limits, now, budget, false,
      {claims: yield* planMovedSpillClaims(base.calculation.spillAnchors, sheetId, cell => { const mapped = splice.mapIndex(cell[axis]); return mapped === null ? null : { ...cell, [axis]: mapped }; }, budget)}));
    if (calculated.status !== "prepared") return calculated;
    const settled = yield* planWorkbookCandidate(base, ownData(calculated.state), registry, limits, now, budget);
    if (settled.status !== "prepared") return settled;
    const final = settled.state;
    validateDocumentPivotPlacements({owners: final.document.pivotTables, calculations: final.calculation.pivots,
      sources: final.document.pivotSources, sheets: final.document.sheets, calculatedCells: final.calculation.cells,
      tables: final.document.tables}, budget);
    const state = axis !== "row" ? settled.state : mapAutomaticRows(ownData(settled.state), budget, row => {
      if (row.sheetId !== sheetId) return row;
      const mapped = splice.mapIndex(row.row);
      return mapped === null ? null : {...row, row: mapped};
    });
    return {...settled, state, validationSteps: ownData([{structuralSplice: {
      sheetId, axis, kind, size: splice.size, index, count,
    }}])};
  } catch (error) { return structuralRejection(error); }
}

function structuralRejection(error: unknown): CandidatePreparation {
    if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
    if (error instanceof PivotSourceResolutionError) return {status: "rejected", code: error.code, message: error.message};
    if (error instanceof TypeError) return {status: "rejected", code: "invalidStructuralEdit", message: error.message};
    throw error;
}

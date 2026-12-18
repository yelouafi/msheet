import {prepareTableTotalOverrides} from "./features/table-total-overrides";
import {clearManualRowsInBody, clearSnapshotRows, filterBody} from "./features/filter-snapshot-rows";
import {isSpreadsheetTableHeaderRowVisible} from "@msheet/core/tables";
import {classifyCriteriaChange, prepareFilterSnapshot, resolveFilterReapplyTarget} from "./prepare-filter-snapshot";
import {readSheetFilteredRows} from "./read-sheet-filtered-rows";
import {readCandidateEditorInput} from "./read-candidate-editor-input";
import {checkRangeTransferVisibility} from "./range-transfer-visibility";
import {resolveWholeAxisRanges, touchesWholeAxes, type WholeAxisRanges} from "./features/whole-axis-ranges";
import {captureEvaluationClock, type EvaluationClock} from "@msheet/core/temporal";
import {normalizeColorTheme, OFFICE_COLOR_THEME} from "@msheet/core/colors";
import { isCellCoordinate, MAX_SHEET_COUNT } from "@msheet/core/cell-address";
import {planImportedRows} from "./features/row-import";
import {PackedCellCodec} from "./internal/packed-cell-codec";
import {prepareTableConversion} from "./prepare-table-conversion";
import {mapAutomaticRows} from "./automatic-row-heights";
import {readEnvironmentNumeric} from "./formula-environment";
import {readPivotDetails} from "./read-pivot-details";
import {preparePivotDetailsCells} from "./features/pivot-details-cells";
import {ownCommandRejection} from "./command-rejection";
import type {WorksheetCopyOrigins} from "./internal/worksheet-copy-origins";
import { readVisibleRanges } from "./read-visible-ranges";
import type {WorkbookCommandEffects} from "./model/command-effects";
import {planRemoveDuplicates} from "./prepare-remove-duplicates";
import { runPivotCalculationPlan, type PivotCalculationPlan } from "./internal/pivot-calculation-plan";
import {planNameRename} from "./prepare-name-rename";
import {planRangePasteSpecial} from "./prepare-range-paste-special";
import {planRangePasteRegions} from "./prepare-range-paste-regions";
import {planPivotDuplicate} from "./prepare-pivot-duplicate";
import {prepareConditionalFormatDuplicate} from "./prepare-conditional-format-duplicate";
import {planRangeFill} from "./prepare-range-fill";
import { PivotFormulaPreflightError } from "./features/pivot-rule-formula-reader";
import {planAuthoredCellChanges} from "./prepare-authored-cell-changes";
import {prepareTableCellEditExpansions} from "./features/table-cell-edit-expansion";
import {planTableCellEdits} from "./prepare-table-cell-edits";
import {planRangeMove} from "./prepare-range-move";
import {prepareRangeMovePlacement} from "./features/range-move-placement";
import {prepareRangePastePlacement} from "./features/range-paste-placement";
import {resolveCapturedRangeOrigin} from "./features/resolve-captured-range-origin";
import {readDocumentRecord} from "./model/document-record";
import {planRangeCopy} from "./prepare-range-copy";
import { prepareSheetMove } from "./features/sheets";
import type { WorkbookStructuralChange } from "./model/structural-change";
import { planStructuralCandidate } from "./prepare-structural-candidate";
import { planRangeCellShift } from "./prepare-range-cell-shift";
import { prepareNameSheetCreation } from "./features/name-sheet-creation";
import {prepareNameGridGrowth} from "./features/name-grid-growth";
import {growSheetGridState} from "./grow-sheet-grid-state";
import { prepareTrimWhitespace } from "./features/trim-whitespace";
import { prepareClearRangeMetadata } from "./prepare-clear-range-metadata";
import { prepareRangeTargets, prepareRangeBounds } from "./features/range-targets";
import { prepareClearContent, planSparseClearCells, retainClearedCellFormats, SpillClearError } from "./features/clear-content";
import { prepareSlicerPresentation } from "./prepare-slicer-presentation";
import { planSheetCopy } from "./prepare-sheet-copy";
import {prepareFormatAxisFormats} from "./features/format-axis-formats";
import { prepareBorderPreset } from "./features/border-preset";
import { planSlicerConnections } from "./prepare-slicer-connections";
import { planSlicerSelectionCommand } from "./prepare-slicer-selection";
import { prepareSlicerCreation } from "./prepare-slicer-creation";
import { planSlicerDeletion } from "./prepare-slicer-deletion";
import { prepareVisualObjectEdit } from "./prepare-visual-object-edit";
import { prepareObjectDuplicate } from "./prepare-object-duplicate";
import type { ValidationStep, ValidationRowPermutation } from "./model/validation-step";
import { planWorkbookCandidate } from "./prepare-workbook-candidate";
import {planOutlineEdit} from "./prepare-outline-edit";
import { prepareCellAnnotations } from "./features/cell-annotations";
import { prepareCellMerges } from "./features/cell-merges";
import { prepareSheetProtection } from "./features/sheet-protection";
import { decodeDocumentPrintSettings } from "./features/document-print-settings";
import { checkCellCommandProtection } from "./features/cell-command-protection";
import { checkFilterProtection, tableHasAutoFilter } from "./features/filter-protection";
import { checkDefinitionCommandProtection } from "./features/definition-command-protection";
import { checkPivotCommandProtection } from "./features/pivot-command-protection";
import { validateCommandWrites } from "./validate-command-writes";
import type { WorkbookCommandFeedback } from "./command-feedback";
import { prepareDataValidationEdit } from "./prepare-data-validation-edit";
import { preparePivotFormatScopes } from "./prepare-pivot-format-scopes";
import { prepareConditionalFormatEdit } from "./prepare-conditional-format-edit";
import { prepareConditionalFormatRemoval } from "./features/conditional-format-removal";
import { prepareConditionalFormatClear } from "./features/conditional-format-clear";
import { prepareConditionalFormatOrder } from "./features/conditional-format-order";
import {planTableColumnResizeCommand} from "./prepare-table-column-resize";
import { prepareTableStyle } from "./features/table-style";
import { renameNamedRangeQualifierRefsInFormula, renameTableRefsInFormula, invalidateTableColumnRefsInFormula } from "@msheet/formula-language";
import { prepareTableRemoval } from "./features/table-removal";
import {planTableRowResizeCommand} from "./prepare-table-row-resize";
import { prepareTableColumnTotal, prepareTableTotalCells } from "./features/table-totals";
import { prepareTableTotalGeometry } from "./features/table-total-geometry";
import { prepareTableColumnFormula } from "./features/table-column-formula";
import {planSort} from "./prepare-sort";
import { prepareFilterDefinition } from "./features/filter-definition";
import { prepareAxisVisibility, prepareAxisRangeVisibility } from "./features/axis-visibility";
import { prepareSheetObjectRemoval } from "./features/sheet-object-removal";
import { writeTableHeaderCells } from "./features/table-headers";
import { equalData } from "./internal/equal-data";
import { prepareTableName } from "./features/table-name";
import { doBoundsIntersect, isCoordInBounds, normalizeBounds } from "@msheet/core/bounds";
import { prepareName } from "./features/names";
import { getNamedRangeStorageKey } from "@msheet/core/named-ranges";
import { prepareTableCreation } from "./features/table-creation";
import { prepareFormulaRewrite, prepareSheetReferenceRename } from "./features/sheet-references";
import { CalculationLimitError, createCommandBudget, DEFAULT_CALCULATION_LIMITS, type CalculationBudget, type CalculationLimits } from "./model/calculation-limits";
import { normalizeDocumentColor } from "@msheet/core/document-colors";
import type { WorkbookCommand } from "./commands";
import type { AuthoredRangeFilter, AuthoredCell, AuthoredSheet, CalculatedPivot, WorkbookState } from "./model/workbook";
import type {GeneratedSheet} from "./model/generated-sheet";
import type {CellCoord} from "@msheet/core/types";
import { ownData, type Immutable } from "./internal/owned-data";
import type { Version } from "./internal/version-store";
import type { Preparation } from "./internal/command-coordinator";
import { prepareCustomColor, prepareSettings } from "./features/settings";
import { prepareSheetCreation, prepareSheetOrder, prepareSheetPresentation } from "./features/sheets";
import { prepareSheetDimensions } from "./features/sheet-dimensions";
import { prepareCellBorders } from "./features/cell-borders";
import { prepareCellFormatting } from "./features/cell-formatting";
import { planCellInputs, planCellInputProjection } from "./features/cell-input";
import { preparePivotName } from "./features/pivot-name";
import { planPivotSourceEdit } from "./prepare-pivot-source-edit";
import {planPivotMovement} from "./prepare-pivot-movement";
import { planPivotDeletion } from "./prepare-pivot-deletion";
import { planPivotDefinitionEdit } from "./prepare-pivot-definition-edit";
import { planPivotCreation } from "./prepare-pivot-creation";
import { planSheetDeletion } from "./prepare-sheet-deletion";
import { planSettledPivotRefresh } from "./prepare-settled-pivot-refresh";
import { planCalculatedState } from "./prepare-calculated-state";
import { CellEditor, readStoredCell } from "./internal/cell-store";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";

type OperationPreparation = Preparation<WorkbookState> & {readonly duplicateRemovals?: WorkbookCommandFeedback["duplicateRemovals"]; readonly validationSteps?: readonly Immutable<ValidationStep>[]; readonly rowPermutation?: Immutable<ValidationRowPermutation>;
  readonly retainedPivots?: Readonly<Record<string, Immutable<CalculatedPivot>>>};

/** Explicit workbook orchestration. It grants features only their own inputs;
 * no feature can call back into this dispatcher or publish intermediate work. */
export function prepareWorkbookCommand(...args: Parameters<typeof planWorkbookCommand>): Preparation<WorkbookState, WorkbookCommandFeedback, WorkbookCommandEffects> {
  return runPivotCalculationPlan(planWorkbookCommand(...args));
}

export function* planWorkbookCommand(base: Version<WorkbookState>, command: Immutable<WorkbookCommand>, registry: FormulaFunctionRegistryReadView, limits: CalculationLimits = DEFAULT_CALCULATION_LIMITS, clock: EvaluationClock = captureEvaluationClock(new Date()), budget: CalculationBudget = createCommandBudget(limits), copyOrigins?: WorksheetCopyOrigins): PivotCalculationPlan<Preparation<WorkbookState, WorkbookCommandFeedback, WorkbookCommandEffects>> {
  // Presentation-only commands retain the complete committed evaluation state.
  // They must not settle calculation or capture a new volatile clock/seed.
  if (command?.kind === "sheet.setZoom") {
    const prepared = yield* planCommand(base, command, registry, limits, budget, base.state, copyOrigins);
    return prepared.status === "rejected" ? ownCommandRejection(prepared)
      : prepared.status === "prepared" ? {status: "prepared", state: prepared.state} : {status: "unchanged"};
  }
  const evaluation = {...clock, randomSeed: Math.floor(Math.random() * 4294967296)};
  const captured = ownData({...base.state, evaluation});
  const prepared = yield* planCommand({...base, state: captured}, command, registry, limits, budget, base.state, copyOrigins);
  if (prepared.status === "rejected") return ownCommandRejection(prepared);
  const settled = prepared.status === "prepared"
    ? yield* planWorkbookCandidate(base.state, ownData(prepared.state), registry, limits, budget, prepared.retainedPivots) : prepared;
  if (settled.status === "rejected") return ownCommandRejection(settled);
  try {
    // Axis transfers must retain a visible lane under the candidate snapshots.
    if (settled.status === "prepared") for (const step of prepared.validationSteps ?? []) {
      const command = step.command;
      if (command?.kind !== "range.paste" && command?.kind !== "range.move" && command?.kind !== "range.pasteSpecial") continue;
      const sheetId = command.targetSheetId;
      const refusal = checkRangeTransferVisibility(base.state.document.sheets[sheetId], settled.state.document.sheets[sheetId],
        readSheetFilteredRows(settled.state.document, sheetId), budget);
      if (refusal) return refusal;
    }
    const validation = validateCommandWrites(settled.status === "prepared" ? ownData(settled.state) : base.state, prepared.validationSteps ?? [], registry, limits, budget);
    if (validation.some(issue => issue.behavior === "reject"))
      return {status: "rejected", code: "dataValidation", message: "Cell input violates data validation.", feedback: {validation}};
    const effects: WorkbookStructuralChange[] = [];
    if (settled.status === "prepared") for (const step of prepared.validationSteps ?? []) {
      budget.charge("maxExpressionSteps", 1);
      if (step.structuralSplice) {
        const item = step.structuralSplice;
        budget.charge("maxMaterializedCells", 1);
        effects.push({sheetId: item.sheetId, axis: item.axis === "row" ? "row" : "column", operation: item.kind, index: item.index, count: item.count,
          ...(item.lane ? {lane: item.lane} : {})});
      }
    }
    return {...settled, effects: {structure: effects, ...(prepared.duplicateRemovals ? {duplicateRemovals: prepared.duplicateRemovals} : {})}, feedback: {...(prepared.duplicateRemovals ? {duplicateRemovals: prepared.duplicateRemovals} : {}), ...(validation.length ? {validation} : {})}};
  } catch (error) {
    if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
    throw error;
  }
}

function* planCommand(base: Version<WorkbookState>, command: Immutable<WorkbookCommand>, registry: FormulaFunctionRegistryReadView,
  limits: CalculationLimits, budget: CalculationBudget, commandBase: Immutable<WorkbookState>, copyOrigins?: WorksheetCopyOrigins, preserveFormatOnUnchangedEditorText = false): PivotCalculationPlan<OperationPreparation> {
  try {
    const rejected = checkDefinitionCommandProtection(command, {
      isProtected: id => Object.hasOwn(base.state.document.sheets, id) && base.state.document.sheets[id].protection !== undefined,
      tableSheetId: id => Object.hasOwn(base.state.document.tables, id) ? base.state.document.tables[id].sheetId : undefined,
    }, budget);
    if (rejected) return rejected;
    const pivotRejected = checkPivotCommandProtection(command, {
      canUsePivot: id => !Object.hasOwn(base.state.document.sheets, id)
        || !base.state.document.sheets[id].protection || base.state.document.sheets[id].protection!.permissions.pivotTables,
      pivotSheetId: id => Object.hasOwn(base.state.document.pivotTables, id) ? base.state.document.pivotTables[id].sheetId : undefined,
      sourcePivotSheets: function* (id) {
        for (const pivotId in base.state.document.pivotTables) {
          if (!Object.hasOwn(base.state.document.pivotTables, pivotId)) continue;
          budget.charge("maxCellReads", 1);
          const pivot = base.state.document.pivotTables[pivotId];
          if (pivot.sourceId === id) yield pivot.sheetId;
        }
      },
    }, budget);
    if (pivotRejected) return pivotRejected;
  } catch (error) {
    if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
    throw error;
  }
  if (command && (command.kind === "sheet.setDimensions" || command.kind === "sheet.setAxisVisibility" || command.kind === "sheet.setAxisRangeVisibility")
    && typeof command.sheetId === "string" && Object.hasOwn(base.state.document.sheets, command.sheetId)
    && (command.axis === "row" || command.axis === "column")
    && (command.kind === "sheet.setAxisRangeVisibility" ? Array.isArray(command.ranges) && command.ranges.length : Array.isArray(command.writes) && command.writes.length)) {
    const protection = base.state.document.sheets[command.sheetId].protection;
    if (protection && !protection.permissions[command.axis === "row" ? "formatRows" : "formatColumns"])
      return {status: "rejected", code: "worksheetProtected", message: "Worksheet protection does not permit changing this axis."};
  }
  if (command && (command.kind === "cells.write" || command.kind === "cells.format" || command.kind === "cells.borders" || command.kind === "cells.annotate")
    && typeof command.sheetId === "string" && Object.hasOwn(base.state.document.sheets, command.sheetId)) {
    const sheet = base.state.document.sheets[command.sheetId];
    try {
      const rejected = checkCellCommandProtection(sheet.protection, sheet.cells, command, budget, sheet);
      if (rejected) return rejected;
    } catch (error) {
      if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
      throw error;
    }
  }
  let prepared: OperationPreparation;
  try {prepared = yield* planCommandCore(base, command, registry, limits, budget, commandBase, copyOrigins, preserveFormatOnUnchangedEditorText);}
  catch (error) {
    if (error instanceof PivotFormulaPreflightError) return {status: "rejected", code: "invalidPivotFormula", message: error.message};
    if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
    throw error;
  }
  if (prepared.status === "rejected" || command.kind === "sheet.setZoom") return prepared;
  // Derived commands retain their concrete write intents for final validation,
  // including when later batch members move or overwrite the affected cells.
  const validationSteps = prepared.validationSteps ?? (command.kind === "workbook.batch" ? prepared.validationSteps
    : command.kind === "cells.write" || command.kind === "cells.merge" || prepared.rowPermutation
      ? ownData([{command, ...(prepared.rowPermutation ? {rowPermutation: prepared.rowPermutation} : {})}]) : undefined);
  if (prepared.status === "unchanged") return {...prepared, validationSteps};
  // Every private command result must have consistent semantic ownership before
  // another batch member can delete/rewrite its former owner. Full calculation
  // and visibility feedback still settle once at the outer command boundary.
  try { return {status: "prepared", state: preparePivotFormatScopes(ownData(prepared.state), budget, registry), validationSteps, duplicateRemovals: prepared.duplicateRemovals,
    ...(prepared.retainedPivots ? {retainedPivots: prepared.retainedPivots} : {})}; }
  catch (error) {
    if (error instanceof PivotFormulaPreflightError) return {status: "rejected", code: "invalidPivotFormula", message: error.message};
    if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
    throw error;
  }
}

/** Check axes before materialising candidates, then concrete targets before writes. */
function touchesFormatPivot(resolved: WholeAxisRanges, regions: GeneratedSheet["regions"], budget: CalculationBudget,
  candidates?: readonly CellCoord[]): boolean {
  if (candidates) {
    for (const target of candidates) for (const region of regions) {
      budget.charge("maxCellReads", 1);
      if (isCoordInBounds(normalizeBounds(region.range), target)) return true;
    }
  } else for (const region of regions) {
    budget.charge("maxExpressionSteps", 1);
    if (touchesWholeAxes(resolved, normalizeBounds(region.range), budget)) return true;
  }
  return false;
}

/** One publication tail for cell and range formatting, including axis-only edits. */
function prepareFormattedSheet(state: Immutable<WorkbookState>, sheet: Immutable<AuthoredSheet>,
  formatted: ReturnType<typeof prepareCellFormatting>, budget: CalculationBudget,
  axes: Pick<Immutable<AuthoredSheet>, "rowFormats" | "columnFormats"> = sheet): OperationPreparation {
  if (!formatted.changes.length && axes.rowFormats === sheet.rowFormats && axes.columnFormats === sheet.columnFormats)
    return {status: "unchanged"};
  const next = {...sheet, cells: formatted.cells,
    gridRows: Math.max(sheet.gridRows, formatted.requiredRows), gridCols: Math.max(sheet.gridCols, formatted.requiredCols)};
  if (axes.rowFormats) next.rowFormats = axes.rowFormats; else delete next.rowFormats;
  if (axes.columnFormats) next.columnFormats = axes.columnFormats; else delete next.columnFormats;
  const document = state.document, sheets = {...document.sheets, [sheet.id]: next};
  const namedRanges = prepareNameGridGrowth(document.namedRanges, document.sheets, sheets, budget);
  const tables = prepareTableTotalOverrides(document.tables, sheet.id, formatted.changes, budget, true);
  return {status: "prepared", state: {...state, document: {...document, sheets, namedRanges, tables}}};
}

function* planCommandCore(base: Version<WorkbookState>, command: Immutable<WorkbookCommand>, registry: FormulaFunctionRegistryReadView,
  limits: CalculationLimits, budget: CalculationBudget, commandBase: Immutable<WorkbookState>, copyOrigins?: WorksheetCopyOrigins, preserveFormatOnUnchangedEditorText = false): PivotCalculationPlan<OperationPreparation> {
  if (!command || typeof command !== "object" || Array.isArray(command)) {
    return { status: "rejected", code: "invalidCommand", message: "Expected a workbook command." };
  }
  const document = base.state.document;
  switch (command.kind) {
    case "workbook.ensureGrid":
    case "sheet.ensureGrid": {
      if (command.kind === "sheet.ensureGrid" && (typeof command.sheetId !== "string" || !Object.hasOwn(document.sheets, command.sheetId)))
        return {status: "rejected", code: "missingSheet", message: "The worksheet does not exist."};
      try {
        const state = growSheetGridState(base.state, command.kind === "sheet.ensureGrid" ? command.sheetId : undefined, command, budget);
        return state === base.state ? {status: "unchanged"} : {status: "prepared", state};
      } catch (error) {
        if (error instanceof TypeError) return {status: "rejected", code: "invalidGridSize", message: error.message};
        throw error;
      }
    }
    case "cells.edit": {
      // Compare once against the base editor text, before table growth can fill
      // calculated followers. Bulk entry (Paste/Replace) always infers formats.
      let preserveFormatOnUnchangedEditorText = false;
      if (typeof command.sheetId === "string" && Object.hasOwn(document.sheets, command.sheetId)
        && typeof command.input === "string" && isCellCoordinate(command.row, command.col)) {
        preserveFormatOnUnchangedEditorText = command.input === readCandidateEditorInput(base.state, command.sheetId,
          command.row, command.col, registry, budget);
      }
      return yield* planCommand(base, {kind: "cells.editMany", sheetId: command.sheetId, expectedRevision: command.expectedRevision,
        writes: [{row: command.row, col: command.col, input: command.input}]}, registry, limits, budget, commandBase, copyOrigins, preserveFormatOnUnchangedEditorText);
    }
    case "cells.editMany": {
      const write = {...command, kind: "cells.write" as const};
      const initial = yield* planCommand(base, write, registry, limits, budget, commandBase, copyOrigins, preserveFormatOnUnchangedEditorText);
      if (initial.status !== "prepared") return initial;
      let state = ownData(initial.state);
      const validationSteps = [...initial.validationSteps ?? []];
      const retainedPivots = {...initial.retainedPivots};
      const sheet = state.document.sheets[command.sheetId], tables = Object.values(state.document.tables);
      if (!tables.some(table => table.sheetId === sheet.id)) return initial;
      budget.charge("maxMaterializedCells", tables.length);
      const expansion = prepareTableCellEditExpansions(sheet, tables, state.calculation.cells[sheet.id] ?? null,
        state.calculation.generated[sheet.id], command.writes, budget);
      // Growth fills calculated followers. Restore the complete triggering edit
      // before grouped inference so literals and all source formulas survive.
      if (expansion.some(item => item.kind === "table.resizeRows")) {budget.charge("maxMaterializedCells", 1); expansion.push(write);}
      for (const followup of expansion) {
        const result = yield* planCommand({...base, state}, followup, registry, limits, budget, commandBase, copyOrigins, followup === write && preserveFormatOnUnchangedEditorText);
        if (result.status === "rejected") return result;
        if (result.validationSteps) for (const step of result.validationSteps) {budget.charge("maxMaterializedCells", 1); validationSteps.push(step);}
        if (result.retainedPivots) for (const [id, pivot] of Object.entries(result.retainedPivots)) {budget.charge("maxMaterializedCells", 1); retainedPivots[id] = pivot;}
        if (result.status === "prepared") state = ownData(result.state);
      }
      const inferred = yield* planTableCellEdits(state, command.sheetId, command.writes, registry, limits, budget);
      if (inferred.status === "rejected") return inferred;
      if (inferred.status === "prepared") state = ownData(inferred.state);
      return {status: "prepared", state, validationSteps: ownData(validationSteps), retainedPivots: ownData(retainedPivots)};
    }
    case "range.shiftCells": return yield* planRangeCellShift(base.state, command, registry, limits, budget);
    case "range.autofill":
    case "range.fill": return (yield* planRangeFill(base.state, command, registry, limits, budget));
    case "range.pasteSpecial": return (yield* planRangePasteSpecial(base.state, command, registry, limits, budget, copyOrigins));
    case "range.pasteRegions": return yield* planRangePasteRegions(base.state, command, registry, limits, budget, copyOrigins);
    case "range.copy": return (yield* planRangeCopy(base.state, command, registry, limits, budget, {copyOrigins}));
    case "range.paste": {
      if (command.targetPlacement === undefined) return yield* planRangeCopy(base.state, command, registry, limits, budget, {copyOrigins});
      let commands;
      try {
        readDocumentRecord(command, ["kind", "source", "targetSheetId", "targetStart", "targetPlacement"]);
        if (typeof command.targetSheetId !== "string" || !Object.hasOwn(document.sheets, command.targetSheetId))
          throw new TypeError("Range paste requires an existing destination worksheet.");
        const target = document.sheets[command.targetSheetId];
        const source = resolveCapturedRangeOrigin(command.source, document.sheets, copyOrigins, budget);
        commands = prepareRangePastePlacement({...command, source}, {id: target.id, name: target.name, rows: target.gridRows, cols: target.gridCols}, budget, registry);
      } catch (error) {
        if (!(error instanceof TypeError)) throw error;
        return {status: "rejected", code: "invalidRangePaste", message: error.message};
      }
      return yield* planCommand(base, {kind: "workbook.batch", commands}, registry, limits, budget, commandBase, copyOrigins);
    }
    case "range.move": {
      try {
        readDocumentRecord(command, ["kind", "sourceSheetId", "sourceRange", "targetSheetId", "targetStart", "targetPlacement"]);
      } catch (error) {
        if (!(error instanceof TypeError)) throw error;
        return {status: "rejected", code: "invalidRangeMove", message: "Range moves accept source and destination geometry, not caller-prepared writes or metadata."};
      }
      if (command.targetPlacement !== undefined) {
        if (typeof command.sourceSheetId !== "string" || typeof command.targetSheetId !== "string"
          || !Object.hasOwn(document.sheets, command.sourceSheetId) || !Object.hasOwn(document.sheets, command.targetSheetId))
          return {status: "rejected", code: "invalidRangeMove", message: "Range move requires existing source and destination worksheets."};
        const source = document.sheets[command.sourceSheetId], target = document.sheets[command.targetSheetId];
        const expansion = prepareRangeMovePlacement(command, {rows: source.gridRows, cols: source.gridCols},
          {rows: target.gridRows, cols: target.gridCols}, budget);
        if (expansion.status === "rejected") return expansion;
        return yield* planCommand(base, {kind: "workbook.batch", commands: expansion.commands}, registry, limits, budget, commandBase, copyOrigins);
      }
      const result = yield* planRangeMove(base.state, command, registry, limits, budget);
      return result;
    }
    case "table.spliceRows": {
      const table = typeof command.tableId === "string" && Object.hasOwn(document.tables, command.tableId) ? document.tables[command.tableId] : undefined;
      if (!table) return {status: "rejected", code: "missingTable", message: "The table does not exist."};
      const bounds = normalizeBounds(table.range);
      const bodyStart = bounds.topLeft.row + (table.hasHeaders ? 1 : 0);
      const bodyRows = Math.max(0, bounds.bottomRight.row - bodyStart + 1 - (table.showTotals ? 1 : 0));
      if ((command.operation !== "insert" && command.operation !== "delete") || !Number.isSafeInteger(command.index) || command.index < 0
        || command.index > bodyRows || !Number.isSafeInteger(command.count) || command.count < 1)
        return {status: "rejected", code: "invalidTableRows", message: "Expected a valid table body row edit."};
      const count = command.operation === "delete" ? Math.min(command.count, bodyRows - command.index) : command.count;
      if (!count || command.operation === "delete" && count === bodyRows && !table.hasHeaders && !table.showTotals)
        return {status: "rejected", code: "invalidTableRows", message: "A table must retain at least one row."};
      return yield* planStructuralCandidate(base.state, table.sheetId, "row", command.operation, bodyStart + command.index, count,
        registry, limits, budget, command.operation === "insert" ? table.id : undefined);
    }
    case "table.spliceColumns": {
      const table = typeof command.tableId === "string" && Object.hasOwn(document.tables, command.tableId) ? document.tables[command.tableId] : undefined;
      if (!table) return {status: "rejected", code: "missingTable", message: "The table does not exist."};
      const width = table.columns.length;
      if ((command.operation !== "insert" && command.operation !== "delete") || !Number.isSafeInteger(command.index) || command.index < 0
        || command.index > width || !Number.isSafeInteger(command.count) || command.count < 1)
        return {status: "rejected", code: "invalidTableColumns", message: "Expected a valid table column edit."};
      const count = command.operation === "delete" ? Math.min(command.count, width - command.index) : command.count;
      if (!count || command.operation === "delete" && count >= width)
        return {status: "rejected", code: "invalidTableColumns", message: "A table must retain at least one column."};
      const bounds = normalizeBounds(table.range);
      return yield* planStructuralCandidate(base.state, table.sheetId, "col", command.operation, bounds.topLeft.col + command.index, count,
        registry, limits, budget, command.operation === "insert" ? table.id : undefined);
    }
    case "sheet.spliceAxis": {
      if (typeof command.sheetId !== "string" || !Object.hasOwn(document.sheets, command.sheetId))
        return {status: "rejected", code: "missingSheet", message: "The worksheet does not exist."};
      if (command.axis !== "row" && command.axis !== "column")
        return {status: "rejected", code: "invalidStructuralEdit", message: "Expected a row or column axis."};
      return yield* planStructuralCandidate(base.state, command.sheetId, command.axis === "row" ? "row" : "col",
        command.operation, command.index, command.count, registry, limits, budget);
    }
    case "sheet.setPrintSettings": {
      if (typeof command.sheetId !== "string" || !Object.hasOwn(document.sheets, command.sheetId))
        return {status: "rejected", code: "missingSheet", message: "The worksheet does not exist."};
      const sheet = document.sheets[command.sheetId];
      if (sheet.protection) return {status: "rejected", code: "worksheetProtected", message: "Remove worksheet protection before changing print settings."};
      try {
        const printSettings = command.settings === null ? undefined
          : decodeDocumentPrintSettings(command.settings, {rows: sheet.gridRows, cols: sheet.gridCols}, budget);
        if (equalData(printSettings, sheet.printSettings)) return {status: "unchanged"};
        const {printSettings: _old, ...rest} = sheet;
        const next = printSettings ? {...rest, printSettings} : rest;
        return {status: "prepared", state: ownData({...base.state, document: {...document, sheets: {...document.sheets, [sheet.id]: next}}})};
      } catch (error) {
        if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
        if (error instanceof TypeError) return {status: "rejected", code: "invalidPrintSettings", message: error.message};
        throw error;
      }
    }
    case "slicer.setPresentation":
      return prepareSlicerPresentation(base.state, command, budget);
    case "slicer.setConnections":
      return yield* planSlicerConnections(commandBase, base.state, command, registry, limits, budget);
    case "slicer.setSelection":
      return yield* planSlicerSelectionCommand(commandBase, base.state, command, registry, limits, budget);
    case "slicer.create":
      return prepareSlicerCreation(base.state, command, budget);
    case "slicer.delete":
      return yield* planSlicerDeletion(commandBase, base.state, command.objectIds, registry, limits, budget);
    case "chart.create": case "chart.update": case "chart.delete":
    case "image.create": case "image.update": case "image.delete":
      return prepareVisualObjectEdit(base.state, command, budget, limits);
    case "object.duplicate":
      return prepareObjectDuplicate(base.state, command.objectId, budget);
    case "outline.create": case "outline.setCollapsed": case "outline.setCollapsedMany": case "outline.remove":
      return (yield* planOutlineEdit(base.state, command, registry, limits, budget));
    case "cells.merge": case "cells.unmerge": {
      if (typeof command.sheetId !== "string" || !Object.hasOwn(document.sheets, command.sheetId))
        return {status: "rejected", code: "missingSheet", message: "The worksheet does not exist."};
      const sheet = document.sheets[command.sheetId];
      if (sheet.protection) return {status: "rejected", code: "worksheetProtected", message: "Remove worksheet protection before changing merges."};
      try {
        const result = prepareCellMerges({cells: sheet.cells, calculated: base.state.calculation.cells[sheet.id] ?? null,
          merges: sheet.merges, grid: {rows: sheet.gridRows, cols: sheet.gridCols}, blocked: (function* () {
            for (const id in document.tables) {
              budget.charge("maxCellReads", 1);
              if (Object.hasOwn(document.tables, id) && document.tables[id].sheetId === sheet.id) yield document.tables[id].range;
            }
            for (const region of base.state.calculation.generated[sheet.id]?.regions ?? []) yield region.range;
          })()}, command, budget);
        if (result.merges === sheet.merges && !result.changes.length) return {status: "unchanged"};
        return (yield* planCalculatedState(ownData({...base.state, document: {...document, sheets: {...document.sheets,
          [sheet.id]: {...sheet, cells: result.cells, merges: result.merges}}}}), {[sheet.id]: result.changes}, registry, limits, budget));
      } catch (error) {
        if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
        if (error instanceof TypeError) return {status: "rejected", code: "invalidMerge", message: error.message};
        throw error;
      }
    }
    case "sheet.protect": case "sheet.unprotect": {
      if (typeof command.sheetId !== "string" || !Object.hasOwn(document.sheets, command.sheetId))
        return {status: "rejected", code: "missingSheet", message: "The worksheet does not exist."};
      const sheet = document.sheets[command.sheetId];
      try {
        const result = prepareSheetProtection(sheet.protection, command, {rows: sheet.gridRows, cols: sheet.gridCols}, budget);
        if (result.status !== "prepared") return result;
        const {protection: _old, ...rest} = sheet;
        const next = result.protection ? {...rest, protection: result.protection} : rest;
        return {status: "prepared", state: ownData({...base.state, document: {...document, sheets: {...document.sheets, [sheet.id]: next}}})};
      } catch (error) {
        if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
        if (error instanceof TypeError) return {status: "rejected", code: "invalidProtection", message: error.message};
        throw error;
      }
    }
    case "cells.annotate": {
      if (typeof command.sheetId !== "string" || !Object.hasOwn(document.sheets, command.sheetId))
        return {status: "rejected", code: "missingSheet", message: "The worksheet does not exist."};
      const sheet = document.sheets[command.sheetId];
      try {
        const prepared = prepareCellAnnotations(sheet.cells, command.writes, {rows: sheet.gridRows, cols: sheet.gridCols}, budget);
        if (!prepared.changes.length) return {status: "unchanged"};
        return {status: "prepared", state: ownData({...base.state, document: {...document,
          sheets: {...document.sheets, [sheet.id]: {...sheet, cells: prepared.cells}}}})};
      } catch (error) {
        if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
        if (error instanceof TypeError) return {status: "rejected", code: "invalidCellAnnotation", message: error.message};
        throw error;
      }
    }
    case "dataValidation.apply": case "dataValidation.create": case "dataValidation.update": case "dataValidation.remove": case "dataValidation.clearRanges":
      return prepareDataValidationEdit(base.state, command, registry, budget);
    case "conditionalFormat.duplicate":
      return prepareConditionalFormatDuplicate(base.state, command, budget);
    case "conditionalFormat.create": case "conditionalFormat.update":
      return prepareConditionalFormatEdit(base.state, command, registry, budget);
    case "conditionalFormat.remove": case "conditionalFormat.reorder": case "conditionalFormat.clearRanges": {
      if (typeof command.sheetId !== "string" || !Object.hasOwn(document.sheets, command.sheetId))
        return {status: "rejected", code: "missingSheet", message: "The worksheet does not exist."};
      const sheet = document.sheets[command.sheetId], current = sheet.conditionalFormats ?? [];
      try {
        const conditionalFormats = command.kind === "conditionalFormat.clearRanges"
          ? prepareConditionalFormatClear(current, command.ranges, budget, registry)
          : command.kind === "conditionalFormat.remove"
          ? prepareConditionalFormatRemoval(current, command.ruleIds, budget)
          : prepareConditionalFormatOrder(current, command.ruleIds, budget);
        if (conditionalFormats === current) return {status: "unchanged"};
        return {status: "prepared", state: ownData({...base.state, document: {...document,
          sheets: {...document.sheets, [sheet.id]: {...sheet, conditionalFormats}},
        }})};
      } catch (error) {
        if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
        if (error instanceof TypeError) return {status: "rejected", code: "invalidConditionalFormat", message: error.message};
        throw error;
      }
    }
    case "table.setStyle": {
      if (typeof command.tableId !== "string" || !Object.hasOwn(document.tables, command.tableId))
        return {status: "rejected", code: "missingTable", message: "The table does not exist."};
      try {
        const table = document.tables[command.tableId], next = prepareTableStyle(table, command.options);
        if (next === table) return {status: "unchanged"};
        const sheet = document.sheets[table.sheetId];
        const cleared = table.filter && !next.filter ? clearManualRowsInBody(sheet, filterBody(table), budget) : sheet;
        return (yield* planCalculatedState(ownData({...base.state, document: {...document, sheets: {...document.sheets, [sheet.id]: cleared}, tables: {...document.tables, [table.id]: next}}}),
          {}, registry, limits, budget, true, {includeVolatile: false, visibilityChanged: cleared !== sheet}));
      } catch (error) {
        if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
        if (error instanceof TypeError) return {status: "rejected", code: "invalidTableStyle", message: error.message};
        throw error;
      }
    }
    case "table.resizeColumns": return (yield* planTableColumnResizeCommand(base.state, command, registry, limits, budget));
    case "table.resizeRows": return (yield* planTableRowResizeCommand(base.state, command, registry, limits, budget));
    case "table.setTotalsVisible": case "table.setColumnTotal": {
      if (typeof command.tableId !== "string" || !Object.hasOwn(document.tables, command.tableId))
        return {status: "rejected", code: "missingTable", message: "The table does not exist."};
      const table = document.tables[command.tableId], sheet = document.sheets[table.sheetId];
      if (!sheet) return {status: "rejected", code: "missingSheet", message: "The table worksheet does not exist."};
      try {
        const prepared = command.kind === "table.setTotalsVisible"
          ? prepareTableTotalGeometry(table, command.visible, {sheet, tables: Object.values(document.tables),
            calculated: base.state.calculation.cells[sheet.id] ?? null, generated: base.state.calculation.generated[sheet.id]}, budget)
          : {table: prepareTableColumnTotal(table, command.columnId, command.total), cells: sheet.cells, changes: []};
        if (command.kind === "table.setTotalsVisible" && prepared.table === table && !prepared.changes.length) return {status: "unchanged"};
        const totals = prepareTableTotalCells(prepared.table, prepared.cells, budget, command.kind === "table.setColumnTotal" ? command.columnId : undefined);
        if (prepared.table === table && !prepared.changes.length && !totals.changes.length) return {status: "unchanged"};
        return (yield* planCalculatedState(ownData({...base.state, document: {...document,
          tables: {...document.tables, [table.id]: prepared.table}, sheets: {...document.sheets, [sheet.id]: {...sheet, cells: totals.cells}},
        }}), {[sheet.id]: [...prepared.changes, ...totals.changes]}, registry, limits, budget, true));
      } catch (error) {
        if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
        if (error instanceof TypeError) return {status: "rejected", code: "invalidTableTotals", message: error.message};
        throw error;
      }
    }
    case "table.setColumnFormula": {
      if (typeof command.tableId !== "string" || !Object.hasOwn(document.tables, command.tableId))
        return {status: "rejected", code: "missingTable", message: "The table does not exist."};
      const table = document.tables[command.tableId], sheet = document.sheets[table.sheetId];
      if (!sheet) return {status: "rejected", code: "missingSheet", message: "The table worksheet does not exist."};
      try {
        const result = prepareTableColumnFormula(table, sheet.cells, command.columnId, command.formula, command.overridePolicy, budget);
        if (result.table === table && !result.changes.length) return {status: "unchanged"};
        return (yield* planCalculatedState(ownData({...base.state, document: {...document,
          tables: {...document.tables, [table.id]: result.table}, sheets: {...document.sheets, [sheet.id]: {...sheet, cells: result.cells}},
        }}), {[sheet.id]: result.changes}, registry, limits, budget, true));
      } catch (error) {
        if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
        if (error instanceof TypeError) return {status: "rejected", code: "invalidColumnFormula", message: error.message};
        throw error;
      }
    }
    case "range.removeDuplicates": case "table.removeDuplicates":
      return yield* planRemoveDuplicates(base.state, command, registry, limits, budget);
    case "range.sort": case "table.sort":
      return (yield* planSort(base.state, command, registry, limits, budget));
    case "sheet.setAxisVisibility": case "sheet.setAxisRangeVisibility": {
      if (typeof command.sheetId !== "string" || !Object.hasOwn(document.sheets, command.sheetId))
        return {status: "rejected", code: "missingSheet", message: "The worksheet does not exist."};
      if (command.axis !== "row" && command.axis !== "column") return {status: "rejected", code: "invalidAxisVisibility", message: "Expected a row or column axis."};
      const sheet = document.sheets[command.sheetId], field = command.axis === "row" ? "hiddenRows" : "hiddenColumns";
      const current = sheet[field] ?? {};
      try {
        const count = command.axis === "row" ? sheet.gridRows : sheet.gridCols;
        const next = command.kind === "sheet.setAxisRangeVisibility"
          ? prepareAxisRangeVisibility(current, count, command.ranges, command.hidden, budget)
          : prepareAxisVisibility(current, count, command.writes, budget);
        let candidateDocument = next === current ? document : ownData({...document, sheets: {...document.sheets, [sheet.id]: {...sheet, [field]: next}}});
        if (command.axis === "row") {
          const rows = command.kind === "sheet.setAxisRangeVisibility" ? command.hidden ? [] : command.ranges :
            [...new Map(command.writes.map(write => [write.index, write.hidden])).entries()]
              .flatMap(([index, hidden]) => hidden ? [] : [{start: index, end: index}]);
          const snapshots = clearSnapshotRows({sheets: candidateDocument.sheets, tables: candidateDocument.tables}, sheet.id, rows, budget);
          if (snapshots.sheets !== candidateDocument.sheets || snapshots.tables !== candidateDocument.tables)
            candidateDocument = ownData({...candidateDocument, ...snapshots});
        }
        if (equalData(candidateDocument, document)) return {status: "unchanged"};
        let addsHiddenEntry = false;
        for (const key of Object.keys(next)) {
          budget.charge("maxExpressionSteps", 1);
          if (next[Number(key)] && !current[Number(key)]) {addsHiddenEntry = true; break;}
        }
        if (addsHiddenEntry) {
          // Check this axis independently: filters and collapsed outlines count
          // as hidden, while an atomic unhide/hide swap may retain visibility.
          const visibility = command.axis === "row"
            ? {hiddenRows: next, filteredRows: readSheetFilteredRows(candidateDocument, sheet.id), rowGroups: sheet.rowGroups}
            : {hiddenColumns: next, columnGroups: sheet.columnGroups};
          const end = command.axis === "row" ? {row: count - 1, col: 0} : {row: 0, col: count - 1};
          if (!readVisibleRanges(visibility, [{start: {row: 0, col: 0}, end}], budget).length)
            return {status: "rejected", code: "lastVisibleAxisEntry", message: "Manual hiding must retain a visible row or column."};
        }
        const candidate = ownData({...base.state, document: candidateDocument});
        return {status: "prepared", state: candidate};
      } catch (error) {
        if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
        if (error instanceof TypeError) return {status: "rejected", code: "invalidAxisVisibility", message: error.message};
        throw error;
      }
    }
    case "filter.set": case "filter.remove": case "filter.reapply": {
      const target = command.target;
      let resolved: ReturnType<typeof resolveFilterReapplyTarget>;
      if (command.kind === "filter.reapply") {
        resolved = resolveFilterReapplyTarget(document, target);
        if (!resolved || Object.keys(command).some(key => key !== "kind" && key !== "target"))
          return {status: "rejected", code: "invalidFilterTarget", message: "Expected an existing worksheet filter region."};
        if (resolved.table && !resolved.table.filter)
          return {status: "rejected", code: "noActiveFilterCriteria", message: "The filter region has no active criteria."};
      } else {
        if (!target || (target.kind !== "range" && target.kind !== "table") || typeof target.sheetId !== "string" || !Object.hasOwn(document.sheets, target.sheetId))
          return {status: "rejected", code: "invalidFilterTarget", message: "Expected an existing worksheet filter target."};
        const sheet = document.sheets[target.sheetId];
        const filterId = target.kind === "range" && target.filterId !== undefined ? target.filterId : "default";
        if (typeof filterId !== "string" || !filterId.length) return {status: "rejected", code: "invalidFilterTarget", message: "Expected a nonempty filter ID."};
        const current = sheet.filters && Object.hasOwn(sheet.filters, filterId) ? sheet.filters[filterId] : undefined;
        const table = target.kind === "table" && typeof target.tableId === "string" && Object.hasOwn(document.tables, target.tableId) ? document.tables[target.tableId] : undefined;
        if (target.kind === "table" && (!table || table.sheetId !== target.sheetId)) return {status: "rejected", code: "invalidFilterTarget", message: "The table does not belong to the target worksheet."};
        resolved = {sheet, filterId, current, table};
      }
      const {sheet, filterId, current, table} = resolved;
      if (command.kind === "filter.remove") {
        const protectedFilter = checkFilterProtection(sheet.protection, "remove", table ? tableHasAutoFilter(table) : !!current);
        if (protectedFilter) return protectedFilter;
        if (table) {
          if (!table.filter) return {status: "unchanged"};
          const {filter: _removed, ...next} = table;
          const cleared = clearManualRowsInBody(sheet, filterBody(table), budget);
          return {status: "prepared", state: ownData({...base.state, document: {...document, sheets: {...document.sheets, [sheet.id]: cleared}, tables: {...document.tables, [table.id]: next}}})};
        }
        if (!current) return {status: "unchanged"};
        const remaining = {...sheet.filters}; delete remaining[filterId];
        const cleared = clearManualRowsInBody(sheet, filterBody(current), budget);
        const {filters: _removed, ...withoutFilters} = cleared;
        const next = Object.keys(remaining).length ? {...cleared, filters: remaining} : withoutFilters;
        return {status: "prepared", state: ownData({...base.state, document: {...document, sheets: {...document.sheets, [sheet.id]: next}}})};
      }
      if (command.kind === "filter.set" && table && (command.range !== undefined || command.hasHeaders !== undefined || command.hasTotals !== undefined)) return {status: "rejected", code: "invalidFilterRange", message: "A table filter uses its table geometry."};
      if (command.kind !== "filter.reapply" && table && !isSpreadsheetTableHeaderRowVisible(table)) return {status: "rejected", code: "invalidFilterTarget", message: "Show table headers before applying a filter."};
      try {
        const filter = command.kind === "filter.reapply" ? (table ? table.filter! : current!) :
          prepareFilterDefinition(table?.range ?? command.range ?? current?.range, {rows: sheet.gridRows, cols: sheet.gridCols}, command.criteria, budget);
        const hasHeaders = table ? table.hasHeaders : command.kind === "filter.reapply" || command.hasHeaders === undefined ? current?.hasHeaders ?? true : command.hasHeaders;
        const hasTotals = table ? !!table.showTotals : command.kind === "filter.reapply" || command.hasTotals === undefined ? current?.hasTotals ?? false : command.hasTotals;
        if (typeof hasHeaders !== "boolean" || typeof hasTotals !== "boolean") throw new TypeError("Filter header and totals flags must be boolean.");
        const range = table?.range ?? (filter as AuthoredRangeFilter).range;
        if (Number(hasHeaders) + Number(hasTotals) > range.end.row - range.start.row + 1) throw new TypeError("Filter headers and totals overlap.");
        const definition = command.kind === "filter.reapply" ? (table ? table.filter! : current!) : table ? {...table.filter, criteria: filter.criteria, hiddenRows: table.filter?.hiddenRows ?? {}} :
          {...filter, range, hasHeaders, hasTotals, hiddenRows: {},
            ...(current?.sort && equalData(current.range, range) && hasHeaders === current.hasHeaders && hasTotals === current.hasTotals ? {sort: current.sort} : {})};
        const protectedFilter = checkFilterProtection(sheet.protection, "criteria", table ? tableHasAutoFilter(table) : !!current, table || !current ? undefined : {
          current: {range: current.range, hasHeaders: current.hasHeaders, hasTotals: current.hasTotals},
          next: {range, hasHeaders, hasTotals},
        });
        if (protectedFilter) return protectedFilter;
        const region = table ? {table: {...table, filter: definition}} : {range: definition as AuthoredRangeFilter};
        const previous = table ? {table} : current ? {range: current} : undefined;
        const previousFilter = table ? table.filter : current;
        const incremental = command.kind === "filter.set" && classifyCriteriaChange(previous, region) === "incremental"
          ? {hiddenRows: previousFilter!.hiddenRows, criteria: Object.fromEntries(Object.entries(definition.criteria).filter(([col]) => !Object.hasOwn(previousFilter!.criteria, col)))} : undefined;
        let cleared = !incremental && !table && current ? clearManualRowsInBody(sheet, filterBody(current), budget) : sheet;
        if (!incremental) cleared = clearManualRowsInBody(cleared, filterBody(table ?? (definition as AuthoredRangeFilter)), budget);
        const state = cleared === sheet ? base.state : ownData({...base.state, document: {...document, sheets: {...document.sheets, [sheet.id]: cleared}}});
        const snapshot = yield* prepareFilterSnapshot(state, sheet.id, region, registry, limits, budget, {incremental, requireActive: command.kind === "filter.reapply"});
        if (snapshot.status !== "prepared") return snapshot;
        const next = {...definition, hiddenRows: snapshot.hiddenRows};
        if (equalData(next, previousFilter)) return snapshot.state === base.state ? {status: "unchanged"} : {status: "prepared", state: snapshot.state};
        const calculatedDocument = snapshot.state.document, calculatedSheet = calculatedDocument.sheets[sheet.id];
        return {status: "prepared", state: ownData({...snapshot.state, document: table ? {...calculatedDocument,
          tables: {...calculatedDocument.tables, [table.id]: {...calculatedDocument.tables[table.id], filter: next}}} : {...calculatedDocument,
          sheets: {...calculatedDocument.sheets, [sheet.id]: {...calculatedSheet, filters: {...calculatedSheet.filters, [filterId]: next as AuthoredRangeFilter}}}}})};
      } catch (error) {
        if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
        if (error instanceof TypeError) return {status: "rejected", code: "invalidFilter", message: error.message};
        throw error;
      }
    }
    case "table.convertToRange": {
      try {
        const converted = prepareTableConversion(base.state, command.tableId, command.hiddenHeaderPolicy, limits, budget);
        return (yield* planCalculatedState(converted.state, converted.changes, registry, limits, budget));
      } catch (error) {
        if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
        if (error instanceof TypeError) return {status: "rejected", code: "invalidTableConversion", message: error.message};
        if (error instanceof RangeError) return {status: "rejected", code: "borderOrderLimit", message: error.message};
        throw error;
      }
    }
    case "table.delete": {
      try {
        const removed = prepareTableRemoval({ids: command.tableIds, tables: document.tables, sources: Object.values(document.pivotSources),
          referencedSourceIds: [...Object.values(document.pivotTables).map(pivot => pivot.sourceId),
            ...Object.values(document.sheetObjects).flatMap(object => object.kind === "slicer" ? [object.slicer.sourceId] : [])]}, budget);
        if (removed.status === "rejected") return removed;
        if (!removed.tableIds.length) return {status: "unchanged"};
        const ids = new Set(removed.tableIds), sourceIds = new Set(removed.sourceIds);
        const removedTables = removed.tableIds.map(id => document.tables[id]);
        const tables = Object.fromEntries(Object.entries(document.tables).filter(([id]) => !ids.has(id)));
        const rewritten = prepareFormulaRewrite({sheets: document.sheets, names: document.namedRanges, tables,
          programs: base.state.calculation.programs, budget,
          bindingTransform: {kind: "invalidateTableColumns", tables: removedTables.map(table => ({sheetId: table.sheetId,
            tableName: table.name, range: table.range, columnNames: [], entireTable: true}))},
          rewrite: (formula, owner) => {
            for (const table of removedTables) formula = invalidateTableColumnRefsInFormula(formula, {tableName: table.name, columnNames: [], invalidateEntireTable: true,
              includeImplicit: owner.tableId === table.id || (owner.sheetId === table.sheetId && owner.cell !== undefined && isCoordInBounds(normalizeBounds(table.range), owner.cell))});
            return formula;
          }});
        const objects = prepareSheetObjectRemoval({objects: document.sheetObjects, removedTables: removed.tableIds, removedPivots: []});
        const sheets = {...rewritten.sheets};
        for (const table of removedTables) if (table.filter) sheets[table.sheetId] = clearManualRowsInBody(sheets[table.sheetId], filterBody(table), budget);
        return (yield* planCalculatedState(ownData({...base.state, document: {...document, sheets, tables: rewritten.tables,
          namedRanges: rewritten.names, sheetObjects: objects.objects,
          pivotSources: Object.fromEntries(Object.entries(document.pivotSources).filter(([id]) => !sourceIds.has(id)))}}), rewritten.changes, registry, limits, budget));
      } catch (error) {
        if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
        throw error;
      }
    }
    case "table.rename": {
      if (typeof command.tableId !== "string" || !Object.hasOwn(document.tables, command.tableId))
        return {status: "rejected", code: "missingTable", message: "The table does not exist."};
      const table = document.tables[command.tableId];
      const named = prepareTableName(command.name, [...Object.values(document.namedRanges).map(range => range.name),
        ...Object.values(document.tables).filter(other => other.id !== table.id).map(other => other.name)]);
      if (named.status === "rejected") return named;
      if (named.name === table.name) return {status: "unchanged"};
      try {
        const rewritten = prepareFormulaRewrite({sheets: document.sheets, programs: base.state.calculation.programs,
          names: document.namedRanges, tables: document.tables, budget,
          bindingTransform: {kind: "renameTable", oldName: table.name, newName: named.name},
          rewrite: formula => renameTableRefsInFormula(formula, table.name, named.name)});
        return (yield* planCalculatedState(ownData({...base.state, document: {...document, sheets: rewritten.sheets,
          namedRanges: rewritten.names, tables: {...rewritten.tables, [table.id]: {...rewritten.tables[table.id], name: named.name}}}}),
          rewritten.changes, registry, limits, budget));
      } catch (error) {
        if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
        throw error;
      }
    }
    case "table.create": {
      if (typeof command.sheetId !== "string" || !Object.hasOwn(document.sheets, command.sheetId))
        return {status: "rejected", code: "missingSheet", message: "The worksheet does not exist."};
      const next = base.state.identities.nextTable;
      if (!Number.isSafeInteger(next + 1)) return {status: "rejected", code: "identityLimit", message: "Table identity space exhausted."};
      const id = `table-${next}`;
      if (Object.hasOwn(document.tables, id)) throw new Error("Table allocator invariant violated.");
      try {
        const prepared = prepareTableCreation({id, sheet: document.sheets[command.sheetId], tables: Object.values(document.tables),
          definedNames: Object.values(document.namedRanges).map(range => range.name), generated: base.state.calculation.generated[command.sheetId],
          calculated: base.state.calculation.cells[command.sheetId] ?? null}, command, budget);
        if (prepared.status === "rejected") return prepared;
        const sheet = document.sheets[command.sheetId];
        const editor = new CellEditor<AuthoredCell>(sheet.cells, new PackedCellCodec<AuthoredCell>());
        writeTableHeaderCells(editor, prepared.table, budget, sheet);
        const headers = editor.finish();
        return (yield* planCalculatedState(ownData({...base.state, identities: {...base.state.identities, nextTable: next + 1},
          document: {...document, sheets: {...document.sheets, [sheet.id]: {...sheet, cells: headers.cells}},
            tables: {...document.tables, [id]: prepared.table}}}), {[sheet.id]: headers.changes}, registry, limits, budget, true));
      } catch (error) {
        if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
        throw error;
      }
    }
    case "pivot.rename": {
      if (typeof command.pivotId !== "string" || !Object.hasOwn(document.pivotTables, command.pivotId))
        return {status: "rejected", code: "missingPivot", message: "The PivotTable does not exist."};
      const pivot = document.pivotTables[command.pivotId];
      const named = preparePivotName(command.name, pivot.sheetId, Object.values(document.pivotTables).filter(other => other.id !== pivot.id));
      if (named.status === "rejected") return named;
      if (named.name === pivot.name) return {status: "unchanged"};
      return {status: "prepared", state: {...base.state, document: {...document,
        pivotTables: {...document.pivotTables, [pivot.id]: {...pivot, name: named.name}}}}};
    }
    case "pivot.deleteSources": {
      if (!Array.isArray(command.sourceIds) || command.sourceIds.some(id => typeof id !== "string" || !id.length))
        return {status: "rejected", code: "invalidPivotSourceDeletion", message: "Expected a list of Pivot source IDs."};
      const ids = new Set(command.sourceIds);
      if (!ids.size) return {status: "unchanged"};
      for (const id of ids) if (!Object.hasOwn(document.pivotSources, id))
        return {status: "rejected", code: "missingPivotSource", message: "The Pivot source does not exist."};
      if (Object.values(document.pivotTables).some(pivot => ids.has(pivot.sourceId))
        || Object.values(document.sheetObjects).some(object => object.kind === "slicer" && ids.has(object.slicer.sourceId)))
        return {status: "rejected", code: "pivotSourceInUse", message: "The source is still referenced by a PivotTable or slicer."};
      const pivotSources = Object.fromEntries(Object.entries(document.pivotSources).filter(([id]) => !ids.has(id)));
      return {status: "prepared", state: {...base.state, document: {...document, pivotSources}}};
    }
    case "pivot.setSources":
      return yield* planPivotSourceEdit(commandBase, base.state, command, registry, limits, budget);
    case "pivot.setPlacements":
      return (yield* planPivotMovement(base.state, command, registry, limits, budget));
    case "pivot.delete":
      return yield* planPivotDeletion(commandBase, base.state, command.pivotIds, registry, limits, budget);
    case "pivot.setDefinitions":
      return yield* planPivotDefinitionEdit(commandBase, base.state, command, registry, limits, budget);
    case "pivot.showDetails": {
      const sourceSheet = typeof command.sheetId === "string" && Object.hasOwn(document.sheets, command.sheetId) ? document.sheets[command.sheetId] : undefined;
      if (!sourceSheet || !command.cell || ![command.cell.row, command.cell.col].every(value => Number.isSafeInteger(value) && value >= 0)
        || command.cell.row >= sourceSheet.gridRows || command.cell.col >= sourceSheet.gridCols)
        return {status: "rejected", code: "invalidPivotDetails", message: "Choose a PivotTable value cell."};
      const details = readPivotDetails(base.state, command.sheetId, command.cell, budget, readEnvironmentNumeric(registry), false);
      if (!details.ok) return {status: "rejected", code: details.error.code, message: details.error.message};
      const sheetId = `sheet-${base.state.identities.nextSheet}`;
      const created = yield* planCommand(base, {kind: "sheet.create", name: command.sheetName}, registry, limits, budget, commandBase, copyOrigins);
      if (created.status !== "prepared") return created;
      const cells = preparePivotDetailsCells(details, budget);
      return yield* planAuthoredCellChanges(ownData(created.state), sheetId, cells, registry, limits, budget);
    }
    case "pivot.createOnNewSheet": {
      // Compose both owners privately. A failed source/report leaves no sheet,
      // consumed identities, intermediate publication or separate history step.
      const sheetId = `sheet-${base.state.identities.nextSheet}`;
      const created = yield* planCommand(base, {kind: "sheet.create", name: command.sheetName}, registry, limits, budget, commandBase, copyOrigins);
      if (created.status !== "prepared") return created;
      return yield* planCommand({...base, state: ownData(created.state)}, {kind: "pivot.create", name: command.name,
        sheetId, anchor: {row: 0, col: 0}, source: command.source, definition: command.definition}, registry, limits, budget, commandBase, copyOrigins);
    }
    case "pivot.duplicate":
      return (yield* planPivotDuplicate(base.state, command, registry, limits, budget));
    case "pivot.create":
      return yield* planPivotCreation(commandBase, base.state, command, registry, limits, budget);
    case "pivot.refresh": {
      if (!Array.isArray(command.pivotIds) || command.pivotIds.some(id => typeof id !== "string" || id.length === 0)) {
        return {status: "rejected", code: "invalidPivotRefresh", message: "Expected a list of PivotTable IDs."};
      }
      if (!command.pivotIds.length) return {status: "unchanged"};
      return yield* planSettledPivotRefresh(commandBase, base.state, command.pivotIds, registry, limits, budget);
    }
    case "workbook.recalculate": {
      if (command.mode !== "all" && command.mode !== "volatile") return { status: "rejected", code: "invalidRecalculation", message: "Invalid recalculation mode." };
      return (yield* planCalculatedState(base.state, {}, registry, limits, budget, command.mode === "volatile"));
    }
    case "workbook.setColorTheme": {
      let colorTheme, expected;
      try {
        colorTheme = normalizeColorTheme(command.colorTheme);
        expected = normalizeColorTheme(command.expectedColorTheme);
      } catch (error) {
        if (error instanceof TypeError) return {status: "rejected", code: "invalidColorTheme", message: error.message};
        throw error;
      }
      if (!equalData(document.colorTheme ?? OFFICE_COLOR_THEME, expected))
        return {status: "rejected", code: "staleColorTheme", message: "The workbook palette changed. Close and reopen workbook color themes."};
      for (const sheet of Object.values(document.sheets)) {
        budget.charge("maxCellReads", 1);
        if (sheet.protection && !sheet.protection.permissions.formatCells)
          return {status: "rejected", code: "worksheetProtected", message: "Worksheet protection does not permit changing workbook colors."};
      }
      if (equalData(document.colorTheme ?? OFFICE_COLOR_THEME, colorTheme)) return {status: "unchanged"};
      return {status: "prepared", state: {...base.state, document: {...document, colorTheme}}};
    }
    case "workbook.setSettings": {
      let settings: ReturnType<typeof prepareSettings>;
      try { settings = prepareSettings(document.settings, command.settings); }
      catch (error) {
        if (error instanceof TypeError || error instanceof RangeError) return { status: "rejected", code: "invalidSettings", message: error.message };
        throw error;
      }
      if (settings === document.settings) return { status: "unchanged" };
      if (settings.workbookName && Object.values(document.sheets).some(sheet => sheet.name.trim().toUpperCase() === settings.workbookName!.toUpperCase())) {
        return { status: "rejected", code: "qualifierConflict", message: "Workbook name conflicts with a worksheet name." };
      }
      const previousName = document.settings.workbookName;
      if (previousName && settings.workbookName && previousName !== settings.workbookName) {
        const nextName = settings.workbookName;
        const nameKeys = Object.values(document.namedRanges).filter(name => name.scope?.kind !== "worksheet").map(name => {
          budget.charge("maxExpressionSteps", name.name.length);
          return name.name.toUpperCase();
        });
        budget.charge("maxMaterializedCells", nameKeys.length);
        const names = new Set(nameKeys);
        const rewritten = prepareFormulaRewrite({ sheets: document.sheets, names: document.namedRanges, tables: document.tables,
          programs: base.state.calculation.programs, budget, bindingTransform: {kind: "renameWorkbook", oldName: previousName, newName: nextName, nameKeys},
          rewrite: formula => renameNamedRangeQualifierRefsInFormula(formula, previousName, nextName, { decimalSeparator: ".", functionRegistry: registry, shouldRename: reference => names.has(reference.name.toUpperCase()) }),
        });
        return (yield* planCalculatedState({ ...base.state, document: { ...document, settings,
          sheets: rewritten.sheets, namedRanges: rewritten.names, tables: rewritten.tables } }, rewritten.changes, registry, limits, budget));
      }
      return (yield* planCalculatedState({ ...base.state, document: { ...document, settings } }, {}, registry, limits, budget));
    }
    case "name.setPivotResult": {
      if (typeof command.pivotId !== "string" || !Object.hasOwn(document.pivotTables, command.pivotId))
        return {status: "rejected", code: "invalidName", message: "The PivotTable does not exist."};
      const pivot = document.pivotTables[command.pivotId], layout = base.state.calculation.pivots[command.pivotId]?.layout;
      if (!layout?.width || !layout.height) return {status: "rejected", code: "invalidName", message: "The PivotTable has no result rectangle."};
      const result = prepareName(document.namedRanges, document.sheets, Object.values(document.tables).map(table => table.name),
        {kind: "name.setRange", name: command.name, sheetId: pivot.sheetId, start: pivot.anchor,
          end: {row: pivot.anchor.row + layout.height - 1, col: pivot.anchor.col + layout.width - 1},
          scope: command.scope, comment: command.comment}, registry);
      if (result.status === "rejected") return result;
      const key = getNamedRangeStorageKey(command.name, command.scope);
      const name = ownData({...result.names[key], source: {kind: "pivotTableResult" as const, pivotTableId: pivot.id}});
      if (Object.hasOwn(document.namedRanges, key) && equalData(document.namedRanges[key], name)) return {status: "unchanged"};
      return (yield* planCalculatedState({...base.state, document: {...document, namedRanges: {...result.names, [key]: name}}}, {}, registry, limits, budget));
    }
    case "name.rename":
      return (yield* planNameRename(base.state, command, registry, limits, budget));
    case "name.setComment":
    case "name.setFormula":
    case "name.setRange":
    case "name.remove": {
      const result = prepareName(document.namedRanges, document.sheets, Object.values(document.tables).map(table => table.name), command, registry);
      if (result.status === "rejected") return result;
      if (result.names === document.namedRanges) return { status: "unchanged" };
      return (yield* planCalculatedState({ ...base.state, document: { ...document, namedRanges: result.names } }, {}, registry, limits, budget));
    }
    case "workbook.batch": {
      if (!Array.isArray(command.commands) || command.commands.some(child => child && Object.is(child.kind, "workbook.batch"))) {
        return { status: "rejected", code: "invalidBatch", message: "Expected a flat list of workbook commands." };
      }
      if (command.commands.some(child => child?.kind === "sheet.setZoom"))
        return {status: "rejected", code: "invalidBatch", message: "History-transparent commands cannot be batched."};
      let state = base.state;
      let changed = false;
      const duplicateRemovals: NonNullable<WorkbookCommandFeedback["duplicateRemovals"]>[number][] = [];
      const validationSteps: Immutable<ValidationStep>[] = [];
      const retainedPivots: Record<string, Immutable<CalculatedPivot>> = Object.create(null);
      for (const child of command.commands) {
        const result = yield* planCommand({ ...base, state }, child, registry, limits, budget, commandBase, copyOrigins);
        if (result.status === "rejected") return result;
        if (result.validationSteps) for (const step of result.validationSteps) {budget.charge("maxMaterializedCells", 1); validationSteps.push(step);}
        if (result.retainedPivots) for (const [id, pivot] of Object.entries(result.retainedPivots)) {
          budget.charge("maxMaterializedCells", 1); retainedPivots[id] = pivot;
        }
        if (result.duplicateRemovals) duplicateRemovals.push(...result.duplicateRemovals);
        if (result.status === "prepared") { state = ownData(result.state); changed = true; }
      }
      const receipts = duplicateRemovals.length ? ownData(duplicateRemovals) : undefined;
      return changed ? { status: "prepared", state, validationSteps: ownData(validationSteps), retainedPivots: ownData(retainedPivots), duplicateRemovals: receipts } : { status: "unchanged", validationSteps: ownData(validationSteps), duplicateRemovals: receipts };
    }
    case "sheet.setDimensions": {
      if (typeof command.sheetId !== "string" || !Object.hasOwn(document.sheets, command.sheetId))
        return {status: "rejected", code: "missingSheet", message: "The worksheet does not exist."};
      const sheet = document.sheets[command.sheetId], key = command.axis === "row" ? "rowHeights" : "columnWidths";
      try {
        const dimensions = prepareSheetDimensions(sheet[key], command.axis === "row" ? sheet.gridRows : sheet.gridCols, command.axis, command.writes, budget);
        let state = dimensions === sheet[key] ? base.state
          : ownData({...base.state, document: {...document, sheets: {...document.sheets, [sheet.id]: {...sheet, [key]: dimensions}}}});
        if (command.axis === "row") {
          const manualRows = new Set(command.writes.map(write => write.index));
          state = mapAutomaticRows(state, budget, row => row.sheetId === sheet.id && manualRows.has(row.row) ? null : row);
        }
        return state === base.state ? {status: "unchanged"} : {status: "prepared", state};
      } catch (error) {
        if (error instanceof TypeError) return {status: "rejected", code: "invalidSheetDimensions", message: error.message};
        if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
        throw error;
      }
    }
    case "sheet.delete":
      return yield* planSheetDeletion(commandBase, base.state, command.sheetId, registry, limits, budget);
    case "sheet.rename": {
      if (typeof command.name === "string" && document.settings.workbookName?.toUpperCase() === command.name.trim().toUpperCase()) {
        return { status: "rejected", code: "qualifierConflict", message: "Worksheet name conflicts with the workbook name." };
      }
      const sheet = typeof command.sheetId === "string" && Object.hasOwn(document.sheets, command.sheetId) ? document.sheets[command.sheetId] : undefined;
      if (!sheet) return { status: "rejected", code: "missingSheet", message: "The worksheet does not exist." };
      const validation = prepareSheetCreation({ id: sheet.id, name: command.name, grid: document.defaultGrid,
        existingNames: Object.values(document.sheets).filter(other => other.id !== sheet.id).map(other => other.name) });
      if (validation.status === "rejected") return validation;
      if (command.name === sheet.name) return { status: "unchanged" };
      const prepared = prepareSheetReferenceRename({ oldName: sheet.name, newName: command.name, renamedSheetId: sheet.id, budget,
        sheets: document.sheets, programs: base.state.calculation.programs, names: document.namedRanges, tables: document.tables });
      const sheets = { ...prepared.sheets, [sheet.id]: { ...prepared.sheets[sheet.id], name: command.name } };
      return (yield* planCalculatedState({ ...base.state,
        document: { ...document, sheets, namedRanges: prepared.names, tables: prepared.tables },
      }, prepared.changes, registry, limits, budget));
    }

    case "sheet.moveBefore": {
      const result = prepareSheetMove(document.sheetOrder, command.sheetId, command.beforeSheetId, budget);
      if (result.status === "rejected") return result;
      return result.order === document.sheetOrder ? {status: "unchanged"}
        : {status: "prepared", state: {...base.state, document: {...document, sheetOrder: result.order}}};
    }
    case "sheet.duplicate": {
      if (typeof command.sheetId !== "string" || !Object.hasOwn(document.sheets, command.sheetId))
        return {status: "rejected", code: "missingSheet", message: "The worksheet does not exist."};
      if (command.beforeSheetId !== null && (typeof command.beforeSheetId !== "string" || !Object.hasOwn(document.sheets, command.beforeSheetId)))
        return {status: "rejected", code: "missingSheet", message: "The destination worksheet does not exist."};
      try { return yield* planSheetCopy(base.state, command.sheetId, command.beforeSheetId, registry, limits, budget); }
      catch (error) {
        if (error instanceof TypeError) return {status: "rejected", code: "invalidSheetCopy", message: error.message};
        if (error instanceof RangeError) return {status: "rejected", code: "identityLimit", message: error.message};
        throw error;
      }
    }
    case "sheet.reorder": {
      const result = prepareSheetOrder(document.sheetOrder, command.sheetIds);
      if (result.status === "rejected") return result;
      return result.order === document.sheetOrder ? { status: "unchanged" }
        : { status: "prepared", state: { ...base.state, document: { ...document, sheetOrder: result.order } } };
    }
    case "sheet.createFromRows": {
      const imported = yield* planImportedRows(command.rows, command.options, budget);
      if (imported.status === "rejected") return imported;
      // The allocator and all three operations stay inside one private plan.
      // Rejection, cancellation, and undo therefore include grid growth too.
      const sheetId = `sheet-${base.state.identities.nextSheet}`;
      return yield* planCommand(base, {kind: "workbook.batch", commands: [
        {kind: "workbook.ensureGrid", rows: Math.max(1, command.rows.length), cols: imported.cols},
        {kind: "sheet.create", name: command.name},
        {kind: "cells.write", sheetId, writes: imported.writes},
      ]}, registry, limits, budget, commandBase, copyOrigins);
    }
    case "sheet.create": {
      if (Object.keys(document.sheets).length >= MAX_SHEET_COUNT) return {status: "rejected", code: "identityLimit", message: "Worksheet catalog capacity exhausted."};
      if (typeof command.name === "string" && document.settings.workbookName?.toUpperCase() === command.name.trim().toUpperCase()) {
        return { status: "rejected", code: "qualifierConflict", message: "Worksheet name conflicts with the workbook name." };
      }
      const index = command.index ?? document.sheetOrder.length;
      if (!Number.isSafeInteger(index) || index < 0 || index > document.sheetOrder.length) {
        return { status: "rejected", code: "invalidSheetIndex", message: "Invalid worksheet insertion index." };
      }
      const next = base.state.identities.nextSheet;
      if (!Number.isSafeInteger(next + 1)) return { status: "rejected", code: "identityLimit", message: "Worksheet identity space exhausted." };
      const id = `sheet-${next}`;
      if (Object.hasOwn(document.sheets, id)) throw new Error("Worksheet allocator invariant violated.");
      const result = prepareSheetCreation({ id, name: command.name,
        existingNames: Object.values(document.sheets).map(sheet => sheet.name), grid: document.defaultGrid });
      if (result.status === "rejected") return result;
      const sheets = { ...document.sheets, [id]: result.sheet };
      const namedRanges = prepareNameSheetCreation(document.namedRanges, document.sheets, result.sheet, budget);
      const sheetOrder = [...document.sheetOrder];
      sheetOrder.splice(index, 0, id);
      return (yield* planCalculatedState({ ...base.state,
        document: { ...document, sheets, sheetOrder, namedRanges },
        identities: { ...base.state.identities, nextSheet: next + 1 },
        calculation: { ...base.state.calculation,
          programs: { ...base.state.calculation.programs, [id]: null } },
      }, {}, registry, limits, budget));
    }

    case "cells.borderPreset": {
      if (typeof command.sheetId !== "string" || !Object.hasOwn(document.sheets, command.sheetId))
        return {status: "rejected", code: "missingSheet", message: "The worksheet does not exist."};
      try {
        const sheet = document.sheets[command.sheetId];
        const writes = prepareBorderPreset(command.ranges, command.preset, command.style,
          {rows: sheet.gridRows, cols: sheet.gridCols}, sheet.merges, budget);
        return yield* planCommand(base, {kind: "cells.borders", sheetId: sheet.id, writes}, registry, limits, budget, commandBase, copyOrigins);
      } catch (error) {
        if (error instanceof TypeError) return {status: "rejected", code: "invalidCellBorder", message: error.message};
        throw error;
      }
    }
    case "cells.borders": {
      if (typeof command.sheetId !== "string" || !Object.hasOwn(document.sheets, command.sheetId))
        return {status: "rejected", code: "missingSheet", message: "The worksheet does not exist."};
      if (!Array.isArray(command.writes)) return {status: "rejected", code: "invalidCellBorder", message: "Expected cell border writes."};
      for (const write of command.writes) if (write && (base.state.calculation.generated[command.sheetId]?.regions ?? []).some(region => isCoordInBounds(normalizeBounds(region.range), write)))
        return {status: "rejected", code: "pivotResultCell", message: "Use Pivot formatting to change generated result cells."};
      const sheet = document.sheets[command.sheetId];
      try {
        const prepared = prepareCellBorders(sheet.borderEdges, command.writes, base.state.identities.nextBorderOrder, budget);
        if (prepared.edges === sheet.borderEdges) return {status: "unchanged"};
        const sheets = {...document.sheets, [sheet.id]: {...sheet, borderEdges: prepared.edges,
          gridRows: Math.max(sheet.gridRows, prepared.requiredRows), gridCols: Math.max(sheet.gridCols, prepared.requiredCols)}};
        const namedRanges = prepareNameGridGrowth(document.namedRanges, document.sheets, sheets, budget);
        return {status: "prepared", state: {...base.state, identities: {...base.state.identities, nextBorderOrder: prepared.nextOrder},
          document: {...document, sheets, namedRanges}}};
      } catch (error) {
        if (error instanceof TypeError) return {status: "rejected", code: "invalidCellBorder", message: error.message};
        if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
        if (error instanceof RangeError) return {status: "rejected", code: "borderOrderLimit", message: error.message};
        throw error;
      }
    }
    case "cells.formatRanges": {
      if (typeof command.sheetId !== "string" || !Object.hasOwn(document.sheets, command.sheetId))
        return {status: "rejected", code: "missingSheet", message: "The worksheet does not exist."};
      try {
        const sheet = document.sheets[command.sheetId];
        const resolved = resolveWholeAxisRanges(command.ranges, {rows: sheet.gridRows, cols: sheet.gridCols}, budget);
        const hasAxes = resolved.wholeSheet || resolved.wholeRows.length || resolved.wholeColumns.length;
        if (sheet.protection && (hasAxes || resolved.partialRanges.length)
          && (!sheet.protection.permissions.formatCells || command.format?.locked !== undefined || command.format?.hiddenFormula !== undefined))
          return {status: "rejected", code: "worksheetProtected", message: "Worksheet protection does not permit this edit."};
        const regions = base.state.calculation.generated[sheet.id]?.regions ?? [];
        if (touchesFormatPivot(resolved, regions, budget))
          return {status: "rejected", code: "pivotResultCell", message: "Use Pivot formatting to change generated result cells."};
        const axes = prepareFormatAxisFormats(sheet, resolved, command.format, budget);
        if (touchesFormatPivot(resolved, regions, budget, axes.candidates))
          return {status: "rejected", code: "pivotResultCell", message: "Use Pivot formatting to change generated result cells."};
        const writes = axes.candidates.map(target => ({...target, format: command.format}));
        const formatted = prepareCellFormatting(sheet, writes, budget, axes);
        return prepareFormattedSheet(base.state, sheet, formatted, budget, axes);
      } catch (error) {
        if (error instanceof TypeError) return {status: "rejected", code: "invalidCellFormat", message: error.message};
        throw error;
      }
    }
    case "cells.format": {
      if (typeof command.sheetId !== "string" || !Object.hasOwn(document.sheets, command.sheetId))
        return {status: "rejected", code: "missingSheet", message: "The worksheet does not exist."};
      if (!Array.isArray(command.writes) || command.writes.some(write => !write || !isCellCoordinate(write.row, write.col)))
        return {status: "rejected", code: "invalidCellFormat", message: "Formatting requires valid cell coordinates."};
      for (const write of command.writes) if ((base.state.calculation.generated[command.sheetId]?.regions ?? []).some(region => isCoordInBounds(normalizeBounds(region.range), write)))
        return {status: "rejected", code: "pivotResultCell", message: "Use Pivot formatting to change generated result cells."};
      const sheet = document.sheets[command.sheetId];
      try {
        const formatted = prepareCellFormatting(sheet, command.writes, budget);
        return prepareFormattedSheet(base.state, sheet, formatted, budget);
      } catch (error) {
        if (error instanceof TypeError) return {status: "rejected", code: "invalidCellFormat", message: error.message};
        if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
        throw error;
      }
    }
    case "cells.clearFormatting": case "cells.clearAll": {
      if (typeof command.sheetId !== "string" || !Object.hasOwn(document.sheets, command.sheetId))
        return {status: "rejected", code: "missingSheet", message: "The worksheet does not exist."};
      try {
        const sheet = document.sheets[command.sheetId];
        const ranges = resolveWholeAxisRanges(command.ranges, {rows: sheet.gridRows, cols: sheet.gridCols}, budget);
        const content = command.kind === "cells.clearAll"
          ? yield* planCommand(base, {...command, kind: "cells.clearContent", ranges: ranges.cellRanges}, registry, limits, budget, commandBase, copyOrigins)
          : {status: "unchanged" as const};
        if (content.status === "rejected") return content;
        const metadata = prepareClearRangeMetadata(content.status === "prepared" ? ownData(content.state) : base.state,
          command.sheetId, ranges, command.kind === "cells.clearAll" ? "all" : "formatting", budget, registry);
        if (metadata.status === "rejected") return metadata;
        if (metadata.status === "unchanged") return content;
        const prepared = metadata.cellChanges?.length
          ? (yield* planCalculatedState(ownData(metadata.state), {[command.sheetId]: metadata.cellChanges}, registry, limits, budget, true))
          : metadata;
        return {...prepared, validationSteps: "validationSteps" in content ? content.validationSteps : undefined};
      } catch (error) {
        if (error instanceof SpillClearError) return {status: "rejected", code: "spillChildDestination", message: error.message,
          spill: {sheetId: command.sheetId, coord: error.coord, anchor: error.anchor, range: error.range}};
        if (error instanceof TypeError) return {status: "rejected", code: "invalidRangeClear", message: error.message};
        throw error;
      }
    }
    case "cells.clearContent": {
      if (typeof command.sheetId !== "string" || !Object.hasOwn(document.sheets, command.sheetId))
        return {status: "rejected", code: "missingSheet", message: "The worksheet does not exist."};
      try {
        const sheet = document.sheets[command.sheetId];
        // Merges, protection, spills and tables retain their complete-target
        // policies. Ordinary clears can carry rectangular validation coverage
        // without allocating a write for every selected blank cell.
        if (!sheet.protection && !Object.keys(sheet.merges).length && !base.state.calculation.spillAnchors[sheet.id]
          && !Object.values(document.tables).some(table => table.sheetId === sheet.id)) {
          const bounds = prepareRangeBounds(command.ranges, {rows: sheet.gridRows, cols: sheet.gridCols}, budget);
          for (const range of bounds) for (const region of base.state.calculation.generated[sheet.id]?.regions ?? []) {
            budget.charge("maxCellReads", 1);
            if (doBoundsIntersect(range, normalizeBounds(region.range)))
              return {status: "rejected", code: "pivotResultCell", message: "Edit the PivotTable definition or source to change generated results."};
          }
          const prepared = yield* planSparseClearCells(sheet.cells, bounds, budget, sheet);
          const validationSteps = ownData([{command}]);
          if (!prepared.changed) return {status: "unchanged", validationSteps};
          const operation = yield* planCalculatedState({...base.state, document: {...document,
            sheets: {...document.sheets, [sheet.id]: {...sheet, cells: prepared.cells}}}}, {[sheet.id]: prepared.changes}, registry, limits, budget, true,
            {initialLiteralProjectionSheets: prepared.cells === null ? [sheet.id] : []});
          return {...operation, validationSteps};
        }
        const targets = prepareRangeTargets(command.ranges, {rows: sheet.gridRows, cols: sheet.gridCols}, budget, sheet.merges);
        for (const target of targets) for (const region of base.state.calculation.generated[sheet.id]?.regions ?? []) {
          budget.charge("maxCellReads", 1);
          if (isCoordInBounds(normalizeBounds(region.range), target))
            return {status: "rejected", code: "pivotResultCell", message: "Edit the PivotTable definition or source to change generated results."};
        }
        const writes = ownData(prepareClearContent(targets, base.state.calculation.cells[sheet.id] ?? null, budget));
        const protection = sheet.protection && checkCellCommandProtection(sheet.protection, sheet.cells, {kind: "cells.write", sheetId: sheet.id,
          writes: targets.map(target => {budget.charge("maxMaterializedCells", 1); return {...target, input: ""};})}, budget, sheet);
        if (protection) return protection;
        // Cell preparation and retained validation both capture this list.
        // Seal it once so they can share the same immutable selection.
        const changedWrites = ownData(writes.filter(write => {
          budget.charge("maxCellReads", 1);
          const previous = readStoredCell<AuthoredCell>(sheet.cells, write.row, write.col);
          return previous.present && (previous.value.content.kind === "formula"
            || previous.value.content.input !== "" || previous.value.content.value !== null || previous.value.content.source !== undefined);
        }));
        const writeCommand = {kind: "cells.write" as const, sheetId: sheet.id, writes};
        const operation = yield* planCommand(base, {...writeCommand, writes: changedWrites}, registry, limits, budget, commandBase, copyOrigins);
        if (operation.status === "rejected") return operation;
        // Empty selected cells still participate in validation even when their
        // authored content already needs no change.
        const prepared = {...operation, validationSteps: ownData([{command: writeCommand}])};
        const candidate = prepared.status === "prepared" ? ownData(prepared.state) : base.state;
        const next = candidate.document, cleared = next.sheets[sheet.id];
        const cells = retainClearedCellFormats(sheet.cells, cleared.cells, writes, budget);
        const state = ownData({...candidate, document: {...next, sheets: {...next.sheets, [sheet.id]: {...cleared, cells}}}});
        // Clearing the final followers retires their calculated definition;
        // partial clears remain blank overrides. No growth is inferred here.
        const inferred = yield* planTableCellEdits(state, sheet.id, writes, registry, limits, budget);
        if (inferred.status === "rejected") return inferred;
        if (inferred.status === "prepared") return {...prepared, status: "prepared", state: inferred.state};
        return prepared.status === "prepared" ? {...prepared, state} : prepared;
      } catch (error) {
        if (error instanceof SpillClearError) return {status: "rejected", code: "spillChildDestination", message: error.message,
          spill: {sheetId: command.sheetId, coord: error.coord, anchor: error.anchor, range: error.range}};
        if (error instanceof TypeError) return {status: "rejected", code: "invalidClearContent", message: error.message};
        throw error;
      }
    }
    case "cells.trimWhitespace": {
      if (typeof command.sheetId !== "string" || !Object.hasOwn(document.sheets, command.sheetId))
        return {status: "rejected", code: "missingSheet", message: "The worksheet does not exist."};
      try {
        const sheet = document.sheets[command.sheetId];
        const writes = prepareTrimWhitespace(sheet.cells, command.ranges, {rows: sheet.gridRows, cols: sheet.gridCols}, budget, base.state.calculation.generated[sheet.id]);
        return yield* planCommand(base, {kind: "cells.write", sheetId: sheet.id, writes}, registry, limits, budget, commandBase, copyOrigins);
      } catch (error) {
        if (error instanceof TypeError) return {status: "rejected", code: "invalidTrimWhitespace", message: error.message};
        throw error;
      }
    }
    case "cells.write": {
      if (command.expectedRevision !== undefined) {
        if (!Number.isSafeInteger(command.expectedRevision) || command.expectedRevision < 0)
          return {status: "rejected", code: "invalidRevision", message: "Expected a nonnegative workbook revision."};
        if (command.expectedRevision !== base.revision)
          return {status: "rejected", code: "staleRevision", message: "The workbook changed since this edit began."};
      }
      if (typeof command.sheetId !== "string" || !Object.hasOwn(document.sheets, command.sheetId)) {
        return { status: "rejected", code: "missingSheet", message: "The worksheet does not exist." };
      }
      if (!Array.isArray(command.writes) || command.writes.some(write => !write || typeof write.input !== "string"
        || write.interpretation !== undefined && write.interpretation !== "auto" && write.interpretation !== "text"
        || write.formulaMode !== undefined && write.formulaMode !== "user" && write.formulaMode !== "canonical"
        || !isCellCoordinate(write.row, write.col))) {
        return { status: "rejected", code: "invalidCellWrite", message: "Cell writes require text and valid coordinates." };
      }
      for (const write of command.writes) {
        for (const merge of Object.values(document.sheets[command.sheetId].merges)) {
          budget.charge("maxCellReads", 1);
          if (isCoordInBounds(normalizeBounds(merge), write) && (write.row !== merge.start.row || write.col !== merge.start.col))
            return {status: "rejected", code: "mergedCell", message: "Edit the merge anchor to change merged content."};
        }
        if ((base.state.calculation.generated[command.sheetId]?.regions ?? []).some(region => isCoordInBounds(normalizeBounds(region.range), write))) {
          return {status: "rejected", code: "pivotResultCell", message: "Edit the PivotTable definition or source to change generated results."};
        }
        // A direct input write authors a blocker inside a spill. Recalculation
        // owns retiring the generated footprint and reporting SPILL at its anchor.
        // Range operations retain their separate partial-spill protections.
      }
      const sheet = document.sheets[command.sheetId];
      const writes = preserveFormatOnUnchangedEditorText
        ? command.writes.map(write => ({...write, preserveDisplayFormat: true})) : command.writes;
      if (!Object.values(document.tables).some(table => table.sheetId === sheet.id)) {
        const prepared = yield* planCellInputProjection(sheet.cells, writes, document.settings, registry, sheet);
        if (!prepared.changed) return {status: "unchanged"};
        const sheets = {...document.sheets, [sheet.id]: {...sheet, cells: prepared.cells,
          gridRows: Math.max(sheet.gridRows, prepared.requiredRows), gridCols: Math.max(sheet.gridCols, prepared.requiredCols)}};
        const namedRanges = prepareNameGridGrowth(document.namedRanges, document.sheets, sheets, budget);
        return yield* planCalculatedState({...base.state, document: {...document, sheets, namedRanges}},
          {[sheet.id]: prepared.changes}, registry, limits, budget, true,
          {initialLiteralProjectionSheets: sheet.cells === null ? [sheet.id] : []});
      }
      const prepared = yield* planCellInputs(sheet.cells, writes, document.settings, registry, sheet);
      if (prepared.changes.length === 0) return { status: "unchanged" };
      return yield* planAuthoredCellChanges(base.state, command.sheetId, prepared, registry, limits, budget);
    }

    case "workbook.rememberColor": {
      if (!normalizeDocumentColor(command.color)) return { status: "rejected", code: "invalidColor", message: "Invalid custom color." };
      const customColors = prepareCustomColor(document.customColors, command.color);
      return customColors === document.customColors ? { status: "unchanged" }
        : { status: "prepared", state: { ...base.state, document: { ...document, customColors } } };
    }
    case "sheet.setVisibility":
    case "sheet.setZoom":
    case "sheet.setGridlines":
    case "sheet.setTabColor":
    case "sheet.setFreeze": {
      if (typeof command.sheetId !== "string" || !Object.hasOwn(document.sheets, command.sheetId)) {
        return { status: "rejected", code: "missingSheet", message: "The worksheet does not exist." };
      }
      const sheet = document.sheets[command.sheetId];
      if (command.kind === "sheet.setVisibility" && command.visibility === "hidden"
        && !document.sheetOrder.some(id => id !== sheet.id && document.sheets[id].visibility !== "hidden")) {
        return { status: "rejected", code: "lastVisibleSheet", message: "A workbook must retain a visible worksheet." };
      }
      const result = prepareSheetPresentation(sheet, command);
      if (result.status === "rejected") return result;
      return result.sheet === sheet ? { status: "unchanged" } : {
        status: "prepared",
        state: { ...base.state, document: { ...document, sheets: { ...document.sheets, [sheet.id]: result.sheet } } },
      };
    }
    default:
      return { status: "rejected", code: "unknownCommand", message: "Unknown workbook command." };
  }
}

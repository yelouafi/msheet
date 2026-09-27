import {ownData, type Immutable} from "@msheet/core/owned-data";
import {getVisibleNamedRanges} from "@msheet/core/named-ranges";
import {resolveNumericSeparators} from "@msheet/core/numeric";
import {formatTemporalInput} from "@msheet/core/temporal";
import {
  buildFormulaRangeReferenceLabel,
  buildFormulaReferenceLabel,
  isFormulaReferenceInput,
} from "@msheet/formula-language";
import {resolveFormulaDialect} from "@msheet/formula/dialect";
import type {DataValidationOperand, DataValidationNumericMode, SelectionRange} from "@msheet/core/types";
import {getWorkbookDataValidationReadModel} from "./workbook-data-validation";
import {createWorkbookDataValidationDraftCommand} from "./workbook-data-validation-draft";
import {startConditionalFormulaReferenceEdit} from "./conditional-format-formulas";
import {parseCellRangeText} from "./conditional-format-ranges";
import {reconcileWorkbookSessionSelection} from "./workbook-session-selection";
import type {DataValidationCommand, DataValidationSelectionReadModel} from "./data-validation-types";
import type {WorkbookSession, WorkbookSessionSnapshot} from "./workbook-session";

export type WorkbookDataValidationEditorResult =
  | {ok: true; changed: boolean}
  | {ok: false; code: "invalidRule" | "writeFailed"};

export type WorkbookDataValidationDialogReadModel = Immutable<DataValidationSelectionReadModel>;

/** The dialog's target remains fixed while the grid selection visits source
 * worksheets. Command interpretation belongs here, browser focus stays app-side. */
export function createWorkbookDataValidationEditor(session: WorkbookSession) {
  const initial = session.snapshot(), sheetId = initial.activeSheetId, target = initial.selection;
  const captured = (): WorkbookSessionSnapshot => Object.freeze({...session.snapshot(), activeSheetId: sheetId, selection: target});
  const read = () => {
    const current = session.snapshot(), owner = current.workbook.sheets.find(sheet => sheet.id === sheetId && sheet.visibility === "visible");
    if (!owner) return null;
    const snapshot = {...captured(), selection: reconcileWorkbookSessionSelection([owner], {activeSheetId: sheetId, selection: target}).selection};
    const model = getWorkbookDataValidationReadModel(snapshot);
    let validation: ReturnType<typeof snapshot.workbook.dataValidation> = null, sourceReadError: string | undefined;
    try {validation = snapshot.workbook.dataValidation(sheetId, snapshot.selection.activeCell);}
    catch (error) {sourceReadError = error instanceof Error ? error.message : String(error);}
    const settings = snapshot.workbook.settings;
    const formatOperand = (operand: DataValidationOperand, mode: DataValidationNumericMode) => operand.kind === "formula"
      ? snapshot.workbook.conditionalFormatFormulaInput(operand.formula, "authored").localized
      : mode === "date" || mode === "time" ? formatTemporalInput(operand.value, mode, settings.locale, settings.dateOrderPreference)
      : String(operand.value).replace(".", resolveNumericSeparators(settings).decimalSeparator);
    const condition = model.activeRule?.condition;
    const sourceError = validation?.list?.error;
    return ownData({
      enabled: model.enabled, sourceReadError, activeCell: current.selection.activeCell, activeSheetId: current.activeSheetId,
      selectionRanges: current.selection.ranges, selectionRangeText: model.selectionRangeText,
      activeRule: model.activeRule, rules: model.rules,
      sourceSheets: current.workbook.sheets.map(sheet => ({id: sheet.id, name: sheet.name})),
      namedRangeNames: getVisibleNamedRanges(current.workbook.namedRanges, sheetId).map(name => name.name).sort((a, b) => a.localeCompare(b)),
      ...(condition?.kind === "number" ? {numericOperandText: formatOperand(condition.operand, condition.mode),
        ...(condition.operand2 ? {numericOperand2Text: formatOperand(condition.operand2, condition.mode)} : {})} : {}),
      ...(condition?.kind === "customFormula" ? {customFormulaText: snapshot.workbook.conditionalFormatFormulaInput(condition.formula, "authored").localized} : {}),
      ...(sourceError ? {sourceError: {code: sourceError, message: sourceError}} : {}),
    });
  };
  return {
    sheetId, read,
    formatFormulaReferenceRanges: (ranges: readonly SelectionRange[], refSheetId: string, _editingSheetId: string) => {
      const workbook = session.snapshot().workbook;
      const context = {sheets: Object.fromEntries(workbook.sheets.map(sheet => [sheet.id, {name: sheet.name}])), namedRanges: workbook.namedRanges, editingSheetId: sheetId};
      return ranges.map(range => range.start.row === range.end.row && range.start.col === range.end.col
        ? buildFormulaReferenceLabel(range.start, refSheetId, context)
        : buildFormulaRangeReferenceLabel(range.start, range.end, refSheetId, context)).join(resolveFormulaDialect(workbook.settings).argumentSeparator + " ");
    },
    isFormulaOperandInput: isFormulaReferenceInput,
    startFormulaReferenceEdit: startConditionalFormulaReferenceEdit,
    parseRangeText: (ownerId: string, text: string) => {
      const owner = session.snapshot().workbook.sheets.find(sheet => sheet.id === ownerId);
      return owner ? parseCellRangeText(text, {rows: owner.rows, cols: owner.columns}) : null;
    },
    restoreSelection: (ownerId: string, ranges: readonly SelectionRange[]) => {
      if (!ranges.length) return;
      const owner = session.snapshot().workbook.sheets.find(sheet => sheet.id === ownerId && sheet.visibility === "visible");
      if (!owner) return;
      const restored = reconcileWorkbookSessionSelection([owner], {activeSheetId: ownerId, selection: {activeCell: ranges[0].start, ranges}});
      session.select(ownerId, restored.selection);
    },
    dispatchCommand: async (command: DataValidationCommand): Promise<WorkbookDataValidationEditorResult> => {
      const snapshot = captured();
      if (!snapshot.workbook.sheets.some(sheet => sheet.id === sheetId && sheet.visibility === "visible")) return {ok: false, code: "writeFailed"};
      if (command.kind === "toggleCheckbox" || command.kind === "selectListValue") return {ok: false, code: "writeFailed"};
      const mutation = command.kind === "clearSelectedRules"
        ? {kind: "dataValidation.clearRanges" as const, sheetId, ranges: target.ranges}
        : createWorkbookDataValidationDraftCommand(snapshot, {...command, ranges: target.ranges.map(range => ({start: {...range.start}, end: {...range.end}}))});
      if (!mutation) return {ok: false, code: "invalidRule"};
      const result = await session.execute(mutation);
      return result.status === "rejected" ? {ok: false, code: "writeFailed"} : {ok: true, changed: result.status === "committed"};
    },
  };
}

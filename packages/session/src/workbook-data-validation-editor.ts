import {absoluteValidationReferenceText, parseValidationReferenceText, validationReferenceEditorText} from "./workbook-data-validation-reference";
import {resolveFormulaDialect} from "@msheet/formula/dialect";
import {ownData, type Immutable} from "@msheet/core/owned-data";
import {getVisibleNamedRanges} from "@msheet/core/named-ranges";
import {resolveNumericSeparators} from "@msheet/core/numeric";
import {formatTemporalInput} from "@msheet/core/temporal";
import type {DataValidationOperand, DataValidationNumericMode} from "@msheet/core/types";
import {getWorkbookDataValidationReadModel, workbookDataValidationTargetOrigin} from "./workbook-data-validation";
import {createWorkbookDataValidationDraftCommand} from "./workbook-data-validation-draft";
import {getWorkbookDataValidationListSuggestion} from "./workbook-data-validation-list-suggestion";
import type {WorkbookReferencePickProjection} from "./workbook-reference-pick";
import {parseRuleRangeText} from "./conditional-format-ranges";
import {toWholeAxisCommandRanges} from "./workbook-selection-axes";
import {reconcileWorkbookSessionSelection} from "./workbook-session-selection";
import type {DataValidationCommand, DataValidationSelectionReadModel} from "./data-validation-types";
import type {WorkbookRangeTarget, WorkbookRangeTargetTracker, WorkbookSession, WorkbookSessionSnapshot} from "./workbook-session";

export type WorkbookDataValidationEditorResult =
  | {ok: true; changed: boolean}
  | {ok: false; code: "invalidRule" | "writeFailed" | "staleRevision" | "targetLost"};

export type WorkbookDataValidationDialogReadModel = Immutable<DataValidationSelectionReadModel & {
  /** False while a cell edit is open or the target's worksheet is protected. */
  enabled: boolean;
  /** The active cell's validation could not be read (the panel still edits the rule). */
  sourceReadError?: string;
  /** The captured "Applies to" target: its worksheet and ranges as they are now (structural edits move them). */
  targetSheetId: string; targetSheetName: string;
  /** The target was deleted (or its position is unknown): `selectionRangeText` is "#REF!" and nothing can be saved
   * until a re-capture, or an undo that restores it. */
  targetLost: boolean;
  /** Some captured cell has validation, so saving "Any value" clears something. */
  clearAvailable: boolean;
  /** The workbook revision this model reads; a draft saves against the revision it was edited on. */
  revision: number;
  /** Source reference as it applies at the captured target’s top-left, retaining its $ flags. */
  sourceRange?: {sheetId: string; rangeText: string};
  /** A list source offered for the target (never applied without the user choosing it). */
  listSuggestion: {sheetId: string; rangeText: string} | null;
}>;

/**
 * The validation panel's captured target: the selection when the panel's command ran (`initial`, owned by the caller)
 * or when re-captured, followed by the session's range tracker while the grid selection moves elsewhere. Saves write
 * only there, and only if the workbook is still at the revision the draft was edited on when the save runs. Command
 * interpretation belongs here, browser focus stays app-side.
 */
export function createWorkbookDataValidationEditor(session: WorkbookSession, initial?: WorkbookRangeTargetTracker) {
  const capture = () => {const current = session.snapshot(); return session.trackRangeTarget(current.activeSheetId, current.selection);};
  let tracker = initial ?? capture(), owned = !initial, disposed = false;
  let lastSheetId = tracker.read()?.sheetId ?? session.snapshot().activeSheetId;
  let suggestion: {key: string; value: WorkbookDataValidationDialogReadModel["listSuggestion"]} | null = null;
  /** The resolved target on a visible worksheet, "lost", or null once disposed. */
  const target = (): (WorkbookRangeTarget & {sheetName: string}) | "lost" | null => {
    const tracked = disposed ? null : tracker.read();
    if (!tracked) return null;
    lastSheetId = tracked.sheetId;
    const owner = session.snapshot().workbook.sheets.find(sheet => sheet.id === tracked.sheetId && sheet.visibility === "visible");
    if (tracked.status === "lost" || !owner) return "lost";
    const {selection} = reconcileWorkbookSessionSelection([owner], {activeSheetId: tracked.sheetId, selection: tracked.selection});
    return {status: "resolved", sheetId: tracked.sheetId, sheetName: owner.name, selection};
  };
  const captured = (owner: WorkbookRangeTarget): WorkbookSessionSnapshot =>
    Object.freeze({...session.snapshot(), activeSheetId: owner.sheetId, selection: owner.selection});
  const read = (): WorkbookDataValidationDialogReadModel | null => {
    const owner = target();
    if (!owner) return null;
    const current = session.snapshot();
    const common = {activeCell: current.selection.activeCell, activeSheetId: current.activeSheetId, selectionRanges: current.selection.ranges,
      revision: current.workbook.revision, sourceSheets: current.workbook.sheets.map(sheet => ({id: sheet.id, name: sheet.name}))};
    if (owner === "lost") {
      const sheet = current.workbook.sheets.find(candidate => candidate.id === lastSheetId);
      return ownData({...common, enabled: !current.editing, targetLost: true, clearAvailable: false, selectionRangeText: "#REF!",
        targetSheetId: lastSheetId, targetSheetName: sheet?.name ?? "", listSuggestion: null, activeRule: null, rules: [],
        namedRangeNames: getVisibleNamedRanges(current.workbook.namedRanges, sheet ? lastSheetId : current.activeSheetId).map(name => name.name).sort((a, b) => a.localeCompare(b))});
    }
    const snapshot = captured(owner), sheetId = owner.sheetId;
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
    const key = JSON.stringify([current.workbook.revision, sheetId, model.ranges]);
    if (suggestion?.key !== key) {
      const found = getWorkbookDataValidationListSuggestion(current.workbook, sheetId, model.ranges);
      suggestion = {key, value: found ? {sheetId: found.sheetId, rangeText: absoluteValidationReferenceText(found.range)} : null};
    }
    return ownData({...common,
      enabled: model.enabled, sourceReadError, targetLost: false, clearAvailable: model.clearSelected.enabled, selectionRangeText: model.selectionRangeText,
      targetSheetId: sheetId, targetSheetName: owner.sheetName, listSuggestion: suggestion.value,
      activeRule: model.activeRule, rules: model.rules,
      ...(condition?.kind === "list" && condition.source.kind === "reference"
        ? {sourceRange: validationReferenceEditorText(snapshot.workbook.validationListFormulaAt(sheetId, model.activeRule!.id,
          workbookDataValidationTargetOrigin(owner.selection.ranges)) ?? condition.source.formula, sheetId, current.workbook.sheets)} : {}),
      namedRangeNames: getVisibleNamedRanges(current.workbook.namedRanges, sheetId).map(name => name.name).sort((a, b) => a.localeCompare(b)),
      ...(condition?.kind === "number" ? {numericOperandText: formatOperand(condition.operand, condition.mode),
        ...(condition.operand2 ? {numericOperand2Text: formatOperand(condition.operand2, condition.mode)} : {})} : {}),
      ...(condition?.kind === "customFormula" ? {customFormulaText: snapshot.workbook.conditionalFormatFormulaInput(condition.formula, "authored").localized} : {}),
      ...(sourceError ? {sourceError: {code: sourceError, message: sourceError}} : {}),
    });
  };
  return {
    /** The target's worksheet (the last one it had, once it is lost). */
    get sheetId() {const owner = target(); return owner && owner !== "lost" ? owner.sheetId : lastSheetId;},
    read,
    /** "Use current selection": the grid selection becomes the target. False while a cell edit is open or once disposed. */
    recapture: () => {
      if (disposed || session.snapshot().editing) return false;
      if (owned) tracker.dispose();
      tracker = capture(); owned = true; suggestion = null;
      return true;
    },
    sourceRangeFromPick: (pick: Pick<WorkbookReferencePickProjection, "sheetId" | "ranges">): {sheetId: string; rangeText: string} | null => {
      if (!session.snapshot().workbook.sheets.some(sheet => sheet.id === pick.sheetId) || pick.ranges.length !== 1) return null;
      return {sheetId: pick.sheetId, rangeText: absoluteValidationReferenceText(toWholeAxisCommandRanges([pick.ranges[0]])[0])};
    },
    /** Unchanged displayed text retains the authored formula, including flags and broken sources. */
    referenceSourceFromText: (sourceId: string, text: string) => {
      const model = read(), condition = model?.activeRule?.condition;
      if (condition?.kind === "list" && condition.source.kind === "reference"
        && model?.sourceRange?.sheetId === sourceId && model.sourceRange.rangeText === text) return condition.source;
      const sheet = session.snapshot().workbook.sheets.find(sheet => sheet.id === sourceId);
      if (!sheet) return null;
      return parseValidationReferenceText(text, resolveFormulaDialect(session.snapshot().workbook.settings), sourceId === lastSheetId ? undefined : sheet.name);
    },
    parseRangeText: (ownerId: string, text: string) => {
      const owner = session.snapshot().workbook.sheets.find(sheet => sheet.id === ownerId);
      if (!owner) return null;
      const ranges = parseRuleRangeText(text, resolveFormulaDialect(session.snapshot().workbook.settings).argumentSeparator);
      return ranges?.length === 1 ? ranges[0] : null;
    },
    /**
     * Writes only to the captured target, and only if the workbook is still at `expectedRevision` (by default, the
     * revision now) when the save runs after commands queued before it.
     */
    dispatchCommand: async (command: DataValidationCommand, expectedRevision?: number): Promise<WorkbookDataValidationEditorResult> => {
      const owner = target();
      if (!owner) return {ok: false, code: "writeFailed"};
      if (owner === "lost") return {ok: false, code: "targetLost"};
      const revision = expectedRevision ?? session.snapshot().workbook.revision;
      if (command.kind === "toggleCheckbox" || command.kind === "selectListValue") return {ok: false, code: "writeFailed"};
      const ranges = toWholeAxisCommandRanges(owner.selection.ranges);
      const operation = command.kind === "clearSelectedRules"
        ? {kind: "dataValidation.clearRanges" as const, sheetId: owner.sheetId, ranges}
        : createWorkbookDataValidationDraftCommand(captured(owner), {...command, ranges});
      if (!operation) return {ok: false, code: "invalidRule"};
      const result = await session.execute({kind: "session.saveDataValidation", expectedRevision: revision, operation});
      if (result.status === "rejected") return {ok: false, code: result.code === "staleRevision" ? "staleRevision" : "writeFailed"};
      return {ok: true, changed: result.status === "committed"};
    },
    /** Releases a target this editor captured (a caller-owned `initial` stays the caller's). */
    dispose: () => {disposed = true; if (owned) tracker.dispose();},
  };
}

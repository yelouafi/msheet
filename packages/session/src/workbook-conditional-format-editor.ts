import {getWorkbookConditionalFormatPivotScopeReadModel} from "./workbook-conditional-format";
import {reconcileWorkbookSessionSelection, sameWorkbookSessionSelection, type WorkbookSessionSelection} from "./workbook-session-selection";
import {isFormulaReferenceInput} from "@msheet/formula-language";
import type {WorkbookCommand} from "@msheet/workbook-runtime";
import type {CellRange, SelectionRange, ConditionalFormatPivotScope} from "@msheet/core/types";
import {
  getWorkbookConditionalFormatReadModel,
  parseWorkbookConditionalFormatRanges,
  createWorkbookConditionalFormatCommand,
} from "./workbook-conditional-format";
import {
  conditionalFormatRulesIntersectRanges,
  formatConditionalFormatRanges,
} from "./conditional-format-ranges";
import type {ConditionalFormatRuleCommand, ConditionalFormatPanelReadModel} from "./conditional-format-types";
import type {WorkbookConditionalFormatReferenceDraft} from "./workbook-reference-highlights";
import type {WorkbookSession, WorkbookSessionSnapshot} from "./workbook-session";

/** The selection the panel works from: while a field picks a reference from the grid, the one captured when the pick
 * began (the pick restores it when it ends), so the panel's scope and new-rule range do not follow the picking. */
function panelSelection(snapshot: WorkbookSessionSnapshot): WorkbookSessionSelection {
  return snapshot.referencePick?.prior ?? snapshot;
}

/** The worksheet and selection a conditional-format panel works on, captured when the command opening it runs. */
export interface WorkbookConditionalFormatCapture {
  readonly sheetId: string;
  readonly selection: WorkbookSessionSelection["selection"];
}

/** Captures the panel's worksheet and selection now (the one a reference pick began from while a field picks). */
export function captureWorkbookConditionalFormatTarget(snapshot: WorkbookSessionSnapshot): WorkbookConditionalFormatCapture {
  const current = panelSelection(snapshot);
  return {sheetId: current.activeSheetId, selection: current.selection};
}

/** A panel retains its rule-owning worksheet while selection visits other sheets
 * for formula-reference picking. Lifetime is controlled by its app host.
 *
 * With `capture` (taken when the opening command ran, which can be earlier than creation when the panel's code loads
 * lazily or its opening waited for another panel's draft), the captured sheet owns the rules. The starting selection
 * is the live one when the panel's live sheet is still that sheet (a click there while the panel loaded counts), the
 * captured one otherwise; both are reconciled with the sheet's bounds when read. Without `capture`, the active sheet
 * and selection at creation. */
export function createWorkbookConditionalFormatEditor(session: WorkbookSession, capture?: WorkbookConditionalFormatCapture) {
  const live = panelSelection(session.snapshot());
  const sheetId = capture?.sheetId ?? session.snapshot().activeSheetId;
  let selection = !capture ? session.snapshot().selection : live.activeSheetId === capture.sheetId ? live.selection : capture.selection, disposed = false;
  const unsubscribe = session.subscribe(() => {
    const current = panelSelection(session.snapshot());
    if (current.activeSheetId === sheetId) selection = current.selection;
  });
  const captured = (): WorkbookSessionSnapshot => {
    if (disposed) throw new Error("Conditional-format editor is disposed.");
    const snapshot = session.snapshot(), owner = snapshot.workbook.sheets.find(sheet => sheet.id === sheetId && sheet.visibility === "visible");
    if (owner) selection = reconcileWorkbookSessionSelection([owner], {activeSheetId: sheetId, selection}).selection;
    return Object.freeze({...snapshot, activeSheetId: sheetId, selection});
  };
  const read = () => {
    const snapshot = captured();
    return snapshot.workbook.sheets.some(sheet => sheet.id === sheetId && sheet.visibility === "visible") ? getWorkbookConditionalFormatReadModel(snapshot) : null;
  };
  const mutableRanges = (ranges: readonly Readonly<CellRange>[]) => ranges.map(range => ({start: {...range.start}, end: {...range.end}}));
  const execute = async (command: WorkbookCommand) => {
    const submittedClipboard = session.snapshot().clipboard;
    const result = await session.execute(command);
    if (result.status === "rejected") throw new Error(result.message);
    if (!disposed && result.status === "committed" && command.kind.startsWith("conditionalFormat.")
      && session.snapshot().clipboard === submittedClipboard) session.dismissClipboardOverlay();
    return true;
  };
  return {
    sheetId,
    read,
    readPanel: (): (ConditionalFormatPanelReadModel & {enabled: boolean; sheetName: string}) | null => {const model = read(); return model ? {
      sheetName: captured().workbook.sheets.find(sheet => sheet.id === sheetId)?.name ?? sheetId,
      enabled: model.enabled, allRules: model.rules.map(row => row.rule), customColors: model.customColors,
      formatSettings: model.formatSettings, pivotScopeOption: model.pivotScopeOption, rangeSeparator: model.rangeSeparator,
    } : null;},
    snapshot: captured,
    dispose: () => {if (disposed) return; disposed = true; unsubscribe(); try {session.setConditionalFormatReference(null);} catch {/* The host may already have disposed its session. */}},
    getActiveSheetId: () => panelSelection(session.snapshot()).activeSheetId,
    // The owner sheet's selection (the live one while the panel's sheet is the owner, kept by the subscription above;
    // the captured one while another sheet is active), so the ranges shown and the ranges a command uses agree.
    getCurrentSelectionRanges: () => mutableRanges(captured().selection.ranges),
    getCurrentSelectionRangeText: () => read()?.selectionRangeText ?? "",
    getRulesMenuAvailability: () => {const model = read(); return {clearAll: model?.clearAll.enabled ?? false, clearSelected: model?.clearSelected.enabled ?? false};},
    subscribeSelectionRanges: (listener: (ranges: SelectionRange[], sheetId: string) => void) => {
      let previous = panelSelection(session.snapshot());
      return session.subscribe(() => {
        const next = panelSelection(session.snapshot());
        // By value: ending a pick restores an equal selection, which is no change for the panel.
        if (next.selection.ranges === previous.selection.ranges && next.activeSheetId === previous.activeSheetId
          || sameWorkbookSessionSelection(next, previous)) return;
        previous = next; listener(mutableRanges(next.selection.ranges), next.activeSheetId);
      });
    },
    formatRanges: (ranges: readonly Readonly<CellRange>[], separator: string = read()?.rangeSeparator ?? ",") => formatConditionalFormatRanges(ranges, separator),
    parseRangeText: (text: string) => {
      // An unchanged imported Applies-to draft already has validated worksheet
      // coverage. Preserve it without sending whole ranges through grid parsing.
      const retained = read()?.rules.find(row => row.rangeText === text)?.rule.ranges;
      const ranges = retained ?? parseWorkbookConditionalFormatRanges(captured(), text);
      return ranges ? mutableRanges(ranges) : null;
    },
    rulesIntersectRanges: conditionalFormatRulesIntersectRanges,
    getPivotScopeReadModel: (scope: ConditionalFormatPivotScope) => getWorkbookConditionalFormatPivotScopeReadModel(captured(), scope),
    isFormulaOperandInput: isFormulaReferenceInput,
    isValidFormulaOperandInput: (value: string) => isFormulaReferenceInput(value) && captured().workbook.conditionalFormatFormulaInput(value).canonical !== null,
    normalizeFormulaInputForUi: (value: string) => captured().workbook.conditionalFormatFormulaInput(value).canonical,
    localizeFormulaForUi: (value: string) => captured().workbook.conditionalFormatFormulaInput(value, "authored").localized,
    setReferenceHighlight: (draft: WorkbookConditionalFormatReferenceDraft | null) => {
      if (disposed) return;
      if (draft === null) {session.setConditionalFormatReference(null); return;}
      const snapshot = captured();
      session.setConditionalFormatReference({...draft, sheetId, cell: snapshot.selection.activeCell});
    },
    rememberColor: (color: string) => execute({kind: "workbook.rememberColor", color}),
    dispatchRuleCommand: (command: ConditionalFormatRuleCommand): Promise<boolean> => {
      const snapshot = captured(), model = read();
      if (!model) return Promise.resolve(false);
      switch (command.kind) {
        case "duplicateConditionalFormatRule": case "deleteConditionalFormatRule": case "moveConditionalFormatRule": {
          const row = model.rules.find(row => row.rule.id === command.ruleId);
          if (!row) return Promise.resolve(false);
          const mutation = command.kind === "duplicateConditionalFormatRule" ? row.duplicateCommand
            : command.kind === "deleteConditionalFormatRule" ? row.removeCommand
            : command.direction === "up" ? row.moveUpCommand : row.moveDownCommand;
          return mutation ? execute(mutation) : Promise.resolve(false);
        }
        case "clearAllConditionalFormatRules": return execute(model.clearAll.command);
        case "clearSelectedConditionalFormatRules": return execute(model.clearSelected.command);
        default: {
          const ruleId = "ruleId" in command ? command.ruleId : undefined;
          const existing = ruleId === undefined ? undefined : model.rules.find(row => row.rule.id === ruleId)?.rule;
          const condition = "condition" in command ? command.condition
            : {type: "cellValue" as const, operator: "greaterThan" as const, value: command.value};
          return execute(createWorkbookConditionalFormatCommand(snapshot, {condition, format: command.format,
            ranges: command.scope ? [] : command.ranges ?? existing?.ranges,
            stopIfTrue: command.stopIfTrue ?? existing?.stopIfTrue, scope: command.scope}, ruleId));
        }
      }
    },
  };
}

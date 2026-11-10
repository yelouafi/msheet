import {useCallback, useEffect, useId, useRef, useState, type KeyboardEvent} from "react";
import type {WorkbookDataValidationDialogReadModel, DataValidationCommand, WorkbookDataValidationEditorResult,
  createWorkbookDataValidationEditor, DataValidationComparisonOperator, DataValidationNumericMode, SelectionRange} from "./spreadsheet-ui-session";
import {formatCellRange} from "./spreadsheet-ui-session";
import type {DisplayLanguageSetting} from "./display-language";
import {DataValidationFormulaEntry} from "./DataValidationFormulaEntry";
import {ReferenceField} from "./controls/ReferenceField";
import {useReferencePickField, type ReferencePicker} from "./controls/use-reference-pick-field";
import {getUiStrings, type UiMessageKey} from "./ui-messages";
import {getDataValidationSourceErrorMessage} from "./data-validation-source-error";
import {UiLanguageProvider} from "./kit/ui-language";
import {PanelSection, PanelShell} from "./kit/PanelShell";
import {Button} from "./kit/Button";
import {Checkbox} from "./kit/Checkbox";
import {Field} from "./kit/Field";
import {InlineError} from "./kit/InlineError";
import {Select, TextInput} from "./kit/inputs";
import {useSessionSubmit} from "./kit/use-session-submit";
import {useCommitFieldRegistration} from "./kit/use-commit-field";

export interface DataValidationPanelViewProps {
  displayLanguage?: DisplayLanguageSetting;
  viewModel: WorkbookDataValidationDialogReadModel;
  /** The session's reference-pick API: the source range and formula fields pick from the grid through it. */
  picker: ReferencePicker;
  actions: {
    sourceRangeFromPick: ReturnType<typeof createWorkbookDataValidationEditor>["sourceRangeFromPick"];
    parseRangeText(sheetId: string, text: string): SelectionRange | null;
    /** Saves to the captured target; `expectedRevision` is the revision the draft was edited on. */
    dispatchCommand(command: DataValidationCommand, expectedRevision: number): Promise<WorkbookDataValidationEditorResult>;
    /** "Use current selection". */
    recapture(): boolean;
    currentRevision(): number;
  };
  /** Close (X): waits while the draft is dirty, like any panel switch. */
  onClose(): void;
  /** Cancel: discards the draft and closes. */
  onCancel(): void;
  onCollapse(): void;
  /** A one-line notice for the workspace message area. */
  onNotice(text: string): void;
  returnFocusToGrid(): void;
}

type SourceKind = "any" | "literal" | "range" | "namedRange" | "checkbox" | "customFormula" | DataValidationNumericMode;
type FormulaTarget = "operand" | "operand2" | "customFormula";
interface Draft {
  kind: SourceKind; values: string; rangeSheetId: string; rangeText: string; namedRangeName: string;
  operator: DataValidationComparisonOperator; operand: string; operand2: string; customFormula: string;
  invalidBehavior: "allow" | "warn" | "reject"; allowBlank: boolean; inputMessage: string; errorMessage: string;
}
const NUMERIC_KINDS: readonly SourceKind[] = ["wholeNumber", "decimal", "date", "time", "textLength"];
const isNumeric = (kind: SourceKind): kind is DataValidationNumericMode => NUMERIC_KINDS.includes(kind);
const SOURCE_KINDS: readonly [SourceKind, UiMessageKey][] = [["any", "dataValidation.source.any"], ["literal", "dataValidation.source.values"],
  ["range", "dataValidation.source.range"], ["namedRange", "dataValidation.source.namedRange"], ["checkbox", "dataValidation.source.checkbox"],
  ["wholeNumber", "dataValidation.source.wholeNumber"], ["decimal", "dataValidation.source.decimal"], ["date", "dataValidation.source.date"],
  ["time", "dataValidation.source.time"], ["textLength", "dataValidation.source.textLength"], ["customFormula", "dataValidation.source.customFormula"]];
const OPERATORS: readonly DataValidationComparisonOperator[] = ["equal", "notEqual", "greaterThan", "lessThan", "greaterThanOrEqual",
  "lessThanOrEqual", "between", "notBetween"];
const BEHAVIORS = ["reject", "warn", "allow"] as const;

function defaultOperands(kind: DataValidationNumericMode): [string, string] {
  switch (kind) {
    case "date": return ["1900-01-01", "9999-12-31"];
    case "time": return ["00:00:00", "23:59:59"];
    case "textLength": return ["0", "255"];
    case "wholeNumber": case "decimal": return ["0", "100"];
  }
}

/** The published rule of the captured target as a draft; a target without a rule starts at "Any value". */
function draftOf(model: WorkbookDataValidationDialogReadModel): Draft {
  const rule = model.activeRule, condition = rule?.condition;
  const source = condition?.kind === "list" ? condition.source : null;
  const kind: SourceKind = !condition ? "any" : condition.kind === "boolean" ? "checkbox" : condition.kind === "customFormula" ? "customFormula"
    : condition.kind === "number" ? condition.mode : source!.kind;
  const [operand, operand2] = defaultOperands(condition?.kind === "number" ? condition.mode : "decimal");
  return {
    kind, values: source?.kind === "literal" ? source.values.join("\n") : "",
    rangeSheetId: source?.kind === "range" ? source.sheetId : model.targetSheetId,
    rangeText: source?.kind === "range" ? formatCellRange(source.range) : "",
    namedRangeName: source?.kind === "namedRange" ? source.name : "",
    operator: condition?.kind === "number" ? condition.operator : "between",
    operand: model.numericOperandText ?? operand, operand2: model.numericOperand2Text ?? operand2,
    customFormula: model.customFormulaText ?? "",
    invalidBehavior: rule?.invalidBehavior ?? "reject", allowBlank: rule?.allowBlank ?? true,
    inputMessage: rule?.inputMessage?.message ?? "", errorMessage: rule?.errorMessage?.message ?? "",
  };
}

/**
 * The data validation panel (docs/ui-shell.md, Draft + Save): one rule for the captured "Applies to" target. The draft
 * lives here and only Save dispatches it, against the revision the draft was edited on; while it is dirty, a rail
 * switch or close waits (Save, or Revert to discard). A stale save keeps the draft and asks to check the target again.
 */
export function DataValidationPanelView({displayLanguage, viewModel, picker, actions, onClose, onCancel, onCollapse, onNotice, returnFocusToGrid}: DataValidationPanelViewProps) {
  const {t} = getUiStrings(displayLanguage);
  const submission = useSessionSubmit<string>({toError: () => t("dataValidation.applyFailed")});
  const [error, setErrorState] = useState<string | null>(null);
  const shownError = error ?? submission.error ?? null;
  const setError = useCallback((message: string | null) => {setErrorState(message); submission.setError(undefined);}, [submission]);
  const published = draftOf(viewModel);
  const [draft, setDraft] = useState<Draft | null>(null);
  const [moreOptionsOpen, setMoreOptionsOpen] = useState(false);
  const value = draft ?? published;
  // An explicit "Any value" over captured cells that have validation clears them, even when the active cell has none
  // (the session answers whether the target has any coverage).
  const dirty = draft !== null && (JSON.stringify(draft) !== JSON.stringify(published) || draft.kind === "any" && viewModel.clearAvailable);
  // A lost target ("#REF!") keeps the draft, but nothing saves until "Use current selection" re-captures.
  const canSave = dirty && !viewModel.targetLost;
  // The revision the draft was edited on: set when it turns dirty, moved forward only by a rejected save (after the
  // re-resolved target has been shown) or a re-capture.
  const baseRevision = useRef<number | null>(null);
  if (!dirty) baseRevision.current = null;
  else if (baseRevision.current === null) baseRevision.current = viewModel.revision;
  const update = useCallback((patch: Partial<Draft>) => {
    setDraft(current => ({...(current ?? published), ...patch}));
    setError(null);
  }, [published, setError]);
  const revert = useCallback(() => {setDraft(null); setError(null);}, [setError]);

  const formRef = useRef<HTMLFormElement>(null), kindRef = useRef<HTMLSelectElement>(null);
  const valuesRef = useRef<HTMLTextAreaElement>(null), operandRef = useRef<HTMLInputElement>(null);
  const operand2Ref = useRef<HTMLInputElement>(null), formulaRef = useRef<HTMLInputElement>(null);
  // Only Save commits the draft: a pending switch stays blocked until it is saved or reverted.
  useCommitFieldRegistration({element: () => formRef.current, isDirty: () => dirty, commit: () => Promise.resolve(!dirty), revert}, dirty);
  // Opening the panel moves focus to its first field on the next frame (as a dialog's focus scope does), unless focus
  // is already inside; a close before then (Cancel) cancels it.
  useEffect(() => {
    const frame = requestAnimationFrame(() => {if (!formRef.current?.contains(document.activeElement)) kindRef.current?.focus();});
    return () => cancelAnimationFrame(frame);
  }, []);

  const ids = useId();
  const formulaPick = (target: FormulaTarget) => ({picker, targetId: `${ids}:${target}`, mode: "formula" as const, allowMultiple: true,
    sheetPolicy: "any" as const, ownerSheetId: viewModel.targetSheetId, onCommit: (result: {value: string}) => update({[target]: result.value})});
  const picks = {
    sourceRange: useReferencePickField({picker, targetId: `${ids}:sourceRange`, mode: "range", axes: "whole", allowMultiple: false, sheetPolicy: "any",
      ownerSheetId: value.rangeSheetId, onCommit: result => {
        const source = actions.sourceRangeFromPick(result);
        if (source) update({rangeSheetId: source.sheetId, rangeText: source.rangeText});
      }}),
    operand: useReferencePickField(formulaPick("operand")),
    operand2: useReferencePickField(formulaPick("operand2")),
    customFormula: useReferencePickField(formulaPick("customFormula")),
  };
  const picking = Object.values(picks).some(pick => pick.picking);

  const messages = () => ({invalidBehavior: value.invalidBehavior, allowBlank: value.allowBlank,
    ...(value.inputMessage.trim() ? {inputMessage: {message: value.inputMessage.trim()}} : {}),
    ...(value.errorMessage.trim() ? {errorMessage: {message: value.errorMessage.trim()}} : {})});
  /** The command for the draft, or the error to show and the field to focus. */
  const command = (): DataValidationCommand | {error: UiMessageKey; focus?: HTMLElement | null} => {
    const kind = value.kind;
    if (kind === "any") return {kind: "clearSelectedRules"};
    if (kind === "checkbox") return {kind: "applyCheckboxRule", ...messages()};
    if (kind === "customFormula") return {kind: "applyCustomFormulaRule", formula: value.customFormula, ...messages()};
    if (isNumeric(kind)) return {kind: "applyNumericRule", mode: kind, operator: value.operator, operand: value.operand,
      ...(value.operator === "between" || value.operator === "notBetween" ? {operand2: value.operand2} : {}), ...messages()};
    if (kind === "literal") return {kind: "applyListRule", source: {kind: "literal", values: value.values.split(/\r?\n/).map(item => item.trim()).filter(Boolean)}, ...messages()};
    if (kind === "range") {
      const range = actions.parseRangeText(value.rangeSheetId, value.rangeText);
      return range ? {kind: "applyListRule", source: {kind: "range", sheetId: value.rangeSheetId, range}, ...messages()} : {error: "dataValidation.invalidRange"};
    }
    const name = value.namedRangeName.trim();
    return name && viewModel.namedRangeNames.some(candidate => candidate.toLocaleLowerCase() === name.toLocaleLowerCase())
      ? {kind: "applyListRule", source: {kind: "namedRange", name}, ...messages()} : {error: "dataValidation.invalidNamedRange"};
  };
  const rejection = (kind: SourceKind): [UiMessageKey, HTMLElement | null] => kind === "customFormula" ? ["dataValidation.invalidCustomFormula", formulaRef.current]
    : kind === "date" ? ["dataValidation.invalidDate", operandRef.current] : kind === "time" ? ["dataValidation.invalidTime", operandRef.current]
    : kind === "textLength" ? ["dataValidation.invalidTextLength", operandRef.current]
    : isNumeric(kind) ? ["dataValidation.invalidNumber", operandRef.current]
    : kind === "literal" ? ["dataValidation.invalidList", valuesRef.current] : ["dataValidation.applyFailed", null];

  const save = async () => {
    if (!canSave || picking || submission.isBusy()) return;
    const next = command();
    if ("error" in next) {setError(t(next.error)); return;}
    const expected = baseRevision.current ?? viewModel.revision, kind = value.kind;
    const result = await submission.run(() => actions.dispatchCommand(next, expected));
    if (!result) return;
    if (!result.ok && result.code === "staleRevision") {
      // The target shown now is the re-resolved one; the next Save is checked against what the user sees.
      baseRevision.current = actions.currentRevision();
      onNotice(t("dataValidation.staleRevision"));
      return;
    }
    if (!result.ok) {
      const [message, focus] = result.code === "invalidRule" ? rejection(kind) : ["dataValidation.applyFailed" as const, null];
      setError(t(message)); focus?.focus(); return;
    }
    revert();
    returnFocusToGrid();
  };
  const recapture = () => {
    if (picking || !actions.recapture()) return;
    if (dirty) baseRevision.current = actions.currentRevision();
  };

  const changeKind = (kind: SourceKind) => {
    const keepOperands = isNumeric(value.kind) && isNumeric(kind) && (value.kind === kind
      || (value.kind === "wholeNumber" || value.kind === "decimal") && (kind === "wholeNumber" || kind === "decimal"));
    const [operand, operand2] = isNumeric(kind) && !keepOperands ? defaultOperands(kind) : [value.operand, value.operand2];
    update({kind, operand, operand2});
  };
  const comparisonLabel = (role: "Value" | "Minimum" | "Maximum"): UiMessageKey => {
    const family = value.kind === "date" ? "date" : value.kind === "time" ? "time" : value.kind === "textLength" ? "textLength" : "number";
    return `dataValidation.${family}${role}` as UiMessageKey;
  };
  const twoOperands = value.operator === "between" || value.operator === "notBetween";
  const formulaEntry = (target: FormulaTarget) => {
    const config = target === "operand" ? {label: comparisonLabel(twoOperands ? "Minimum" : "Value"), ref: operandRef, testId: "data-validation-numeric-operand"}
      : target === "operand2" ? {label: comparisonLabel("Maximum"), ref: operand2Ref, testId: "data-validation-numeric-operand-2"}
      : {label: "dataValidation.customFormula" as UiMessageKey, ref: formulaRef, testId: "data-validation-custom-formula"};
    const pick = picks[target];
    return <DataValidationFormulaEntry pick={pick} cancelLabel={t("dataValidation.cancelPicking")} id={`${ids}-${target}`} ref={config.ref}
      label={t(config.label)} value={value[target]} onValueChange={text => update({[target]: text})}
      pickLabel={pick.picking ? t("dataValidation.donePicking") : t("dataValidation.pickFormulaReference")} testId={config.testId}
      invalid={!!shownError} formulaOnly={target === "customFormula"}
      placeholder={target === "customFormula" ? t("dataValidation.customFormulaPlaceholder") : undefined} />;
  };
  const suggestion = viewModel.listSuggestion, suggestionText = suggestion ? formatCellRange(suggestion.range) : "";
  const offerSuggestion = !!suggestion && (value.kind === "literal" || value.kind === "range")
    && !(value.kind === "range" && value.rangeSheetId === suggestion.sheetId && value.rangeText === suggestionText);
  const textAreaClass = "min-h-24 w-full resize-y rounded-control border bg-surface px-3 py-2 text-body text-fg outline-none focus:border-accent focus:ring-2 focus:ring-focus/20";
  const title = t("dataValidation.title");
  const appliesTo = t("dataValidation.appliesTo", {range: viewModel.selectionRangeText});
  const target = viewModel.targetLost ? appliesTo : t("inspector.target", {name: appliesTo, sheet: viewModel.targetSheetName});

  return <UiLanguageProvider displayLanguage={displayLanguage}>
    <PanelShell label={title} title={title} target={target}
      targetAction={<Button size="sm" data-testid="data-validation-use-selection" disabled={picking || submission.busy}
        onClick={recapture}>{t("dataValidation.useSelection")}</Button>}
      targetHint={viewModel.targetLost ? t("dataValidation.targetLostHint") : undefined} blockedMessage={t("inspector.draftBlockedSave")} busy={submission.busy}
      onClose={onClose} onCollapse={onCollapse}>
      <form ref={formRef} data-testid="data-validation-panel-form" className="flex min-h-0 flex-1 flex-col"
        onKeyDown={(event: KeyboardEvent<HTMLFormElement>) => {
          // Escape reverts the draft, which also lets a waiting switch proceed.
          if (event.key !== "Escape" || event.defaultPrevented || !dirty) return;
          event.preventDefault(); event.stopPropagation(); revert();
        }}
        onSubmit={event => {event.preventDefault(); void save();}}>
        <div className="flex min-h-0 flex-1 flex-col gap-3 overflow-y-auto p-3">
          <fieldset disabled={!viewModel.enabled || submission.busy} className="flex min-w-0 flex-col gap-3 border-0 p-0">
            <Field label={t("dataValidation.source")}>
              <Select ref={kindRef} data-testid="data-validation-source-kind" className="w-full" value={value.kind}
                onChange={event => changeKind(event.target.value as SourceKind)}>
                {SOURCE_KINDS.map(([kind, label]) => <option key={kind} value={kind}>{t(label)}</option>)}
              </Select>
            </Field>
            {value.kind === "literal" ? <Field label={t("dataValidation.listValues")}>
              <textarea ref={valuesRef} data-testid="data-validation-values-input" placeholder={t("dataValidation.listPlaceholder")}
                className={`${textAreaClass} ${shownError ? "border-danger" : "border-border-strong"}`} value={value.values}
                aria-invalid={shownError ? "true" : undefined} onChange={event => update({values: event.target.value})} />
            </Field> : null}
            {value.kind === "range" ? <>
              <Field label={t("dataValidation.sourceSheet")}>
                <Select data-testid="data-validation-source-sheet" className="w-full" value={value.rangeSheetId}
                  onChange={event => update({rangeSheetId: event.target.value})}>
                  {viewModel.sourceSheets.map(sheet => <option key={sheet.id} value={sheet.id}>{sheet.name}</option>)}
                  {!viewModel.sourceSheets.some(sheet => sheet.id === value.rangeSheetId) && value.rangeSheetId
                    ? <option value={value.rangeSheetId}>{value.rangeSheetId}</option> : null}
                </Select>
              </Field>
              <ReferenceField pick={picks.sourceRange} cancelLabel={t("dataValidation.cancelPicking")} doneLabel={t("dataValidation.donePicking")}
                inputTestId="data-validation-source-range" invalid={!!shownError} label={t("dataValidation.sourceRange")}
                pickLabel={t("dataValidation.pickSourceRange")} pickTestId="data-validation-source-range-pick" placeholder="A1:A3"
                readOnly={picks.sourceRange.picking} size="md" value={value.rangeText} onValueChange={text => update({rangeText: text})} />
            </> : null}
            {offerSuggestion ? <div className="flex min-w-0 items-center gap-2 text-caption text-fg-muted" data-testid="data-validation-list-suggestion">
              <span className="min-w-0 flex-1 truncate">{t("dataValidation.suggestedSource", {range: suggestionText})}</span>
              <Button size="sm" onClick={() => update({kind: "range", rangeSheetId: suggestion.sheetId, rangeText: suggestionText})}>
                {t("dataValidation.useSuggestion")}</Button>
            </div> : null}
            {value.kind === "namedRange" ? <Field label={t("dataValidation.sourceNamedRange")}>
              <Select data-testid="data-validation-source-named-range" className="w-full" value={value.namedRangeName}
                onChange={event => update({namedRangeName: event.target.value})}>
                <option value="">{t("dataValidation.sourceChooseNamedRange")}</option>
                {viewModel.namedRangeNames.map(name => <option key={name} value={name}>{name}</option>)}
              </Select>
            </Field> : null}
            {value.kind === "customFormula" ? formulaEntry("customFormula") : null}
            {isNumeric(value.kind) ? <div className="grid grid-cols-2 gap-2">
              <Field className="col-span-2" label={t("dataValidation.comparison")}>
                <Select data-testid="data-validation-numeric-operator" className="w-full" value={value.operator}
                  onChange={event => update({operator: event.target.value as DataValidationComparisonOperator})}>
                  {OPERATORS.map(operator => <option key={operator} value={operator}>{t(`dataValidation.operator.${operator}`)}</option>)}
                </Select>
              </Field>
              <div className={twoOperands ? "min-w-0" : "col-span-2 min-w-0"}>{formulaEntry("operand")}</div>
              {twoOperands ? <div className="min-w-0">{formulaEntry("operand2")}</div> : null}
            </div> : null}
            {viewModel.sourceReadError ? <p className="text-caption text-warning" role="alert">{viewModel.sourceReadError}</p> : null}
            {viewModel.sourceError ? <p className="text-caption text-warning" role="alert">{getDataValidationSourceErrorMessage(viewModel.sourceError, t)}</p> : null}
            {shownError ? <InlineError>{shownError}</InlineError> : null}
            {value.kind !== "any" ? <>
              <Checkbox data-testid="data-validation-allow-blank" label={t("dataValidation.allowBlank")} checked={value.allowBlank}
                onChange={event => update({allowBlank: event.target.checked})} />
              {/* The summary stands in for the collapsed fields; the open section shows them. */}
              <PanelSection collapsible title={t("dataValidation.moreOptions")} testId="data-validation-more-options"
                open={moreOptionsOpen} onOpenChange={setMoreOptionsOpen}
                summary={moreOptionsOpen ? undefined : t(`dataValidation.behavior.${value.invalidBehavior}`)}>
                <Field label={t("dataValidation.invalidBehavior")}>
                  <Select data-testid="data-validation-invalid-behavior" className="w-full" value={value.invalidBehavior}
                    onChange={event => update({invalidBehavior: event.target.value as Draft["invalidBehavior"]})}>
                    {BEHAVIORS.map(behavior => <option key={behavior} value={behavior}>{t(`dataValidation.behavior.${behavior}`)}</option>)}
                  </Select>
                </Field>
                <Field label={t("dataValidation.inputMessage")}>
                  <TextInput data-testid="data-validation-input-message" className="w-full" value={value.inputMessage}
                    onChange={event => update({inputMessage: event.target.value})} />
                </Field>
                <Field label={t("dataValidation.errorMessage")}>
                  <TextInput data-testid="data-validation-error-message" className="w-full" value={value.errorMessage}
                    onChange={event => update({errorMessage: event.target.value})} />
                </Field>
              </PanelSection>
            </> : null}
          </fieldset>
        </div>
        <div className="flex shrink-0 justify-end gap-2 border-t border-border px-3 py-2">
          <Button variant="ghost" onClick={onCancel}>{t("dataValidation.cancel")}</Button>
          <Button type="submit" variant="primary" disabled={!canSave || submission.busy || !viewModel.enabled}>{t("dataValidation.save")}</Button>
        </div>
      </form>
    </PanelShell>
  </UiLanguageProvider>;
}

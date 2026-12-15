import {WorkbookPivotValueCalculationControls} from "./WorkbookPivotValueCalculationControls";
import {NUMERIC_FORMAT_OPTION_IDS, NumberFormatField} from "./controls/NumberFormatPicker";
import type {RefObject} from "react";
import {type WorkbookPivotEditorCommand, type WorkbookPivotEditorReadModel, type WorkbookSession} from "./spreadsheet-ui-session";
import {Field} from "./kit/Field";
import {Select, TextInput} from "./kit/inputs";
import {OWN_ESCAPE_ATTRIBUTE, Popover} from "./kit/Popover";
import {useCommitField, useDraftBase, type CommitField} from "./kit/use-commit-field";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";

type Measure = WorkbookPivotEditorReadModel["measures"][number];
type Target = NonNullable<Measure["target"]>;
type MeasurePatch = Extract<WorkbookPivotEditorCommand, {kind: "session.patchPivotMeasure"}>["patch"];

/** While a field holds a draft its Escape reverts the draft; the popover around it closes only on an Escape after that. */
const ownEscape = (field: CommitField) => field.dirty ? {[OWN_ESCAPE_ATTRIBUTE]: ""} : {};

/** A live text field of a value field: one `patchPivotMeasure` per commit, against the revision the draft began on. */
function useMeasureField(measure: Measure, value: string, patch: (text: string) => MeasurePatch,
  onFieldCommand: (command: WorkbookPivotEditorCommand) => Promise<boolean>, failureMessage: string): CommitField {
  const field = useCommitField({value, format: text => text, parse: text => ({ok: true, value: text}), failureMessage,
    commit: (text: string): unknown => {const target: Target | null = base ?? measure.target; return target ? onFieldCommand({...target, patch: patch(text)}) : false;}});
  const base: Measure["target"] = useDraftBase(field.dirty, measure.target);
  return field;
}

/**
 * Value field settings (summarize by, show values as, custom name, number format), opened as a popover from the value
 * field's item menu (docs/ui-shell.md, "Excel decisions worth copying"). Every change applies live. Closing it by an outside
 * press first commits its text fields; one that cannot commit keeps the popover open with its error.
 */
export function WorkbookPivotMeasureControls({measure, label, numberFormatSettings, session, pivotId, onCommand, onFieldCommand, displayLanguage, open, onOpenChange, anchorRef}: {
  measure: Measure; label: string;
  /** Opened from the value field's item menu; the popover anchors to that menu's button. */
  open: boolean; onOpenChange(open: boolean): void; anchorRef: RefObject<HTMLElement | null>; numberFormatSettings: WorkbookPivotEditorReadModel["numberFormatSettings"]; session: WorkbookSession; pivotId: string;
  onCommand: (command: WorkbookPivotEditorCommand | null) => Promise<boolean>;
  /** Commits a text field: rejects with the message to show inline instead of reporting it in the panel. */
  onFieldCommand: (command: WorkbookPivotEditorCommand) => Promise<boolean>;
  displayLanguage?: DisplayLanguageSetting;
}) {
  const {t} = getUiStrings(displayLanguage);
  const failure = t("pivotTable.error.fieldUpdateFailed");
  const caption = useMeasureField(measure, measure.caption, text => ({caption: text}), onFieldCommand, failure);
  const format = useMeasureField(measure, measure.displayFormat ?? "", text => ({displayFormat: text.trim() || null}), onFieldCommand, failure);
  const close = () => {
    void Promise.all([caption.commit(), format.commit()]).then(clean => {if (clean.every(Boolean)) onOpenChange(false);});
  };
  const title = t("pivotTable.valueFieldSettingsFor", {label});
  return <>
    <Popover open={open} dialog label={title} anchorRef={anchorRef} onClose={close} side="bottom" align="end" testId={`workbook-pivot-measure-${measure.id}`}
      className="w-72 max-w-[85vw]">
      <div className="flex flex-col gap-3 p-3">
        <Field label={t("pivotTable.summarizeField", {label: measure.caption})}>
          <Select value={measure.summarizeBy}
            onChange={event => void onCommand(measure.aggregations.find(option => option.summarizeBy === event.target.value)?.command ?? null)}>
            {measure.aggregations.map(option => <option key={option.summarizeBy} value={option.summarizeBy} disabled={!option.command}>{t(`pivotTable.aggregation.${option.summarizeBy}`)}</option>)}
          </Select>
        </Field>
        <WorkbookPivotValueCalculationControls session={session} pivotId={pivotId} measureId={measure.id} onCommand={onCommand} displayLanguage={displayLanguage} />
        <Field label={t("pivotTable.customName")} error={caption.error}><TextInput {...caption.inputProps} {...ownEscape(caption)} maxLength={255} disabled={!measure.target} /></Field>
        <NumberFormatField settings={numberFormatSettings} value={measure.displayFormat} field={format} allowedOptionIds={NUMERIC_FORMAT_OPTION_IDS}
          pickerTestId={`workbook-pivot-measure-format-${measure.id}`} customTestId={`workbook-pivot-measure-custom-format-${measure.id}`}
          disabled={!measure.target} customInputProps={ownEscape(format)}
          onSelect={displayFormat => {if (measure.target) void onCommand({...measure.target, patch: {displayFormat: displayFormat ?? null}});}} />
      </div>
    </Popover>
  </>;
}

import {WorkbookPivotValueCalculationControls} from "./WorkbookPivotValueCalculationControls";
import {DisplayFormatPickerView} from "./DisplayFormatPickerView";
import {useRef, useState} from "react";
import {isCustomDisplayFormatValue, type WorkbookPivotEditorCommand, type WorkbookPivotEditorReadModel, type WorkbookSession} from "./spreadsheet-ui-session";
import {GearIcon} from "./icons";
import {IconButton} from "./kit/Button";
import {Field} from "./kit/Field";
import {Select, TextInput} from "./kit/inputs";
import {OWN_ESCAPE_ATTRIBUTE, Popover} from "./kit/Popover";
import {useCommitField, useDraftBase, type CommitField} from "./kit/use-commit-field";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";

type Measure = WorkbookPivotEditorReadModel["measures"][number];
type Target = NonNullable<Measure["target"]>;
type MeasurePatch = Extract<WorkbookPivotEditorCommand, {kind: "session.patchPivotMeasure"}>["patch"];
/** The measure number formats offered in the picker; "Custom format" opens the inline custom code entry below it. */
const FORMAT_OPTIONS = ["automatic", "number", "percent", "scientific", "currency", "currency-rounded", "custom-format"] as const;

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
 * field's chip (docs/ui-shell.md, "Excel decisions worth copying"). Every change applies live. Closing it by an outside
 * press first commits its text fields; one that cannot commit keeps the popover open with its error.
 */
export function WorkbookPivotMeasureControls({measure, label, numberFormatSettings, session, pivotId, onCommand, onFieldCommand, displayLanguage}: {
  measure: Measure; label: string; numberFormatSettings: WorkbookPivotEditorReadModel["numberFormatSettings"]; session: WorkbookSession; pivotId: string;
  onCommand: (command: WorkbookPivotEditorCommand | null) => Promise<boolean>;
  /** Commits a text field: rejects with the message to show inline instead of reporting it in the panel. */
  onFieldCommand: (command: WorkbookPivotEditorCommand) => Promise<boolean>;
  displayLanguage?: DisplayLanguageSetting;
}) {
  const {t} = getUiStrings(displayLanguage);
  const [open, setOpen] = useState(false), [customRequested, setCustomRequested] = useState(false);
  const chip = useRef<HTMLButtonElement>(null), customInput = useRef<HTMLInputElement | null>(null);
  const failure = t("pivotTable.error.fieldUpdateFailed");
  const caption = useMeasureField(measure, measure.caption, text => ({caption: text}), onFieldCommand, failure);
  const format = useMeasureField(measure, measure.displayFormat ?? "", text => ({displayFormat: text.trim() || null}), onFieldCommand, failure);
  const {currencySymbol, locale, dateOrderPreference} = numberFormatSettings;
  const showCustom = customRequested || format.dirty || isCustomDisplayFormatValue(measure.displayFormat, currencySymbol, locale, dateOrderPreference);
  const close = () => {
    void Promise.all([caption.commit(), format.commit()]).then(clean => {if (clean.every(Boolean)) {setOpen(false); setCustomRequested(false);}});
  };
  const title = t("pivotTable.valueFieldSettingsFor", {label});
  return <>
    <IconButton ref={chip} size="sm" label={title} aria-haspopup="dialog" aria-expanded={open} data-testid={`workbook-pivot-measure-toggle-${measure.id}`}
      onClick={() => {if (open) close(); else setOpen(true);}}><GearIcon /></IconButton>
    <Popover open={open} dialog label={title} anchorRef={chip} onClose={close} side="bottom" align="end" testId={`workbook-pivot-measure-${measure.id}`}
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
        {/* The picker button names itself ("Number format: …"). */}
        <DisplayFormatPickerView {...numberFormatSettings} displayLanguage={displayLanguage} value={measure.displayFormat}
            includeCustom allowedOptionIds={FORMAT_OPTIONS} testId={`workbook-pivot-measure-format-${measure.id}`} rootClassName="w-full" buttonClassName="w-full justify-between px-2"
            onChange={displayFormat => {
              setCustomRequested(false); format.revert();
              if (measure.target) void onCommand({...measure.target, patch: {displayFormat: displayFormat ?? null}});
            }}
            onCustomFormat={() => {setCustomRequested(true); requestAnimationFrame(() => customInput.current?.focus());}} />
        {showCustom ? <Field label={t("toolbar.customFormat.title")} error={format.error}>
          <TextInput {...format.inputProps} {...ownEscape(format)} ref={node => {format.inputProps.ref.current = node; customInput.current = node;}}
            data-testid={`workbook-pivot-measure-custom-format-${measure.id}`} maxLength={255} disabled={!measure.target} />
        </Field> : null}
      </div>
    </Popover>
  </>;
}

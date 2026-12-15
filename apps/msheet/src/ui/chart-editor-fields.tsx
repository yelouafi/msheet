import type {ReactNode} from "react";
import type { ChartAxisSpec } from "./spreadsheet-ui-session";
import { ChevronRightIcon } from "./icons";
import {useUiStrings} from "./kit/ui-language";
import {Checkbox} from "./kit/Checkbox";
import {Field} from "./kit/Field";
import {NumberInput, Select, TextInput} from "./kit/inputs";
import {useCommitField, type CommitParse} from "./kit/use-commit-field";
import {NUMERIC_FORMAT_OPTION_IDS, NumberFormatField, type NumberFormatSettings} from "./controls/NumberFormatPicker";

export function ChartOptionToggle({
  checked,
  label,
  testId,
  onChange,
}: {
  checked: boolean;
  label: string;
  testId: string;
  onChange: (checked: boolean) => void;
}) {
  return <Checkbox label={label} data-testid={testId} checked={checked} onChange={(event) => onChange(event.target.checked)} />;
}

/** A live text field: Enter or blur commits the text, Escape reverts it. */
export function ChartTextCommitField<T>({label, testId, value, format, parse, placeholder, onCommit}: {
  label: string; testId: string; value: T; format(value: T): string; parse: CommitParse<T>; placeholder?: string;
  onCommit(value: T): unknown;
}) {
  const {t} = useUiStrings();
  const field = useCommitField({value, format, parse, commit: onCommit, failureMessage: t("inspector.commitFailed")});
  return <Field label={label} error={field.error}>
    <TextInput {...field.inputProps} data-testid={testId} placeholder={placeholder} />
  </Field>;
}

/** Parses an optional number ("" is automatic) within optional bounds, with the chart editor's messages. */
export function useChartNumberParse(min?: number, max?: number): CommitParse<number | undefined> {
  const {t} = useUiStrings();
  return (text) => {
    const trimmed = text.trim();
    if (!trimmed) return {ok: true, value: undefined};
    const value = Number(/^-?\d+,\d+$/.test(trimmed) ? trimmed.replace(",", ".") : trimmed);
    if (!Number.isFinite(value)) return {ok: false, error: t("chartEditor.numberInvalid")};
    if (min !== undefined && max !== undefined && (value < min || value > max)) return {ok: false, error: t("chartEditor.numberRange", {min, max})};
    if (min !== undefined && value < min) return {ok: false, error: t("chartEditor.numberMinimum", {min})};
    return {ok: true, value};
  };
}

/** A live number field; empty means automatic unless `required`. */
export function ChartNumberCommitField({label, max, min, required, testId, value, onCommit}: {
  label: string;
  max?: number;
  min?: number;
  required?: boolean;
  testId: string;
  value: number | undefined;
  onCommit: (value: number | undefined) => unknown;
}) {
  const {t} = useUiStrings();
  const parseOptional = useChartNumberParse(min, max);
  const parse: CommitParse<number | undefined> = text => {
    const parsed = parseOptional(text);
    return required && parsed.ok && parsed.value === undefined ? {ok: false, error: t("chartEditor.numberInvalid")} : parsed;
  };
  const field = useCommitField({value, format: number => number === undefined ? "" : String(number), parse, commit: onCommit,
    failureMessage: t("inspector.commitFailed")});
  return <Field label={label} error={field.error}>
    <NumberInput {...field.inputProps} data-testid={testId} />
  </Field>;
}

export function ChartOptionalNumberField(props: {
  label: string;
  max?: number;
  min?: number;
  testId: string;
  value: number | undefined;
  onCommit: (value: number | undefined) => unknown;
}) {
  return <ChartNumberCommitField {...props} />;
}

export const chartOptionalText = {format: (value: string | undefined) => value ?? "", parse: (text: string) => ({ok: true as const, value: text.trim() || undefined})};

/** A live number format (picker plus custom code), as the pivot measure format: picking or committing a code applies it. */
export function ChartNumberFormatField({label, testId, value, settings, onCommit}: {
  label: string; testId: string; value: string | undefined; settings: NumberFormatSettings; onCommit(value: string | undefined): unknown;
}) {
  const {t} = useUiStrings();
  const field = useCommitField({value, ...chartOptionalText, commit: onCommit, failureMessage: t("inspector.commitFailed")});
  return <div role="group" aria-label={label} className="flex flex-col gap-1">
    <span aria-hidden="true" className="text-control font-medium text-fg-secondary">{label}</span>
    <NumberFormatField settings={settings} value={value} field={field} allowedOptionIds={NUMERIC_FORMAT_OPTION_IDS}
      pickerTestId={`${testId}-picker`} customTestId={testId}
      // A picked format commits through the field, so a rejection shows inline like a typed code's and can be retried.
      onSelect={format => {field.setText(format ?? ""); void field.commit();}} />
  </div>;
}

export function ChartValueAxisAdvancedOptions({
  axis,
  testIdPrefix,
  onUpdate,
  onCommit = onUpdate,
}: {
  axis: ChartAxisSpec | undefined;
  testIdPrefix: string;
  onUpdate: (patch: Partial<ChartAxisSpec>) => unknown;
  /** For the commit fields (number format, log base, crossing value); defaults to `onUpdate`. */
  onCommit?: (patch: Partial<ChartAxisSpec>) => unknown;
}) {
  const { t } = useUiStrings();
  const crossingMode = typeof axis?.crossesAt === "number"
    ? "custom"
    : axis?.crossesAt ?? "auto";

  return (
    <div className="flex flex-col gap-2">
      <ChartTextCommitField label={t("chartEditor.numberFormat")} testId={`${testIdPrefix}-number-format`} value={axis?.numberFormat}
        {...chartOptionalText} placeholder={t("chartEditor.automatic")} onCommit={numberFormat => onCommit({numberFormat})} />
      <ChartOptionToggle
        checked={axis?.logarithmic ?? false}
        label={t("chartEditor.logarithmicScale")}
        testId={`${testIdPrefix}-logarithmic`}
        onChange={(checked) => onUpdate({ logarithmic: checked })}
      />
      {axis?.logarithmic ? (
        <ChartOptionalNumberField
          label={t("chartEditor.logarithmBase")}
          min={1}
          testId={`${testIdPrefix}-log-base`}
          value={axis.logBase}
          onCommit={(logBase) => onCommit({ logBase })}
        />
      ) : null}
      <Field label={t("chartEditor.axisCrossing")}>
        <Select
          data-testid={`${testIdPrefix}-crossing-mode`}
          value={crossingMode}
          onChange={(event) => {
            const mode = event.target.value;
            onUpdate({
              crossesAt: mode === "custom"
                ? typeof axis?.crossesAt === "number"
                  ? axis.crossesAt
                  : axis?.logarithmic
                    ? axis.minimum && axis.minimum > 0 ? axis.minimum : 1
                    : 0
                : mode as "auto" | "maximum" | "minimum" | "zero",
            });
          }}
        >
          <option value="auto">{t("chartEditor.axisCrossing.auto")}</option>
          <option value="zero">{t("chartEditor.axisCrossing.zero")}</option>
          <option value="minimum">{t("chartEditor.axisCrossing.minimum")}</option>
          <option value="maximum">{t("chartEditor.axisCrossing.maximum")}</option>
          <option value="custom">{t("chartEditor.axisCrossing.custom")}</option>
        </Select>
      </Field>
      {crossingMode === "custom" ? (
        <ChartOptionalNumberField
          label={t("chartEditor.axisCrossingValue")}
          testId={`${testIdPrefix}-crossing-value`}
          value={typeof axis?.crossesAt === "number" ? axis.crossesAt : undefined}
          onCommit={(crossesAt) => onCommit({ crossesAt: crossesAt ?? "auto" })}
        />
      ) : null}
    </div>
  );
}

/** An inline expandable section (a disclosure, not a popup). */
export function ChartEditorDetails({
  children,
  label,
  testId,
}: {
  children: ReactNode;
  label: string;
  testId: string;
}) {
  return (
    <details
      className="group rounded-control border border-border bg-surface-muted"
      data-testid={testId}
    >
      <summary className="flex cursor-pointer list-none items-center justify-between px-2.5 py-2 text-control font-medium text-fg-secondary">
        <span>{label}</span>
        <span className="text-fg-muted transition-transform group-open:rotate-90">
          <ChevronRightIcon />
        </span>
      </summary>
      <div className="flex flex-col gap-2.5 border-t border-border px-2.5 py-2.5">
        {children}
      </div>
    </details>
  );
}

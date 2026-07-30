import {
  useCallback,
  useEffect,
  useRef,
  useState,
} from "react";
import type {
  SpreadsheetPivotTableFieldListReadModel,
  SpreadsheetPivotTableFieldCommand,
  SpreadsheetPivotTableFieldCommandErrorCode,
  SpreadsheetPivotTableFieldCommandResult,
} from "./spreadsheet-ui-session";
import {
  DISPLAY_FORMAT_PERCENT_VALUE,
  isCustomDisplayFormatValue,
} from "./spreadsheet-ui-session";
import { DisplayFormatPicker } from "./display-format-picker";
import type { MaybePromise } from "./maybe-promise";
import { useGridFocusReturn } from "./use-grid-focus-return";
import { useUiStrings, type UiMessageKey } from "./ui-i18n";

type SetMeasureSettingsCommand = Extract<
  SpreadsheetPivotTableFieldCommand,
  { kind: "setPivotTableMeasureSettings" }
>;
type ValueCalculation = SetMeasureSettingsCommand["valueCalculation"];

function isBaseItemValueCalculation(
  value: ValueCalculation,
): value is Extract<
  ValueCalculation,
  { kind: "differenceFrom" | "percentDifferenceFrom" }
> {
  return value.kind === "differenceFrom"
    || value.kind === "percentDifferenceFrom";
}

function isBaseFieldValueCalculation(
  value: ValueCalculation,
): value is Extract<
  ValueCalculation,
  {
    kind:
      | "differenceFrom"
      | "percentDifferenceFrom"
      | "runningTotal"
      | "percentRunningTotal"
      | "rankSmallestToLargest"
      | "rankLargestToSmallest";
  }
> {
  return isBaseItemValueCalculation(value)
    || value.kind === "runningTotal"
    || value.kind === "percentRunningTotal"
    || value.kind === "rankSmallestToLargest"
    || value.kind === "rankLargestToSmallest";
}

interface PivotTableValueFieldSettingsDialogProps {
  command: SetMeasureSettingsCommand;
  valueCalculationSettings: NonNullable<
    SpreadsheetPivotTableFieldListReadModel["areas"]["values"][number]["valueCalculation"]
  >;
  numberFormatSettings:
    SpreadsheetPivotTableFieldListReadModel["numberFormatSettings"];
  onClose(): void;
  onCommand(
    command: SetMeasureSettingsCommand,
  ): MaybePromise<SpreadsheetPivotTableFieldCommandResult>;
}

function errorCodeToMessageKey(
  code: SpreadsheetPivotTableFieldCommandErrorCode,
): UiMessageKey {
  return code === "invalidCaption"
    ? "pivotTable.error.invalidCaption"
    : code === "duplicateCaption"
      ? "pivotTable.error.duplicateCaption"
    : code === "invalidNumberFormat"
      ? "pivotTable.error.invalidNumberFormat"
    : "pivotTable.error.fieldUpdateFailed";
}

export function PivotTableValueFieldSettingsDialog({
  command,
  valueCalculationSettings,
  numberFormatSettings,
  onClose,
  onCommand,
}: PivotTableValueFieldSettingsDialogProps) {
  const { t } = useUiStrings();
  const returnFocusToGrid = useGridFocusReturn();
  const captionInputRef = useRef<HTMLInputElement>(null);
  const [caption, setCaption] = useState(command.caption);
  const [valueCalculation, setValueCalculation] = useState(
    command.valueCalculation,
  );
  const [baseItemKey, setBaseItemKey] = useState(
    valueCalculationSettings.selectedBaseItemKey,
  );
  const [displayFormat, setDisplayFormat] = useState(
    command.displayFormat,
  );
  const [customFormatOpen, setCustomFormatOpen] = useState(
    isCustomDisplayFormatValue(
      command.displayFormat,
      numberFormatSettings.currencySymbol,
      numberFormatSettings.locale,
      numberFormatSettings.dateOrderPreference,
    ),
  );
  const [errorCode, setErrorCode] =
    useState<SpreadsheetPivotTableFieldCommandErrorCode | null>(null);

  const closeDialog = useCallback(() => {
    onClose();
    returnFocusToGrid();
  }, [onClose, returnFocusToGrid]);

  useEffect(() => {
    captionInputRef.current?.select();
  }, []);

  useEffect(() => {
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key !== "Escape") return;
      event.preventDefault();
      closeDialog();
    };
    document.addEventListener("keydown", handleKeyDown);
    return () => document.removeEventListener("keydown", handleKeyDown);
  }, [closeDialog]);

  const submit = async () => {
    const result = await onCommand({
      ...command,
      caption,
      displayFormat: displayFormat?.trim() || undefined,
      valueCalculation,
    });
    if (result.ok) {
      closeDialog();
      return;
    }
    setErrorCode(result.code);
  };
  const selectedBaseField = isBaseFieldValueCalculation(valueCalculation)
    ? valueCalculationSettings.baseFields.find(
        (field) => field.fieldId === valueCalculation.baseFieldId,
      )
    : undefined;

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-black/25 p-4"
      onMouseDown={(event) => {
        if (event.target === event.currentTarget) closeDialog();
      }}
    >
      <form
        role="dialog"
        aria-modal="true"
        aria-label={t("pivotTable.valueFieldSettings")}
        data-testid="pivot-table-value-field-settings-dialog"
        className="w-full max-w-[400px] rounded-2xl border border-gray-200 bg-white p-5 shadow-[0_24px_64px_rgba(15,23,42,0.24)]"
        onSubmit={(event) => {
          event.preventDefault();
          submit();
        }}
      >
        <h2 className="text-[18px] font-semibold text-gray-900">
          {t("pivotTable.valueFieldSettings")}
        </h2>
        <p className="mt-1 text-[12px] leading-5 text-gray-500">
          {t("pivotTable.valueFieldSettingsDescription")}
        </p>

        <label className="mt-4 block">
          <span className="text-[11px] font-semibold uppercase tracking-wide text-gray-500">
            {t("pivotTable.customName")}
          </span>
          <input
            ref={captionInputRef}
            type="text"
            aria-label={t("pivotTable.customName")}
            data-testid="pivot-table-measure-caption-input"
            value={caption}
            maxLength={255}
            className="mt-1.5 h-9 w-full rounded-lg border border-gray-200 bg-white px-2.5 text-[12px] text-gray-800 outline-none focus:border-green-700"
            onChange={(event) => {
              setCaption(event.currentTarget.value);
              setErrorCode(null);
            }}
          />
        </label>

        <label className="mt-4 block">
          <span className="text-[11px] font-semibold uppercase tracking-wide text-gray-500">
            {t("pivotTable.showValuesAs")}
          </span>
          <select
            aria-label={t("pivotTable.showValuesAs")}
            data-testid="pivot-table-show-values-as"
            value={valueCalculation.kind}
            className="mt-1.5 h-9 w-full rounded-lg border border-gray-200 bg-white px-2.5 text-[12px] text-gray-800 outline-none focus:border-green-700"
            onChange={(event) => {
              const value = event.currentTarget.value;
              const nextKind = value === "percentOfGrandTotal"
                  || value === "percentOfRowTotal"
                  || value === "percentOfColumnTotal"
                  || value === "percentOfParentRowTotal"
                  || value === "percentOfParentColumnTotal"
                  || value === "percentDifferenceFrom"
                  || value === "runningTotal"
                  || value === "percentRunningTotal"
                  || value === "rankSmallestToLargest"
                  || value === "rankLargestToSmallest"
                ? value
                : value === "differenceFrom"
                  ? value
                  : "normal";
              if (
                nextKind === "differenceFrom"
                || nextKind === "percentDifferenceFrom"
                || nextKind === "runningTotal"
                || nextKind === "percentRunningTotal"
                || nextKind === "rankSmallestToLargest"
                || nextKind === "rankLargestToSmallest"
              ) {
                const baseFieldId =
                  valueCalculationSettings.baseFields[0]?.fieldId;
                if (!baseFieldId) return;
                if (
                  nextKind === "runningTotal"
                  || nextKind === "percentRunningTotal"
                  || nextKind === "rankSmallestToLargest"
                  || nextKind === "rankLargestToSmallest"
                ) {
                  setValueCalculation({ kind: nextKind, baseFieldId });
                } else {
                  setValueCalculation({
                    kind: nextKind,
                    baseFieldId,
                    baseItem: { kind: "previous" },
                  });
                  setBaseItemKey("previous");
                }
              } else {
                setValueCalculation({ kind: nextKind });
              }
              if (
                nextKind.startsWith("percent")
                && !displayFormat
              ) {
                setDisplayFormat(DISPLAY_FORMAT_PERCENT_VALUE);
                setCustomFormatOpen(false);
              }
              setErrorCode(null);
            }}
          >
            <option value="normal">
              {t("pivotTable.showValuesAs.normal")}
            </option>
            <option value="percentOfGrandTotal">
              {t("pivotTable.showValuesAs.percentOfGrandTotal")}
            </option>
            <option value="percentOfRowTotal">
              {t("pivotTable.showValuesAs.percentOfRowTotal")}
            </option>
            <option value="percentOfColumnTotal">
              {t("pivotTable.showValuesAs.percentOfColumnTotal")}
            </option>
            <option value="percentOfParentRowTotal">
              {t("pivotTable.showValuesAs.percentOfParentRowTotal")}
            </option>
            <option value="percentOfParentColumnTotal">
              {t("pivotTable.showValuesAs.percentOfParentColumnTotal")}
            </option>
            <option
              value="differenceFrom"
              disabled={valueCalculationSettings.baseFields.length === 0}
            >
              {t("pivotTable.showValuesAs.differenceFrom")}
            </option>
            <option
              value="percentDifferenceFrom"
              disabled={valueCalculationSettings.baseFields.length === 0}
            >
              {t("pivotTable.showValuesAs.percentDifferenceFrom")}
            </option>
            <option
              value="runningTotal"
              disabled={valueCalculationSettings.baseFields.length === 0}
            >
              {t("pivotTable.showValuesAs.runningTotal")}
            </option>
            <option
              value="percentRunningTotal"
              disabled={valueCalculationSettings.baseFields.length === 0}
            >
              {t("pivotTable.showValuesAs.percentRunningTotal")}
            </option>
            <option
              value="rankSmallestToLargest"
              disabled={valueCalculationSettings.baseFields.length === 0}
            >
              {t("pivotTable.showValuesAs.rankSmallestToLargest")}
            </option>
            <option
              value="rankLargestToSmallest"
              disabled={valueCalculationSettings.baseFields.length === 0}
            >
              {t("pivotTable.showValuesAs.rankLargestToSmallest")}
            </option>
          </select>
        </label>

        {isBaseFieldValueCalculation(valueCalculation) ? (
          <div className={`mt-4 grid gap-3 ${
            isBaseItemValueCalculation(valueCalculation)
              ? "grid-cols-2"
              : "grid-cols-1"
          }`}>
            <label className="block">
              <span className="text-[11px] font-semibold uppercase tracking-wide text-gray-500">
                {t("pivotTable.baseField")}
              </span>
              <select
                aria-label={t("pivotTable.baseField")}
                data-testid="pivot-table-value-calculation-base-field"
                value={valueCalculation.baseFieldId}
                className="mt-1.5 h-9 w-full rounded-lg border border-gray-200 bg-white px-2.5 text-[12px] text-gray-800 outline-none focus:border-green-700"
                onChange={(event) => {
                  const baseFieldId = event.currentTarget.value;
                  if (isBaseItemValueCalculation(valueCalculation)) {
                    setValueCalculation({
                      kind: valueCalculation.kind,
                      baseFieldId,
                      baseItem: { kind: "previous" },
                    });
                    setBaseItemKey("previous");
                  } else {
                    setValueCalculation({
                      kind: valueCalculation.kind,
                      baseFieldId,
                    });
                  }
                  setErrorCode(null);
                }}
              >
                {valueCalculationSettings.baseFields.map((field) => (
                  <option key={field.fieldId} value={field.fieldId}>
                    {field.label}
                  </option>
                ))}
              </select>
            </label>
            {isBaseItemValueCalculation(valueCalculation) ? (
              <label className="block">
                <span className="text-[11px] font-semibold uppercase tracking-wide text-gray-500">
                  {t("pivotTable.baseItem")}
                </span>
                <select
                  aria-label={t("pivotTable.baseItem")}
                  data-testid="pivot-table-value-calculation-base-item"
                  value={baseItemKey}
                  className="mt-1.5 h-9 w-full rounded-lg border border-gray-200 bg-white px-2.5 text-[12px] text-gray-800 outline-none focus:border-green-700"
                  onChange={(event) => {
                    const nextKey = event.currentTarget.value;
                    setBaseItemKey(nextKey);
                    const baseItem = nextKey === "previous"
                      ? { kind: "previous" as const }
                      : nextKey === "next"
                        ? { kind: "next" as const }
                        : {
                            kind: "item" as const,
                            value: selectedBaseField?.items.find(
                              (item) => item.key === nextKey,
                            )?.value ?? null,
                          };
                    setValueCalculation({
                      ...valueCalculation,
                      baseItem,
                    });
                    setErrorCode(null);
                  }}
                >
                  <option value="previous">
                    {t("pivotTable.baseItem.previous")}
                  </option>
                  <option value="next">
                    {t("pivotTable.baseItem.next")}
                  </option>
                  {selectedBaseField?.items.map((item) => (
                    <option key={item.key} value={item.key}>
                      {item.label || t("pivotTable.baseItem.blank")}
                    </option>
                  ))}
                </select>
              </label>
            ) : null}
          </div>
        ) : null}

        <div className="mt-4">
          <span className="text-[11px] font-semibold uppercase tracking-wide text-gray-500">
            {t("toolbar.numberFormat")}
          </span>
          <DisplayFormatPicker
            value={displayFormat}
            currencySymbol={numberFormatSettings.currencySymbol}
            locale={numberFormatSettings.locale}
            functionLanguage={numberFormatSettings.functionLanguage}
            dateOrderPreference={numberFormatSettings.dateOrderPreference}
            decimalSeparator={numberFormatSettings.decimalSeparator}
            thousandsSeparator={numberFormatSettings.thousandsSeparator}
            includeCustom
            allowedOptionIds={[
              "automatic",
              "number",
              "percent",
              "scientific",
              "currency",
              "currency-rounded",
              "custom-format",
            ]}
            rootClassName="mt-1.5 w-full"
            buttonClassName="w-full justify-between px-2.5"
            testId="pivot-table-measure-display-format-button"
            onChange={(nextDisplayFormat) => {
              setDisplayFormat(nextDisplayFormat);
              setCustomFormatOpen(false);
              setErrorCode(null);
            }}
            onCustomFormat={() => {
              setCustomFormatOpen(true);
              setErrorCode(null);
            }}
          />
          {customFormatOpen ? (
            <label className="mt-2 block">
              <span className="sr-only">
                {t("toolbar.customFormat.formatPattern")}
              </span>
              <input
                type="text"
                aria-label={t("toolbar.customFormat.formatPattern")}
                data-testid="pivot-table-measure-custom-format-input"
                value={displayFormat ?? ""}
                maxLength={255}
                placeholder="#,##0.00"
                className="h-9 w-full rounded-lg border border-gray-200 bg-white px-2.5 font-mono text-[12px] text-gray-800 outline-none focus:border-green-700"
                onChange={(event) => {
                  setDisplayFormat(event.currentTarget.value);
                  setErrorCode(null);
                }}
              />
            </label>
          ) : null}
        </div>

        {errorCode ? (
          <p
            role="alert"
            className="mt-3 rounded-lg bg-red-50 px-3 py-2 text-[12px] text-red-700"
          >
            {t(errorCodeToMessageKey(errorCode))}
          </p>
        ) : null}

        <div className="mt-5 flex justify-end gap-2">
          <button
            type="button"
            className="rounded-lg bg-gray-100 px-4 py-2 text-[13px] text-gray-800 hover:bg-gray-200"
            onClick={closeDialog}
          >
            {t("pivotTable.cancel")}
          </button>
          <button
            type="submit"
            data-testid="pivot-table-measure-caption-submit"
            className="rounded-lg bg-green-700 px-5 py-2 text-[13px] font-medium text-white hover:bg-green-800"
          >
            {t("pivotTable.save")}
          </button>
        </div>
      </form>
    </div>
  );
}

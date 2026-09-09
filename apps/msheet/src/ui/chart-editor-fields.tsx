import type {
  KeyboardEvent as ReactKeyboardEvent,
  ReactNode,
} from "react";
import type { ChartAxisSpec } from "./spreadsheet-ui-session";
import { ChevronRightIcon } from "./icons";
import {useChartEditorUiStrings} from "./chart-editor-ui-language";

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
  return (
    <label className="flex items-center justify-between gap-3 text-[13px] text-gray-800">
      <span>{label}</span>
      <input
        type="checkbox"
        className="h-4 w-4 rounded border-gray-300 text-blue-600 focus:ring-blue-600"
        data-testid={testId}
        checked={checked}
        onChange={(event) => onChange(event.target.checked)}
      />
    </label>
  );
}

export function ChartValueAxisAdvancedOptions({
  axis,
  testIdPrefix,
  onUpdate,
}: {
  axis: ChartAxisSpec | undefined;
  testIdPrefix: string;
  onUpdate: (patch: Partial<ChartAxisSpec>) => void;
}) {
  const { t } = useChartEditorUiStrings();
  const crossingMode = typeof axis?.crossesAt === "number"
    ? "custom"
    : axis?.crossesAt ?? "auto";

  return (
    <div className="flex flex-col gap-2">
      <label className="flex flex-col gap-1">
        <span className="text-[11px] font-medium text-gray-600">
          {t("chartEditor.numberFormat")}
        </span>
        <input
          type="text"
          className="h-8 rounded-md border border-gray-300 bg-white px-2 text-[12px] text-gray-900 outline-none focus:border-blue-600 focus:ring-2 focus:ring-blue-600/20"
          data-testid={`${testIdPrefix}-number-format`}
          defaultValue={axis?.numberFormat ?? ""}
          key={axis?.numberFormat ?? "automatic"}
          placeholder={t("chartEditor.automatic")}
          onBlur={(event) => onUpdate({
            numberFormat: event.target.value.trim() || undefined,
          })}
          onKeyDown={(event: ReactKeyboardEvent<HTMLInputElement>) => {
            if (event.key === "Enter") event.currentTarget.blur();
          }}
        />
      </label>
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
          onCommit={(logBase) => onUpdate({ logBase })}
        />
      ) : null}
      <label className="flex min-w-0 flex-col gap-1">
        <span className="truncate text-[11px] font-medium text-gray-600">
          {t("chartEditor.axisCrossing")}
        </span>
        <select
          className="h-8 min-w-0 rounded-md border border-gray-300 bg-white px-2 text-[12px] text-gray-900 outline-none focus:border-blue-600 focus:ring-2 focus:ring-blue-600/20"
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
        </select>
      </label>
      {crossingMode === "custom" ? (
        <ChartOptionalNumberField
          label={t("chartEditor.axisCrossingValue")}
          min={axis?.logarithmic ? Number.MIN_VALUE : undefined}
          testId={`${testIdPrefix}-crossing-value`}
          value={typeof axis?.crossesAt === "number" ? axis.crossesAt : undefined}
          onCommit={(crossesAt) => onUpdate({ crossesAt: crossesAt ?? "auto" })}
        />
      ) : null}
    </div>
  );
}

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
      className="group rounded-md border border-gray-200 bg-gray-50"
      data-testid={testId}
    >
      <summary className="flex cursor-pointer list-none items-center justify-between px-2.5 py-2 text-[12px] font-medium text-gray-700">
        <span>{label}</span>
        <span className="text-gray-500 transition-transform group-open:rotate-90">
          <ChevronRightIcon />
        </span>
      </summary>
      <div className="flex flex-col gap-2.5 border-t border-gray-200 px-2.5 py-2.5">
        {children}
      </div>
    </details>
  );
}

export function ChartOptionalNumberField({
  label,
  max,
  min,
  testId,
  value,
  onCommit,
}: {
  label: string;
  max?: number;
  min?: number;
  testId: string;
  value: number | undefined;
  onCommit: (value: number | undefined) => void;
}) {
  const commit = (input: HTMLInputElement) => {
    const text = input.value.trim();
    if (!text) {
      onCommit(undefined);
      return;
    }
    const next = Number(text);
    if (!Number.isFinite(next)) {
      input.value = value === undefined ? "" : String(value);
      return;
    }
    onCommit(next);
  };

  return (
    <label className="flex min-w-0 flex-col gap-1">
      <span className="truncate text-[11px] font-medium text-gray-600">{label}</span>
      <input
        key={value ?? "automatic"}
        type="number"
        className="h-8 min-w-0 rounded-md border border-gray-300 bg-white px-2 text-[12px] text-gray-900 outline-none focus:border-blue-600 focus:ring-2 focus:ring-blue-600/20"
        data-testid={testId}
        defaultValue={value}
        max={max}
        min={min}
        step="any"
        onBlur={(event) => commit(event.currentTarget)}
        onKeyDown={(event: ReactKeyboardEvent<HTMLInputElement>) => {
          if (event.key === "Enter") event.currentTarget.blur();
        }}
      />
    </label>
  );
}

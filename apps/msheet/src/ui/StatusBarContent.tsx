import { useRef, useState } from "react";
import { formatCellValue } from "./spreadsheet-ui-session";
import type { SpreadsheetSettings, SpreadsheetStatusBarReadModel } from "./spreadsheet-ui-session";
import type { getUiStrings } from "./ui-messages";
import { useDismissibleLayer } from "./use-dismissible-layer";
import {
  getMenuItemClass,
  handleMenuKeyboardNavigation,
  MENU_SURFACE_CLASS,
  MenuSeparator,
} from "./menu-primitives";
import {
  MAX_SPREADSHEET_ZOOM,
  MIN_SPREADSHEET_ZOOM,
  stepSpreadsheetZoom,
} from "./spreadsheet-zoom";
import {
  loadStatusBarPreferences,
  saveStatusBarPreferences,
  STATUS_BAR_SUMMARY_KEYS,
  type StatusBarPreferences,
  type StatusBarSummaryKey,
} from "./status-bar-preferences";

function formatStatusNumber(
  value: number | null,
  model: StatusBarUiModel,
  useSourceDisplayFormat: boolean,
): string {
  if (value === null) return "—";
  if (useSourceDisplayFormat && model.selection?.displayFormat) {
    return formatCellValue(
      {
        input: String(value),
        value: { kind: "number", value },
        format: { displayFormat: model.selection.displayFormat },
      },
      model.locale,
      model.dateOrderPreference,
      model.decimalSeparator,
      model.thousandsSeparator,
      model.functionLanguage,
    );
  }
  return new Intl.NumberFormat(model.locale, {
    maximumFractionDigits: 10,
  }).format(value);
}

export interface StatusBarUiModel extends SpreadsheetStatusBarReadModel,
  Pick<SpreadsheetSettings, "dateOrderPreference" | "decimalSeparator" | "functionLanguage" | "locale" | "thousandsSeparator"> {}

interface StatusBarContentProps {
  model: StatusBarUiModel;
  t: ReturnType<typeof getUiStrings>["t"];
  onZoomChange: (zoom: number) => void;
  zoom: number;
}

export function StatusBarContent({ onZoomChange, zoom, model, t }: StatusBarContentProps) {
  const selection = model.selection;
  const [preferences, setPreferences] = useState(loadStatusBarPreferences);
  const [pickerOpen, setPickerOpen] = useState(false);
  const pickerRef = useRef<HTMLDivElement>(null);
  const pickerTriggerRef = useRef<HTMLButtonElement>(null);

  useDismissibleLayer({
    open: pickerOpen,
    rootRef: pickerRef,
    setOpen: setPickerOpen,
    restoreFocusRef: pickerTriggerRef,
  });

  const updatePreferences = (
    update: (current: StatusBarPreferences) => StatusBarPreferences,
  ) => {
    setPreferences((current) => {
      const next = update(current);
      saveStatusBarPreferences(next);
      return next;
    });
  };

  const setPrimarySummary = (primarySummary: StatusBarSummaryKey) => {
    updatePreferences((current) => ({
      primarySummary,
      visibleSummaries: current.visibleSummaries.includes(primarySummary)
        ? current.visibleSummaries
        : [...current.visibleSummaries, primarySummary],
    }));
    setPickerOpen(false);
  };

  const toggleSummaryVisibility = (key: StatusBarSummaryKey) => {
    updatePreferences((current) => {
      if (!current.visibleSummaries.includes(key)) {
        return {
          ...current,
          visibleSummaries: STATUS_BAR_SUMMARY_KEYS.filter((candidate) => (
            candidate === key || current.visibleSummaries.includes(candidate)
          )),
        };
      }
      if (current.visibleSummaries.length === 1) return current;
      const visibleSummaries = current.visibleSummaries.filter((candidate) => candidate !== key);
      return {
        primarySummary: current.primarySummary === key
          ? visibleSummaries[0] ?? current.primarySummary
          : current.primarySummary,
        visibleSummaries,
      };
    });
  };

  const summaries = selection ? [
    { key: "countNonBlank" as const, label: t("status.countNonBlank"), value: selection.countNonBlank, useSourceDisplayFormat: false },
    { key: "countNumbers" as const, label: t("status.countNumbers"), value: selection.countNumbers, useSourceDisplayFormat: false },
    { key: "sum" as const, label: t("status.sum"), value: selection.sum, useSourceDisplayFormat: true },
    { key: "average" as const, label: t("status.average"), value: selection.average, useSourceDisplayFormat: true },
    { key: "minimum" as const, label: t("status.minimum"), value: selection.minimum, useSourceDisplayFormat: true },
    { key: "maximum" as const, label: t("status.maximum"), value: selection.maximum, useSourceDisplayFormat: true },
  ] : [];
  const preferredPrimary = summaries.find(({ key }) => key === preferences.primarySummary);
  const primarySummary = preferredPrimary && preferredPrimary.value !== null
    ? preferredPrimary
    : summaries.find(({ key }) => key === "countNonBlank");
  const visibleSummaries = summaries.filter(({ key, value }) => (
    key !== primarySummary?.key
    && value !== null
    && preferences.visibleSummaries.includes(key)
  ));

  return (
    <div
      className="flex h-7 shrink-0 items-center justify-between gap-3 border-t border-gray-200 bg-gray-50 px-3 text-[11px] text-gray-600"
      data-testid="status-bar"
    >
      <span className="shrink-0 font-medium text-gray-500" role="status" aria-live="polite">
        {model.limitReached
          ? t("status.selectionTooLarge")
          : model.mode === "edit" ? t("status.edit") : t("status.ready")}
      </span>
      <div className="ml-auto flex min-w-0 items-center gap-3">
        {primarySummary ? (
          <div className="relative flex min-w-0 items-center gap-3 tabular-nums">
            {visibleSummaries.length > 0 ? (
              <div className="hidden min-w-0 items-center gap-4 sm:flex">
                {visibleSummaries.map((summary) => (
                  <span
                    key={summary.key}
                    className={summary.key === "average" ? "hidden md:inline" : "whitespace-nowrap"}
                    data-status-summary={summary.key}
                  >
                    {summary.label}: {formatStatusNumber(
                      summary.value,
                      model,
                      summary.useSourceDisplayFormat,
                    )}
                  </span>
                ))}
              </div>
            ) : null}
            <button
              ref={pickerTriggerRef}
              type="button"
              className="max-w-[150px] shrink-0 truncate rounded px-1.5 py-0.5 font-medium text-gray-700 hover:bg-gray-200 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-green-600/30"
              data-status-summary={primarySummary.key}
              data-testid="status-primary-summary"
              aria-label={`${t("status.calculationPicker")}: ${primarySummary.label}`}
              aria-haspopup="menu"
              aria-expanded={pickerOpen}
              onPointerDown={(event) => event.stopPropagation()}
              onClick={(event) => {
                event.stopPropagation();
                setPickerOpen((open) => !open);
                requestAnimationFrame(() => pickerRef.current?.querySelector<HTMLButtonElement>("button")?.focus());
              }}
            >
              {primarySummary.label}: {formatStatusNumber(
                primarySummary.value,
                model,
                primarySummary.useSourceDisplayFormat,
              )}
            </button>
            {pickerOpen ? (
              <div
                ref={pickerRef}
                role="menu"
                aria-label={t("status.calculationPicker")}
                className={`absolute bottom-full right-0 z-[110] mb-1 w-[250px] ${MENU_SURFACE_CLASS}`}
                data-testid="status-calculation-picker"
                onPointerDown={(event) => event.stopPropagation()}
                onKeyDown={handleMenuKeyboardNavigation}
              >
                <div className="px-2.5 py-1 text-[10px] font-semibold uppercase tracking-wide text-gray-400">
                  {t("status.primaryCalculation")}
                </div>
                {summaries.map((summary) => (
                  <button
                    key={`primary-${summary.key}`}
                    type="button"
                    role="menuitemradio"
                    aria-checked={preferences.primarySummary === summary.key}
                    aria-label={`${summary.label}: ${formatStatusNumber(
                      summary.value,
                      model,
                      summary.useSourceDisplayFormat,
                    )}`}
                    className={getMenuItemClass()}
                    onClick={() => setPrimarySummary(summary.key)}
                  >
                    <span className="w-3 text-green-700" aria-hidden>
                      {preferences.primarySummary === summary.key ? "●" : ""}
                    </span>
                    <span>{summary.label}</span>
                    <span className="ml-auto tabular-nums text-gray-500">
                      {summary.value === null ? "—" : formatStatusNumber(
                        summary.value,
                        model,
                        summary.useSourceDisplayFormat,
                      )}
                    </span>
                  </button>
                ))}
                <MenuSeparator />
                <div className="px-2.5 py-1 text-[10px] font-semibold uppercase tracking-wide text-gray-400">
                  {t("status.shownSummaries")}
                </div>
                {summaries.map((summary) => {
                  const checked = preferences.visibleSummaries.includes(summary.key);
                  return (
                    <button
                      key={`visible-${summary.key}`}
                      type="button"
                      role="menuitemcheckbox"
                      aria-checked={checked}
                      className={getMenuItemClass({
                        disabled: checked && preferences.visibleSummaries.length === 1,
                      })}
                      disabled={checked && preferences.visibleSummaries.length === 1}
                      onClick={() => toggleSummaryVisibility(summary.key)}
                    >
                      <span className="w-3 text-green-700" aria-hidden>{checked ? "✓" : ""}</span>
                      <span>{summary.label}</span>
                    </button>
                  );
                })}
              </div>
            ) : null}
          </div>
        ) : null}
        <div
          className="flex shrink-0 items-center gap-0.5 border-l border-gray-300 pl-2"
          aria-label={t("status.zoomControls")}
          role="group"
        >
          <button
            type="button"
            className="flex h-5 w-5 items-center justify-center rounded text-[15px] leading-none text-gray-600 hover:bg-gray-200 disabled:text-gray-300"
            aria-label={t("status.zoomOut")}
            disabled={zoom <= MIN_SPREADSHEET_ZOOM}
            onClick={() => onZoomChange(stepSpreadsheetZoom(zoom, -1))}
          >
            −
          </button>
          <button
            type="button"
            className="min-w-[44px] rounded px-1 py-0.5 text-center tabular-nums hover:bg-gray-200"
            aria-label={t("status.resetZoom")}
            title={t("status.resetZoom")}
            onClick={() => onZoomChange(100)}
          >
            {zoom}%
          </button>
          <input
            type="range"
            className="hidden h-1 w-20 accent-blue-600 lg:block"
            aria-label={t("status.zoomSlider")}
            min={MIN_SPREADSHEET_ZOOM}
            max={MAX_SPREADSHEET_ZOOM}
            step={10}
            value={zoom}
            onChange={(event) => onZoomChange(Number(event.target.value))}
          />
          <button
            type="button"
            className="flex h-5 w-5 items-center justify-center rounded text-[15px] leading-none text-gray-600 hover:bg-gray-200 disabled:text-gray-300"
            aria-label={t("status.zoomIn")}
            disabled={zoom >= MAX_SPREADSHEET_ZOOM}
            onClick={() => onZoomChange(stepSpreadsheetZoom(zoom, 1))}
          >
            +
          </button>
        </div>
      </div>
    </div>
  );
}

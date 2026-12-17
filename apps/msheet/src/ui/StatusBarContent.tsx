import { useLayoutEffect, useRef, useState } from "react";
import {usePointerGesture} from "./kit/use-pointer-gesture";
import { formatCellValue } from "./spreadsheet-ui-session";
import type { SpreadsheetSettings, SpreadsheetStatusBarReadModel } from "./spreadsheet-ui-session";
import type { getUiStrings } from "./ui-messages";
import { MenuGroup, MenuItem } from "./kit/Menu";
import { PopoverMenu } from "./kit/PopoverMenu";
import { AddIcon, CheckIcon, MinusIcon } from "./icons";
import {WORKSHEET_ZOOM_MIN, WORKSHEET_ZOOM_MAX, WORKSHEET_ZOOM_DEFAULT} from "./spreadsheet-ui-session";

import {
  loadStatusBarPreferences,
  saveStatusBarPreferences,
  STATUS_BAR_SUMMARY_KEYS,
  type StatusBarPreferences,
  type StatusBarSummaryKey,
} from "./status-bar-preferences";

// Equal slider halves give 100% the centre, matching Excel's zoom control.
const SLIDER_MIDPOINT = 300;
const zoomToSlider = (zoom: number) => zoom <= WORKSHEET_ZOOM_DEFAULT
  ? (zoom - WORKSHEET_ZOOM_MIN) / (WORKSHEET_ZOOM_DEFAULT - WORKSHEET_ZOOM_MIN) * SLIDER_MIDPOINT
  : SLIDER_MIDPOINT + (zoom - WORKSHEET_ZOOM_DEFAULT) / (WORKSHEET_ZOOM_MAX - WORKSHEET_ZOOM_DEFAULT) * SLIDER_MIDPOINT;
const sliderToZoom = (value: number) => Math.round(value <= SLIDER_MIDPOINT
  ? WORKSHEET_ZOOM_MIN + value / SLIDER_MIDPOINT * (WORKSHEET_ZOOM_DEFAULT - WORKSHEET_ZOOM_MIN)
  : WORKSHEET_ZOOM_DEFAULT + (value - SLIDER_MIDPOINT) / SLIDER_MIDPOINT * (WORKSHEET_ZOOM_MAX - WORKSHEET_ZOOM_DEFAULT));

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
  sheetId: string;
  model: StatusBarUiModel;
  t: ReturnType<typeof getUiStrings>["t"];
  onZoomChange: (zoom: number) => void;
  zoom: number;
  zoomIn: ((returnFocus?: boolean) => void) | null;
  zoomOut: ((returnFocus?: boolean) => void) | null;
  resetZoom: (() => void) | null;
}

export function StatusBarContent({ sheetId, onZoomChange, zoom, zoomIn, zoomOut, resetZoom, model, t }: StatusBarContentProps) {
  const [draft, setDraft] = useState<{sheetId: string; zoom: number} | null>(null);
  const drag = useRef<{zoom: number} | null>(null);
  const shownZoom = draft?.sheetId === sheetId ? draft.zoom : zoom;
  const finishDrag = () => {
    const pending = drag.current;
    drag.current = null; setDraft(null);
    if (pending) onZoomChange(pending.zoom);
  };
  const gesture = usePointerGesture({onEnd: finishDrag, onCancel: () => {drag.current = null; setDraft(null);}}, {stopEscapePropagation: true});
  useLayoutEffect(() => {gesture.cancel();}, [sheetId, gesture]);
  const selection = model.selection;
  const [preferences, setPreferences] = useState(loadStatusBarPreferences);
  const [pickerOpen, setPickerOpen] = useState(false);
  const pickerTriggerRef = useRef<HTMLButtonElement>(null);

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
      className="flex h-7 shrink-0 items-center justify-between gap-3 border-t border-border bg-surface-muted px-3 text-caption text-fg-secondary"
      data-testid="status-bar"
    >
      <span className="shrink-0 font-medium text-fg-muted" role="status" aria-live="polite">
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
              className="max-w-[150px] shrink-0 truncate rounded px-1.5 py-0.5 font-medium text-fg-secondary hover:bg-surface-active focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-focus/30"
              data-status-summary={primarySummary.key}
              data-testid="status-primary-summary"
              aria-label={`${t("status.calculationPicker")}: ${primarySummary.label}`}
              aria-haspopup="menu"
              aria-expanded={pickerOpen}
              onPointerDown={(event) => event.stopPropagation()}
              onClick={(event) => {
                event.stopPropagation();
                setPickerOpen((open) => !open);
              }}
            >
              {primarySummary.label}: {formatStatusNumber(
                primarySummary.value,
                model,
                primarySummary.useSourceDisplayFormat,
              )}
            </button>
            <PopoverMenu open={pickerOpen} anchorRef={pickerTriggerRef} onClose={() => setPickerOpen(false)} side="top" align="end" initialFocus="first"
              label={t("status.calculationPicker")} testId="status-calculation-picker" popoverClassName="w-62.5" onPointerDown={(event) => event.stopPropagation()}>
              <MenuGroup label={t("status.primaryCalculation")}>
                <div aria-hidden className="px-2.5 py-1 text-caption font-semibold uppercase tracking-wide text-fg-muted">{t("status.primaryCalculation")}</div>
                {summaries.map((summary) => (
                  <MenuItem
                    key={`primary-${summary.key}`}
                    role="menuitemradio"
                    checked={preferences.primarySummary === summary.key}
                    aria-label={`${summary.label}: ${formatStatusNumber(summary.value, model, summary.useSourceDisplayFormat)}`}
                    icon={preferences.primarySummary === summary.key ? <CheckIcon /> : null}
                    onClick={() => setPrimarySummary(summary.key)}
                  >
                    <span>{summary.label}</span>
                    <span className="ml-auto tabular-nums text-fg-muted">
                      {summary.value === null ? "—" : formatStatusNumber(summary.value, model, summary.useSourceDisplayFormat)}
                    </span>
                  </MenuItem>
                ))}
              </MenuGroup>
              <MenuGroup label={t("status.shownSummaries")} separated>
                <div aria-hidden className="px-2.5 py-1 text-caption font-semibold uppercase tracking-wide text-fg-muted">{t("status.shownSummaries")}</div>
                {summaries.map((summary) => {
                  const checked = preferences.visibleSummaries.includes(summary.key);
                  return (
                    <MenuItem
                      key={`visible-${summary.key}`}
                      role="menuitemcheckbox"
                      checked={checked}
                      disabled={checked && preferences.visibleSummaries.length === 1}
                      icon={checked ? <CheckIcon /> : null}
                      // Toggling a shown summary keeps the picker open for the next toggle.
                      onClick={(event) => {event.preventDefault(); toggleSummaryVisibility(summary.key);}}
                    >
                      <span>{summary.label}</span>
                    </MenuItem>
                  );
                })}
              </MenuGroup>
            </PopoverMenu>
          </div>
        ) : null}
        <div
          className="flex shrink-0 items-center gap-0.5 border-l border-border-strong pl-2"
          aria-label={t("status.zoomControls")}
          role="group"
        >
          <button
            type="button"
            className="flex h-5 w-5 items-center justify-center rounded text-heading leading-none text-fg-secondary hover:bg-surface-active disabled:text-fg-disabled"
            aria-label={t("status.zoomOut")}
            title={t("status.zoomOut")}
            disabled={!zoomOut}
            onClick={() => zoomOut?.()}
          >
            <MinusIcon />
          </button>
          <button
            type="button"
            className="min-w-[44px] rounded px-1 py-0.5 text-center tabular-nums hover:bg-surface-active"
            aria-label={t("status.resetZoom")}
            title={t("status.resetZoom")}
            disabled={!resetZoom}
            onClick={() => resetZoom?.()}
          >
            {shownZoom}%
          </button>
          <input
            type="range"
            className="hidden h-1 w-20 accent-accent lg:block"
            aria-label={t("status.zoomSlider")}
            min={0}
            max={SLIDER_MIDPOINT * 2}
            step={1}
            aria-valuemin={WORKSHEET_ZOOM_MIN}
            aria-valuemax={WORKSHEET_ZOOM_MAX}
            aria-valuenow={shownZoom}
            aria-valuetext={`${shownZoom}%`}
            value={zoomToSlider(shownZoom)}
            onPointerDown={event => {
              if (event.button !== 0) return;
              if (gesture.begin(event.nativeEvent, event.currentTarget)) drag.current = {zoom};
            }}
            onChange={event => {
              const value = sliderToZoom(Number(event.target.value));
              if (drag.current) {drag.current.zoom = value; setDraft({sheetId, zoom: value});}
              else onZoomChange(value);
            }}
            onKeyDown={event => {
              const direction = event.key === "ArrowRight" || event.key === "ArrowUp" ? 1
                : event.key === "ArrowLeft" || event.key === "ArrowDown" ? -1 : 0;
              if (!direction) return;
              event.preventDefault();
              (direction > 0 ? zoomIn : zoomOut)?.(false);
            }}
          />
          <button
            type="button"
            className="flex h-5 w-5 items-center justify-center rounded text-heading leading-none text-fg-secondary hover:bg-surface-active disabled:text-fg-disabled"
            aria-label={t("status.zoomIn")}
            title={t("status.zoomIn")}
            disabled={!zoomIn}
            onClick={() => zoomIn?.()}
          >
            <AddIcon />
          </button>
        </div>
      </div>
    </div>
  );
}

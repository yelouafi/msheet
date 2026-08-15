import { useCallback, useEffect, useId, useRef, useState } from "react";
import type {
  SpreadsheetFillSeriesCommand,
} from "./spreadsheet-ui-session";
import { useFillSeriesDialogModel } from "./use-fill-series-dialog-model";
import { useGridFocusReturn } from "./use-grid-focus-return";
import { useUiStrings, type UiMessageKey } from "./ui-i18n";

interface FillSeriesDialogProps {
  onClose: () => void;
}

const DIRECTION_LABELS = {
  down: "fill.down",
  up: "fill.up",
  left: "fill.left",
  right: "fill.right",
} as const satisfies Record<SpreadsheetFillSeriesCommand["direction"], UiMessageKey>;

const SERIES_TYPE_LABELS = {
  number: "fill.seriesType.number",
  date: "fill.seriesType.date",
  weekday: "fill.seriesType.weekday",
  month: "fill.seriesType.month",
  "text-number": "fill.seriesType.textNumber",
} as const satisfies Record<SpreadsheetFillSeriesCommand["seriesType"], UiMessageKey>;

export function FillSeriesDialog({ onClose }: FillSeriesDialogProps) {
  const { t } = useUiStrings();
  const { actions, viewModel } = useFillSeriesDialogModel();
  const returnFocusToGrid = useGridFocusReturn();
  const directionId = useId();
  const typeId = useId();
  const stepId = useId();
  const stopId = useId();
  const errorId = useId();
  const stepRef = useRef<HTMLInputElement>(null);
  const [direction, setDirection] = useState(viewModel.defaultDirection);
  const [seriesType, setSeriesType] = useState(viewModel.defaultSeriesType);
  const [stepDraft, setStepDraft] = useState(String(viewModel.step));
  const [stopDraft, setStopDraft] = useState("");
  const [stepInvalid, setStepInvalid] = useState(false);

  const closeDialog = useCallback(() => {
    onClose();
    returnFocusToGrid();
  }, [onClose, returnFocusToGrid]);

  useEffect(() => {
    stepRef.current?.focus();
    stepRef.current?.select();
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

  const temporalSeries = seriesType === "date"
    || seriesType === "weekday"
    || seriesType === "month";
  const submit = () => {
    const step = Number(stepDraft);
    if (!Number.isFinite(step) || step === 0 || (temporalSeries && !Number.isSafeInteger(step))) {
      setStepInvalid(true);
      requestAnimationFrame(() => stepRef.current?.select());
      return;
    }
    const handled = actions.dispatchCommand({
      kind: "fillSeries",
      direction,
      seriesType,
      step,
      ...(stopDraft.trim() !== ""
        ? { stopValue: temporalSeries ? stopDraft : Number(stopDraft) }
        : {}),
    });
    if (handled) closeDialog();
  };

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
        aria-label={t("fill.seriesDialogLabel")}
        className="w-full max-w-[410px] rounded-2xl border border-gray-200 bg-white p-5 shadow-[0_24px_64px_rgba(15,23,42,0.24)]"
        onSubmit={(event) => {
          event.preventDefault();
          submit();
        }}
      >
        <h2 className="text-[18px] font-semibold text-gray-900">{t("fill.seriesDialogLabel")}</h2>
        <p className="mt-1 text-[13px] text-gray-600">{t("fill.seriesDescription")}</p>

        <div className="mt-4 grid grid-cols-2 gap-3">
          <label htmlFor={directionId} className="block text-[13px] font-medium text-gray-800">
            {t("fill.direction")}
            <select
              id={directionId}
              data-testid="fill-series-direction"
              className="mt-1 h-9 w-full rounded-lg border border-gray-300 bg-white px-2 text-[13px] outline-none focus:border-green-700 focus:ring-2 focus:ring-green-700/20"
              value={direction}
              onChange={(event) => setDirection(event.target.value as typeof direction)}
            >
              {viewModel.directionOptions.map((option) => (
                <option key={option.direction} value={option.direction} disabled={!option.enabled}>
                  {t(DIRECTION_LABELS[option.direction])}
                </option>
              ))}
            </select>
          </label>

          <label htmlFor={typeId} className="block text-[13px] font-medium text-gray-800">
            {t("fill.seriesType")}
            <select
              id={typeId}
              data-testid="fill-series-type"
              className="mt-1 h-9 w-full rounded-lg border border-gray-300 bg-white px-2 text-[13px] outline-none focus:border-green-700 focus:ring-2 focus:ring-green-700/20"
              value={seriesType}
              onChange={(event) => {
                setSeriesType(event.target.value as typeof seriesType);
                setStopDraft("");
              }}
            >
              {Object.entries(SERIES_TYPE_LABELS).map(([value, label]) => (
                <option key={value} value={value}>{t(label)}</option>
              ))}
            </select>
          </label>

          <label htmlFor={stepId} className="block text-[13px] font-medium text-gray-800">
            {t("fill.step")}
            <input
              id={stepId}
              ref={stepRef}
              data-testid="fill-series-step"
              type="number"
              step={temporalSeries ? "1" : "any"}
              aria-invalid={stepInvalid ? "true" : undefined}
              aria-describedby={stepInvalid ? errorId : undefined}
              className={`mt-1 h-9 w-full rounded-lg border bg-white px-2 text-[13px] outline-none focus:ring-2 ${
                stepInvalid
                  ? "border-red-400 focus:ring-red-400/20"
                  : "border-gray-300 focus:border-green-700 focus:ring-green-700/20"
              }`}
              value={stepDraft}
              onChange={(event) => {
                setStepDraft(event.target.value);
                setStepInvalid(false);
              }}
            />
          </label>

          <label htmlFor={stopId} className="block text-[13px] font-medium text-gray-800">
            {t("fill.stopValue")}
            <span className="ml-1 font-normal text-gray-500">({t("fill.stopValueOptional")})</span>
            <input
              id={stopId}
              data-testid="fill-series-stop"
              type={temporalSeries ? "date" : "number"}
              step={temporalSeries ? undefined : "any"}
              className="mt-1 h-9 w-full rounded-lg border border-gray-300 bg-white px-2 text-[13px] outline-none focus:border-green-700 focus:ring-2 focus:ring-green-700/20"
              value={stopDraft}
              onChange={(event) => setStopDraft(event.target.value)}
            />
          </label>
        </div>

        <div className="mt-3 rounded-lg bg-gray-50 px-3 py-2 text-[12px] text-gray-600">
          <span className="font-medium text-gray-700">{t("fill.selection")}:</span>{" "}
          <span data-testid="fill-series-selection">{viewModel.rangeLabel}</span>
        </div>
        {stepInvalid ? (
          <p id={errorId} className="mt-2 text-[12px] text-red-600">{t("fill.invalidStep")}</p>
        ) : null}

        <div className="mt-5 flex justify-end gap-2">
          <button
            type="button"
            className="rounded-lg bg-gray-100 px-4 py-2 text-[13px] text-gray-800 hover:bg-gray-200"
            onClick={closeDialog}
          >
            {t("fill.cancel")}
          </button>
          <button
            type="submit"
            className="rounded-lg bg-green-700 px-5 py-2 text-[13px] font-medium text-white hover:bg-green-800"
          >
            {t("fill.apply")}
          </button>
        </div>
      </form>
    </div>
  );
}

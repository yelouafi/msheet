import { useEffect, useId, useRef, useState } from "react";
import type {WorkbookFillOptions} from "@msheet/workbook-runtime";
type SeriesOptions = Extract<WorkbookFillOptions, {kind: "series"}>;
interface SeriesModel {
  readonly defaultDirection: SeriesOptions["direction"];
  readonly defaultSeriesType: SeriesOptions["seriesType"];
  readonly step: number;
  readonly directionOptions: readonly {readonly direction: SeriesOptions["direction"]; readonly enabled: boolean}[];
  readonly rangeLabel: string;
  readonly enabled: boolean;
}
import {getUiStrings, type UiMessageKey} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {ModalDialog, type ModalDialogHandle} from "./kit/ModalDialog";
import {Button} from "./kit/Button";
import {Field} from "./kit/Field";
import {Select} from "./kit/inputs";
import {InlineError} from "./kit/InlineError";
import {cx} from "./kit/class-names";
import {useSessionSubmit} from "./kit/use-session-submit";

interface FillSeriesDialogViewProps {
  onClose: () => void;
  /** Where focus goes once the dialog closed; without it, back to the control that opened it. */
  returnFocusToGrid?: () => void;
  viewModel: SeriesModel;
  onSubmit: (options: SeriesOptions) => boolean | Promise<boolean>;
  error?: string;
  displayLanguage?: DisplayLanguageSetting;
}

const DIRECTION_LABELS = {
  down: "fill.down",
  up: "fill.up",
  left: "fill.left",
  right: "fill.right",
} as const satisfies Record<SeriesOptions["direction"], UiMessageKey>;

const SERIES_TYPE_LABELS = {
  number: "fill.seriesType.number",
  date: "fill.seriesType.date",
  weekday: "fill.seriesType.weekday",
  month: "fill.seriesType.month",
  "text-number": "fill.seriesType.textNumber",
} as const satisfies Record<SeriesOptions["seriesType"], UiMessageKey>;

// Step and stop stay native number/date inputs (the kit NumberInput is a text input, not a drop-in here).
const nativeInput = (invalid = false) => cx("h-control w-full rounded-control border bg-surface px-2 text-control text-fg outline-none focus:ring-2",
  invalid ? "border-danger focus:ring-danger/20" : "border-border-strong focus:border-accent focus:ring-focus/20");

export function FillSeriesDialogView({onClose, returnFocusToGrid, viewModel, onSubmit, error, displayLanguage}: FillSeriesDialogViewProps) {
  const { t } = getUiStrings(displayLanguage);
  const errorId = useId();
  const stepRef = useRef<HTMLInputElement>(null);
  const dialog = useRef<ModalDialogHandle>(null);
  const closed = useRef(false);
  const [direction, setDirection] = useState(viewModel.defaultDirection);
  const [seriesType, setSeriesType] = useState(viewModel.defaultSeriesType);
  const [stepDraft, setStepDraft] = useState(String(viewModel.step));
  const [stopDraft, setStopDraft] = useState("");
  const [stepInvalid, setStepInvalid] = useState(false);
  const submission = useSessionSubmit();

  useEffect(() => {
    stepRef.current?.focus();
    stepRef.current?.select();
  }, []);

  const temporalSeries = seriesType === "date"
    || seriesType === "weekday"
    || seriesType === "month";
  const submit = async () => {
    if (closed.current || !viewModel.enabled) return;
    const step = Number(stepDraft);
    if (!Number.isFinite(step) || step === 0 || (temporalSeries && !Number.isSafeInteger(step))) {
      setStepInvalid(true);
      requestAnimationFrame(() => stepRef.current?.select());
      return;
    }
    const handled = await submission.run(() => onSubmit({
      kind: "series",
      direction,
      seriesType,
      step,
      ...(stopDraft.trim() !== ""
        ? { stopValue: temporalSeries ? stopDraft : Number(stopDraft) }
        : {}),
    }));
    if (handled) dialog.current?.close();
  };

  return (
    <ModalDialog
      ref={dialog}
      title={t("fill.seriesDialogLabel")}
      description={t("fill.seriesDescription")}
      initialFocusRef={stepRef}
      onInitialFocus={() => stepRef.current?.select()}
      onClose={() => {closed.current = true; onClose();}}
      onReturnFocus={returnFocusToGrid}
      onSubmit={() => {void submit();}}
      footer={<>
        <Button onClick={() => dialog.current?.close()}>{t("fill.cancel")}</Button>
        <Button type="submit" variant="primary" disabled={submission.busy || !viewModel.enabled}>{t("fill.apply")}</Button>
      </>}
    >
      <div className="mt-4 grid grid-cols-2 gap-3">
        <Field label={t("fill.direction")}>
          <Select
            data-testid="fill-series-direction"
            value={direction}
            onChange={(event) => setDirection(event.target.value as typeof direction)}
          >
            {viewModel.directionOptions.map((option) => (
              <option key={option.direction} value={option.direction} disabled={!option.enabled}>
                {t(DIRECTION_LABELS[option.direction])}
              </option>
            ))}
          </Select>
        </Field>

        <Field label={t("fill.seriesType")}>
          <Select
            data-testid="fill-series-type"
            value={seriesType}
            onChange={(event) => {
              setSeriesType(event.target.value as typeof seriesType);
              setStopDraft("");
            }}
          >
            {Object.entries(SERIES_TYPE_LABELS).map(([value, label]) => (
              <option key={value} value={value}>{t(label)}</option>
            ))}
          </Select>
        </Field>

        <Field label={t("fill.step")}>
          <input
            ref={stepRef}
            data-testid="fill-series-step"
            type="number"
            step={temporalSeries ? "1" : "any"}
            aria-invalid={stepInvalid ? "true" : undefined}
            aria-describedby={stepInvalid ? errorId : undefined}
            className={nativeInput(stepInvalid)}
            value={stepDraft}
            onChange={(event) => {
              setStepDraft(event.target.value);
              setStepInvalid(false);
            }}
          />
        </Field>

        <Field label={<>{t("fill.stopValue")}<span className="ml-1 font-normal text-fg-muted">({t("fill.stopValueOptional")})</span></>}>
          <input
            data-testid="fill-series-stop"
            type={temporalSeries ? "date" : "number"}
            step={temporalSeries ? undefined : "any"}
            className={nativeInput()}
            value={stopDraft}
            onChange={(event) => setStopDraft(event.target.value)}
          />
        </Field>
      </div>

      <div className="mt-3 rounded-control bg-surface-muted px-3 py-2 text-caption text-fg-secondary">
        <span className="font-medium text-fg">{t("fill.selection")}:</span>{" "}
        <span data-testid="fill-series-selection">{viewModel.rangeLabel}</span>
      </div>
      {error ?? submission.error ? <InlineError className="mt-2">{error ?? submission.error}</InlineError> : null}
      {stepInvalid ? (
        <p id={errorId} className="mt-2 text-caption text-danger">{t("fill.invalidStep")}</p>
      ) : null}
    </ModalDialog>
  );
}

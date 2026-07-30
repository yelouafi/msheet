import {
  useRef,
  useState,
} from "react";
import type {
  SpreadsheetPivotTableFieldCommand,
  SpreadsheetPivotTableFieldCommandResult,
  SpreadsheetPivotTableNumericGroupingReadModel,
} from "./spreadsheet-ui-session";
import type { MaybePromise } from "./maybe-promise";
import { useGridFocusReturn } from "./use-grid-focus-return";
import { useModalFocus } from "./use-modal-focus";
import { useUiStrings } from "./ui-i18n";

type SetNumericGroupingCommand = Extract<
  SpreadsheetPivotTableFieldCommand,
  { kind: "setPivotTableFieldNumericGrouping" }
>;
type ClearNumericGroupingCommand = Extract<
  SpreadsheetPivotTableFieldCommand,
  { kind: "clearPivotTableFieldNumericGrouping" }
>;

interface PivotTableNumericGroupingDialogProps {
  fieldLabel: string;
  numericGrouping: SpreadsheetPivotTableNumericGroupingReadModel;
  onClose(): void;
  onCommand(
    command: SetNumericGroupingCommand | ClearNumericGroupingCommand,
  ): MaybePromise<SpreadsheetPivotTableFieldCommandResult>;
}

export function PivotTableNumericGroupingDialog({
  fieldLabel,
  numericGrouping,
  onClose,
  onCommand,
}: PivotTableNumericGroupingDialogProps) {
  const { t } = useUiStrings();
  const returnFocusToGrid = useGridFocusReturn();
  const dialogRef = useRef<HTMLFormElement>(null);
  const startRef = useRef<HTMLInputElement>(null);
  const [start, setStart] = useState(numericGrouping.start);
  const [end, setEnd] = useState(numericGrouping.end);
  const [step, setStep] = useState(numericGrouping.step);
  const [hasError, setHasError] = useState(false);

  const { closeAndRestoreFocus: closeDialog } = useModalFocus({
    containerRef: dialogRef,
    initialFocusRef: startRef,
    onClose,
    onInitialFocus: () => startRef.current?.select(),
    onReturnFocus: returnFocusToGrid,
  });

  const apply = async () => {
    const result = await onCommand({
      ...numericGrouping.applyCommand,
      start,
      end,
      step,
    });
    if (result.ok) {
      closeDialog();
      return;
    }
    setHasError(true);
  };

  const clear = async () => {
    const result = await onCommand(numericGrouping.clearCommand);
    if (result.ok) {
      closeDialog();
      return;
    }
    setHasError(true);
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-black/25 p-4"
      onMouseDown={(event) => {
        if (event.target === event.currentTarget) closeDialog();
      }}
    >
      <form
        ref={dialogRef}
        role="dialog"
        aria-modal="true"
        aria-label={t("pivotTable.numericGroupingTitle", {
          label: fieldLabel,
        })}
        data-testid="pivot-table-numeric-grouping-dialog"
        className="w-full max-w-[440px] rounded-2xl border border-gray-200 bg-white p-5 shadow-[0_24px_64px_rgba(15,23,42,0.24)]"
        onSubmit={(event) => {
          event.preventDefault();
          apply();
        }}
      >
        <h2 className="text-[18px] font-semibold text-gray-900">
          {t("pivotTable.numericGroupingTitle", { label: fieldLabel })}
        </h2>
        <p className="mt-1 text-[12px] leading-5 text-gray-500">
          {t("pivotTable.numericGroupingDescription")}
        </p>

        <div className="mt-4 grid grid-cols-3 gap-3">
          {([
            {
              key: "start",
              label: t("pivotTable.numericGrouping.start"),
              value: start,
              ref: startRef,
              onChange: setStart,
            },
            {
              key: "end",
              label: t("pivotTable.numericGrouping.end"),
              value: end,
              onChange: setEnd,
            },
            {
              key: "step",
              label: t("pivotTable.numericGrouping.step"),
              value: step,
              onChange: setStep,
            },
          ] as const).map((input) => (
            <label key={input.key} className="block">
              <span className="text-[11px] font-semibold uppercase tracking-wide text-gray-500">
                {input.label}
              </span>
              <input
                ref={"ref" in input ? input.ref : undefined}
                type="text"
                inputMode="decimal"
                aria-label={input.label}
                data-testid={`pivot-table-numeric-grouping-${input.key}`}
                value={input.value}
                className="mt-1.5 h-9 w-full rounded-lg border border-gray-200 bg-white px-2.5 text-right text-[12px] text-gray-800 outline-none focus:border-green-700"
                onChange={(event) => {
                  input.onChange(event.currentTarget.value);
                  setHasError(false);
                }}
              />
            </label>
          ))}
        </div>

        {hasError ? (
          <p
            role="alert"
            className="mt-3 rounded-lg bg-red-50 px-3 py-2 text-[12px] text-red-700"
          >
            {t("pivotTable.error.invalidNumericGrouping")}
          </p>
        ) : null}

        <div className="mt-5 flex items-center justify-between gap-3">
          <button
            type="button"
            disabled={!numericGrouping.isActive}
            data-testid="pivot-table-numeric-grouping-clear"
            className="h-9 rounded-lg px-3 text-[12px] font-medium text-red-700 hover:bg-red-50 disabled:cursor-default disabled:text-gray-300 disabled:hover:bg-transparent"
            onClick={clear}
          >
            {t("pivotTable.numericGrouping.clear")}
          </button>
          <div className="flex gap-2">
            <button
              type="button"
              className="h-9 rounded-lg bg-gray-100 px-4 text-[12px] font-medium text-gray-700 hover:bg-gray-200"
              onClick={closeDialog}
            >
              {t("pivotTable.cancel")}
            </button>
            <button
              type="submit"
              data-testid="pivot-table-numeric-grouping-apply"
              className="h-9 rounded-lg bg-green-700 px-4 text-[12px] font-semibold text-white hover:bg-green-800"
            >
              {t("pivotTable.apply")}
            </button>
          </div>
        </div>
      </form>
    </div>
  );
}

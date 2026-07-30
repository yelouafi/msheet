import {
  useRef,
  useState,
} from "react";
import type {
  SpreadsheetPivotTableCommand,
  SpreadsheetPivotTableCommandResult,
  SpreadsheetPivotTableManualGroupingSettingsReadModel,
} from "./spreadsheet-ui-session";
import type { MaybePromise } from "./maybe-promise";
import { useGridFocusReturn } from "./use-grid-focus-return";
import { useModalFocus } from "./use-modal-focus";
import { useUiStrings } from "./ui-i18n";

type ConfigureManualGroupingCommand = Extract<
  SpreadsheetPivotTableCommand,
  { kind: "configurePivotTableManualGrouping" }
>;

interface PivotTableManualGroupingDialogProps {
  fieldLabel: string;
  manualGrouping: SpreadsheetPivotTableManualGroupingSettingsReadModel;
  onClose(): void;
  onCommand(
    command: ConfigureManualGroupingCommand,
  ): MaybePromise<SpreadsheetPivotTableCommandResult>;
}

export function PivotTableManualGroupingDialog({
  fieldLabel,
  manualGrouping,
  onClose,
  onCommand,
}: PivotTableManualGroupingDialogProps) {
  const { t } = useUiStrings();
  const returnFocusToGrid = useGridFocusReturn();
  const dialogRef = useRef<HTMLFormElement>(null);
  const fieldNameRef = useRef<HTMLInputElement>(null);
  const [fieldName, setFieldName] = useState(manualGrouping.fieldName);
  const [groupNames, setGroupNames] = useState(
    manualGrouping.groups.map((group) => group.name),
  );
  const [hasError, setHasError] = useState(false);

  const { closeAndRestoreFocus: closeDialog } = useModalFocus({
    containerRef: dialogRef,
    initialFocusRef: fieldNameRef,
    onClose,
    onInitialFocus: () => fieldNameRef.current?.select(),
    onReturnFocus: returnFocusToGrid,
  });

  const apply = async () => {
    const trimmedFieldName = fieldName.trim();
    const trimmedGroupNames = groupNames.map((name) => name.trim());
    if (
      trimmedFieldName.length === 0
      || trimmedFieldName.length > 255
      || trimmedGroupNames.some(
        (name) => name.length === 0 || name.length > 255,
      )
      || new Set(trimmedGroupNames).size !== trimmedGroupNames.length
    ) {
      setHasError(true);
      return;
    }
    const result = await onCommand({
      ...manualGrouping.applyCommand,
      fieldName: trimmedFieldName,
      groups: manualGrouping.groups.map((group, index) => ({
        id: group.id,
        name: trimmedGroupNames[index]!,
      })),
    });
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
        aria-label={t("pivotTable.manualGroupingTitle", {
          label: fieldLabel,
        })}
        data-testid="pivot-table-manual-grouping-dialog"
        className="w-full max-w-[500px] rounded-2xl border border-gray-200 bg-white p-5 shadow-[0_24px_64px_rgba(15,23,42,0.24)]"
        onSubmit={(event) => {
          event.preventDefault();
          apply();
        }}
      >
        <h2 className="text-[18px] font-semibold text-gray-900">
          {t("pivotTable.manualGroupingTitle", { label: fieldLabel })}
        </h2>
        <p className="mt-1 text-[12px] leading-5 text-gray-500">
          {t("pivotTable.manualGroupingDescription")}
        </p>

        <label className="mt-4 block">
          <span className="text-[11px] font-semibold uppercase tracking-wide text-gray-500">
            {t("pivotTable.manualGrouping.fieldName")}
          </span>
          <input
            ref={fieldNameRef}
            type="text"
            maxLength={255}
            value={fieldName}
            aria-label={t("pivotTable.manualGrouping.fieldName")}
            data-testid="pivot-table-manual-grouping-field-name"
            className="mt-1.5 h-9 w-full rounded-lg border border-gray-200 bg-white px-2.5 text-[12px] text-gray-800 outline-none focus:border-green-700"
            onChange={(event) => {
              setFieldName(event.currentTarget.value);
              setHasError(false);
            }}
          />
        </label>

        <div className="mt-4 max-h-[320px] space-y-3 overflow-y-auto pr-1">
          {manualGrouping.groups.map((group, index) => (
            <section
              key={group.id}
              className="rounded-xl border border-gray-200 bg-gray-50/70 p-3"
            >
              <label className="block">
                <span className="text-[11px] font-semibold uppercase tracking-wide text-gray-500">
                  {t("pivotTable.manualGrouping.groupName", {
                    index: index + 1,
                  })}
                </span>
                <input
                  type="text"
                  maxLength={255}
                  value={groupNames[index]}
                  aria-label={t("pivotTable.manualGrouping.groupName", {
                    index: index + 1,
                  })}
                  data-testid={`pivot-table-manual-grouping-group-name-${group.id}`}
                  className="mt-1.5 h-9 w-full rounded-lg border border-gray-200 bg-white px-2.5 text-[12px] text-gray-800 outline-none focus:border-green-700"
                  onChange={(event) => {
                    const next = [...groupNames];
                    next[index] = event.currentTarget.value;
                    setGroupNames(next);
                    setHasError(false);
                  }}
                />
              </label>
              <p className="mt-2 text-[10px] font-semibold uppercase tracking-wide text-gray-500">
                {t("pivotTable.manualGrouping.members")}
              </p>
              <p className="mt-1 text-[12px] leading-5 text-gray-600">
                {group.itemLabels.join(", ")}
              </p>
            </section>
          ))}
        </div>

        {hasError ? (
          <p
            role="alert"
            className="mt-3 rounded-lg bg-red-50 px-3 py-2 text-[12px] text-red-700"
          >
            {t("pivotTable.error.invalidManualGrouping")}
          </p>
        ) : null}

        <div className="mt-5 flex justify-end gap-2">
          <button
            type="button"
            className="h-9 rounded-lg bg-gray-100 px-4 text-[12px] font-medium text-gray-700 hover:bg-gray-200"
            onClick={closeDialog}
          >
            {t("pivotTable.cancel")}
          </button>
          <button
            type="submit"
            data-testid="pivot-table-manual-grouping-apply"
            className="h-9 rounded-lg bg-green-700 px-4 text-[12px] font-semibold text-white hover:bg-green-800"
          >
            {t("pivotTable.save")}
          </button>
        </div>
      </form>
    </div>
  );
}

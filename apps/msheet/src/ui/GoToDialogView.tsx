import {
  useCallback,
  useEffect,
  useId,
  useRef,
  useState,
} from "react";
import type {
  WorkbookGoToErrorCode,
  WorkbookGoToCommandResult,
  WorkbookGoToSpecialKind,
  WorkbookSpecialCellValueType,
} from "./spreadsheet-ui-session";
import type {WorkbookGoToCommand} from "./spreadsheet-ui-session";
import type {DisplayLanguageSetting} from "./display-language";
interface GoToDialogModel {actions: {dispatchCommand: (command: WorkbookGoToCommand) => WorkbookGoToCommandResult}; viewModel: {readonly namedRangeNames: readonly string[]; readonly recentTargets: readonly string[]}}
import { getUiStrings, type UiMessageKey } from "./ui-messages";

export interface GoToDialogProps {
  displayLanguage?: DisplayLanguageSetting;
  onClose: () => void;
}

type DisabledSpecialKind =
  | "comments"
  | "precedents"
  | "dependents"
  | "objects"
  | "currentArray"
  | "conditionalFormats"
  | "rowDifferences"
  | "columnDifferences";

type GoToSpecialSelection =
  | {
      enabled: true;
      kind: WorkbookGoToSpecialKind;
      labelKey: UiMessageKey;
    }
  | {
      enabled: false;
      kind: DisabledSpecialKind;
      labelKey: UiMessageKey;
    };

function errorCodeToMessageKey(code: WorkbookGoToErrorCode): UiMessageKey {
  switch (code) {
    case "calculationLimit":
      return "goTo.calculationLimit";
    case "empty":
      return "goTo.empty";
    case "invalidReference":
      return "goTo.invalidReference";
    case "unknownName":
      return "goTo.unknownName";
    case "unknownSheet":
      return "goTo.unknownSheet";
    case "noCurrentRegion":
      return "goTo.noCurrentRegion";
    case "noUsedCell":
      return "goTo.noUsedCell";
    case "noMatchingCells":
      return "goTo.noMatchingCells";
  }
}

const SPECIAL_VALUE_TYPES: WorkbookSpecialCellValueType[] = [
  "numbers",
  "text",
  "logicals",
  "errors",
];

const SPECIAL_VALUE_TYPE_LABEL_KEYS: Record<WorkbookSpecialCellValueType, UiMessageKey> = {
  numbers: "goTo.valueType.numbers",
  text: "goTo.valueType.text",
  logicals: "goTo.valueType.logicals",
  errors: "goTo.valueType.errors",
};

const SPECIAL_SELECTIONS: GoToSpecialSelection[] = [
  { kind: "comments", labelKey: "goTo.comments", enabled: false },
  { kind: "precedents", labelKey: "goTo.precedents", enabled: false },
  { kind: "constants", labelKey: "goTo.constants", enabled: true },
  { kind: "dependents", labelKey: "goTo.dependents", enabled: false },
  { kind: "formulas", labelKey: "goTo.formulas", enabled: true },
  { kind: "lastCell", labelKey: "goTo.lastCell", enabled: true },
  { kind: "blanks", labelKey: "goTo.blanks", enabled: true },
  { kind: "visibleCellsOnly", labelKey: "goTo.visibleCellsOnly", enabled: true },
  { kind: "currentRegion", labelKey: "goTo.currentRegion", enabled: true },
  { kind: "objects", labelKey: "goTo.objects", enabled: false },
  { kind: "currentArray", labelKey: "goTo.currentArray", enabled: false },
  { kind: "conditionalFormats", labelKey: "goTo.conditionalFormats", enabled: false },
  { kind: "rowDifferences", labelKey: "goTo.rowDifferences", enabled: false },
  { kind: "dataValidation", labelKey: "goTo.dataValidation", enabled: true },
  { kind: "columnDifferences", labelKey: "goTo.columnDifferences", enabled: false },
];

function toggleSpecialValueType(
  valueTypes: WorkbookSpecialCellValueType[],
  valueType: WorkbookSpecialCellValueType,
): WorkbookSpecialCellValueType[] {
  return valueTypes.includes(valueType)
    ? valueTypes.filter((candidate) => candidate !== valueType)
    : [...valueTypes, valueType];
}

function specialSelectionHasOptions(kind: WorkbookGoToSpecialKind): boolean {
  return kind === "constants" || kind === "formulas";
}

interface GoToSpecialDialogProps {
  displayLanguage?: DisplayLanguageSetting;
  selectedKind: WorkbookGoToSpecialKind;
  constantValueTypes: WorkbookSpecialCellValueType[];
  formulaValueTypes: WorkbookSpecialCellValueType[];
  onSelectKind: (kind: WorkbookGoToSpecialKind) => void;
  onToggleConstantValueType: (valueType: WorkbookSpecialCellValueType) => void;
  onToggleFormulaValueType: (valueType: WorkbookSpecialCellValueType) => void;
  onCancel: () => void;
  onSubmit: () => void;
}

function GoToSpecialDialog({
  displayLanguage,
  selectedKind,
  constantValueTypes,
  formulaValueTypes,
  onSelectKind,
  onToggleConstantValueType,
  onToggleFormulaValueType,
  onCancel,
  onSubmit,
}: GoToSpecialDialogProps) {
  const { t } = getUiStrings(displayLanguage);
  const optionValueTypes = selectedKind === "formulas" ? formulaValueTypes : constantValueTypes;
  const hasOptions = specialSelectionHasOptions(selectedKind);
  const submitDisabled = hasOptions && optionValueTypes.length === 0;

  return (
    <div
      className="fixed inset-0 z-[60] flex items-center justify-center bg-black/20 p-4"
      onMouseDown={(event) => {
        if (event.target === event.currentTarget) onCancel();
      }}
    >
      <form
        role="dialog"
        aria-modal="true"
        aria-label={t("goTo.specialDialogLabel")}
        className="w-full max-w-[420px] rounded-xl border border-gray-200 bg-white shadow-[0_18px_48px_rgba(15,23,42,0.22)]"
        onSubmit={(event) => {
          event.preventDefault();
          if (!submitDisabled) onSubmit();
        }}
      >
        <div className="border-b border-gray-200 px-4 py-3">
          <h2 className="text-[17px] font-semibold text-gray-900">{t("goTo.specialTitle")}</h2>
        </div>

        <div className="px-4 py-4">
          <div className="mb-2 text-[14px] font-semibold text-gray-900">
            {t("goTo.specialSelect")}
          </div>
          <div className="grid grid-cols-2 gap-x-6 gap-y-1">
            {SPECIAL_SELECTIONS.map((selection) => {
              const id = `go-to-special-${selection.kind}`;
              return (
                <label
                  key={selection.kind}
                  htmlFor={id}
                  className={`flex h-7 items-center gap-2.5 text-[13px] ${
                    selection.enabled ? "text-gray-900" : "text-gray-400"
                  }`}
                >
                  <input
                    id={id}
                    type="radio"
                    name="go-to-special-kind"
                    className="h-3.5 w-3.5 accent-green-700"
                    checked={selectedKind === selection.kind}
                    disabled={!selection.enabled}
                    onChange={() => {
                      if (selection.enabled) onSelectKind(selection.kind);
                    }}
                  />
                  {t(selection.labelKey)}
                </label>
              );
            })}
          </div>

          <div className="my-4 border-t border-gray-200" />

          <div className="mb-2 text-[14px] font-semibold text-gray-900">
            {t("goTo.specialOptions")}
          </div>
          {hasOptions ? (
            <div className="grid grid-cols-2 gap-x-8 gap-y-1">
              {SPECIAL_VALUE_TYPES.map((valueType) => {
                const checkboxId = `go-to-special-${selectedKind}-${valueType}`;
                return (
                  <label
                    key={valueType}
                    htmlFor={checkboxId}
                    className="flex h-7 items-center gap-2.5 text-[13px] text-gray-900"
                  >
                    <input
                      id={checkboxId}
                      type="checkbox"
                      className="h-3.5 w-3.5 accent-green-700"
                      checked={optionValueTypes.includes(valueType)}
                      onChange={() => {
                        if (selectedKind === "formulas") {
                          onToggleFormulaValueType(valueType);
                        } else {
                          onToggleConstantValueType(valueType);
                        }
                      }}
                    />
                    {t(SPECIAL_VALUE_TYPE_LABEL_KEYS[valueType])}
                  </label>
                );
              })}
            </div>
          ) : (
            <p className="text-[13px] text-gray-700">{t("goTo.noSpecialOptions")}</p>
          )}
        </div>

        <div className="flex justify-end gap-3 px-4 pb-4">
          <button
            type="button"
            className="rounded-lg bg-gray-100 px-5 py-1.5 text-[13px] text-gray-800 hover:bg-gray-200"
            onClick={onCancel}
          >
            {t("goTo.cancel")}
          </button>
          <button
            type="submit"
            className="rounded-lg bg-green-700 px-7 py-1.5 text-[13px] font-medium text-white hover:bg-green-800 disabled:cursor-not-allowed disabled:bg-gray-300"
            disabled={submitDisabled}
          >
            {t("goTo.ok")}
          </button>
        </div>
      </form>
    </div>
  );
}

function renderTargetButtons(
  targets: readonly string[],
  submitTarget: (target: string) => void,
  setDraft: (target: string) => void,
) {
  return (
    <div className="flex flex-wrap gap-1.5">
      {targets.map((target) => (
        <button
          key={target}
          type="button"
          className="max-w-full rounded-md border border-gray-200 bg-white px-2 py-1 text-[12px] text-gray-700 hover:bg-blue-50 hover:text-blue-700"
          onClick={() => {
            setDraft(target);
            submitTarget(target);
          }}
        >
          <span className="block max-w-[180px] truncate">{target}</span>
        </button>
      ))}
    </div>
  );
}

/** Presentation shared by runtime bindings; focus remains a browser concern. */
export function GoToDialogContent({ onClose, model, returnFocusToGrid, displayLanguage }: GoToDialogProps & {
  model: GoToDialogModel;
  returnFocusToGrid: () => void;
}) {
  const { t } = getUiStrings(displayLanguage);
  const { actions, viewModel } = model;
  const {
    dispatchCommand,
  } = actions;
  const {
    namedRangeNames,
    recentTargets,
  } = viewModel;
  const dialogId = useId();
  const inputId = useId();
  const errorId = useId();
  const inputRef = useRef<HTMLInputElement>(null);
  const [draft, setDraft] = useState(recentTargets[0] ?? "");
  const [errorCode, setErrorCode] = useState<WorkbookGoToErrorCode | null>(null);
  const [errorSource, setErrorSource] = useState<"input" | "special" | null>(null);
  const [specialDialogOpen, setSpecialDialogOpen] = useState(false);
  const [selectedSpecialKind, setSelectedSpecialKind] = useState<WorkbookGoToSpecialKind>("constants");
  const [constantValueTypes, setConstantValueTypes] = useState<WorkbookSpecialCellValueType[]>(
    () => [...SPECIAL_VALUE_TYPES],
  );
  const [formulaValueTypes, setFormulaValueTypes] = useState<WorkbookSpecialCellValueType[]>(
    () => [...SPECIAL_VALUE_TYPES],
  );

  const closeDialog = useCallback(() => {
    onClose();
    returnFocusToGrid();
  }, [onClose, returnFocusToGrid]);

  useEffect(() => {
    inputRef.current?.focus();
    inputRef.current?.select();
  }, []);

  useEffect(() => {
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key !== "Escape") return;
      if (specialDialogOpen) {
        setSpecialDialogOpen(false);
        return;
      }
      closeDialog();
    };
    document.addEventListener("keydown", handleKeyDown);
    return () => {
      document.removeEventListener("keydown", handleKeyDown);
    };
  }, [closeDialog, specialDialogOpen]);

  const handleResult = (
    result: WorkbookGoToCommandResult,
    source: "input" | "special" = "input",
  ) => {
    if (result.ok) {
      closeDialog();
      return;
    }

    setErrorCode(result.code);
    setErrorSource(source);
    if (source === "input") {
      requestAnimationFrame(() => inputRef.current?.select());
    }
  };

  const submitTarget = (target: string) => {
    handleResult(dispatchCommand({ kind: "goTo", target }), "input");
  };

  const submitSpecialTarget = () => {
    const options = selectedSpecialKind === "constants"
      ? { valueTypes: constantValueTypes }
      : selectedSpecialKind === "formulas"
        ? { valueTypes: formulaValueTypes }
        : undefined;
    const result = dispatchCommand({
      kind: "goToSpecial",
      specialKind: selectedSpecialKind,
      options,
    });
    if (!result.ok) setSpecialDialogOpen(false);
    handleResult(result, "special");
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-black/30 p-4"
      onMouseDown={(event) => {
        if (event.target === event.currentTarget) closeDialog();
      }}
    >
      <form
        id={dialogId}
        role="dialog"
        aria-modal="true"
        aria-label={t("goTo.dialogLabel")}
        className="w-full max-w-[420px] rounded-2xl border border-gray-200 bg-white p-5 shadow-[0_24px_64px_rgba(15,23,42,0.24)]"
        onSubmit={(event) => {
          event.preventDefault();
          submitTarget(draft);
        }}
      >
        <h2 className="text-[18px] font-semibold text-gray-900">{t("goTo.title")}</h2>

        <div className="mt-4 space-y-3">
          <label className="block" htmlFor={inputId}>
            <span className="mb-1 block text-[13px] font-medium text-gray-700">
              {t("goTo.referenceLabel")}
            </span>
            <input
              id={inputId}
              ref={inputRef}
              type="text"
              className={`h-[38px] w-full rounded-lg border px-3 text-[14px] text-gray-800 outline-none focus:ring-2 focus:ring-blue-500/30 ${
                errorCode && errorSource === "input" ? "border-red-400" : "border-gray-300"
              }`}
              value={draft}
              placeholder={t("goTo.placeholder")}
              aria-invalid={errorCode && errorSource === "input" ? "true" : undefined}
              aria-describedby={errorCode ? errorId : undefined}
              onChange={(event) => {
                setDraft(event.target.value);
                setErrorCode(null);
                setErrorSource(null);
              }}
            />
          </label>

          {errorCode ? (
            <p id={errorId} className="text-[12px] text-red-600">
              {t(errorCodeToMessageKey(errorCode))}
            </p>
          ) : null}

          {recentTargets.length > 0 ? (
            <div>
              <div className="mb-1 text-[11px] font-semibold uppercase tracking-[0.08em] text-gray-500">
                {t("goTo.recent")}
              </div>
              {renderTargetButtons(recentTargets, submitTarget, setDraft)}
            </div>
          ) : null}

          {namedRangeNames.length > 0 ? (
            <div>
              <div className="mb-1 text-[11px] font-semibold uppercase tracking-[0.08em] text-gray-500">
                {t("goTo.namedRanges")}
              </div>
              {renderTargetButtons(namedRangeNames, submitTarget, setDraft)}
            </div>
          ) : null}
        </div>

        <div className="mt-5 flex items-center justify-between gap-2">
          <button
            type="button"
            className="rounded-lg bg-gray-100 px-4 py-2 text-[13px] text-gray-800 hover:bg-gray-200"
            onClick={() => setSpecialDialogOpen(true)}
          >
            {t("goTo.specialButton")}
          </button>
          <div className="flex justify-end gap-2">
            <button
              type="button"
              className="rounded-lg bg-gray-100 px-4 py-2 text-[13px] text-gray-800 hover:bg-gray-200"
              onClick={closeDialog}
            >
              {t("goTo.cancel")}
            </button>
            <button
              type="submit"
              className="rounded-lg bg-green-700 px-5 py-2 text-[13px] font-medium text-white hover:bg-green-800"
            >
              {t("goTo.ok")}
            </button>
          </div>
        </div>
      </form>

      {specialDialogOpen ? (
        <GoToSpecialDialog displayLanguage={displayLanguage}
          selectedKind={selectedSpecialKind}
          constantValueTypes={constantValueTypes}
          formulaValueTypes={formulaValueTypes}
          onSelectKind={setSelectedSpecialKind}
          onToggleConstantValueType={(valueType) => {
            setConstantValueTypes((current) => toggleSpecialValueType(current, valueType));
          }}
          onToggleFormulaValueType={(valueType) => {
            setFormulaValueTypes((current) => toggleSpecialValueType(current, valueType));
          }}
          onCancel={() => setSpecialDialogOpen(false)}
          onSubmit={submitSpecialTarget}
        />
      ) : null}
    </div>
  );
}

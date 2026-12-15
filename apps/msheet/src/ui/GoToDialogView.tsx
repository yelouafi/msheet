import {
  useId,
  useRef,
  useState,
  type RefObject,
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
import { ModalDialog, type ModalDialogHandle } from "./kit/ModalDialog";
import { Button } from "./kit/Button";
import { Field } from "./kit/Field";
import { TextInput } from "./kit/inputs";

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
  dialogRef: RefObject<ModalDialogHandle | null>;
  selectedKind: WorkbookGoToSpecialKind;
  constantValueTypes: WorkbookSpecialCellValueType[];
  formulaValueTypes: WorkbookSpecialCellValueType[];
  onSelectKind: (kind: WorkbookGoToSpecialKind) => void;
  onToggleConstantValueType: (valueType: WorkbookSpecialCellValueType) => void;
  onToggleFormulaValueType: (valueType: WorkbookSpecialCellValueType) => void;
  /** Closes Go To Special only (Cancel, Escape, a failed special selection), returning focus to its opener. */
  onClose: () => void;
  onSubmit: () => void;
}

function GoToSpecialDialog({
  displayLanguage,
  dialogRef,
  selectedKind,
  constantValueTypes,
  formulaValueTypes,
  onSelectKind,
  onToggleConstantValueType,
  onToggleFormulaValueType,
  onClose,
  onSubmit,
}: GoToSpecialDialogProps) {
  const { t } = getUiStrings(displayLanguage);
  const optionValueTypes = selectedKind === "formulas" ? formulaValueTypes : constantValueTypes;
  const hasOptions = specialSelectionHasOptions(selectedKind);
  const submitDisabled = hasOptions && optionValueTypes.length === 0;

  return (
    <ModalDialog
      ref={dialogRef}
      size="lg"
      label={t("goTo.specialDialogLabel")}
      title={t("goTo.specialTitle")}
      onClose={onClose}
      onSubmit={() => {
        if (!submitDisabled) onSubmit();
      }}
      footer={<>
        <Button onClick={() => dialogRef.current?.close()}>
          {t("goTo.cancel")}
        </Button>
        <Button type="submit" variant="primary" disabled={submitDisabled}>
          {t("goTo.ok")}
        </Button>
      </>}
    >
        <div className="mt-4">
          <div className="mb-2 text-heading font-semibold text-fg">
            {t("goTo.specialSelect")}
          </div>
          <div className="grid grid-cols-2 gap-x-6 gap-y-1">
            {SPECIAL_SELECTIONS.map((selection) => {
              const id = `go-to-special-${selection.kind}`;
              return (
                <label
                  key={selection.kind}
                  htmlFor={id}
                  className={`flex h-7 items-center gap-2.5 text-body ${
                    selection.enabled ? "text-fg" : "text-fg-muted"
                  }`}
                >
                  <input
                    id={id}
                    type="radio"
                    name="go-to-special-kind"
                    className="size-3.5 accent-accent"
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

          <div className="my-4 border-t border-border" />

          <div className="mb-2 text-heading font-semibold text-fg">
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
                    className="flex h-7 items-center gap-2.5 text-body text-fg"
                  >
                    <input
                      id={checkboxId}
                      type="checkbox"
                      className="size-3.5 accent-accent"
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
            <p className="text-body text-fg-secondary">{t("goTo.noSpecialOptions")}</p>
          )}
        </div>
    </ModalDialog>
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
          className="max-w-full rounded-control border border-border bg-surface px-2 py-1 text-control text-fg-secondary hover:bg-accent-subtle hover:text-accent-hover"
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
  const dialog = useRef<ModalDialogHandle>(null), specialDialog = useRef<ModalDialogHandle>(null);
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

  /** Cancel, Escape and a successful Go To close through ModalDialog, which returns focus to the grid afterwards. */
  const closeDialog = () => dialog.current?.close();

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
    if (!result.ok) specialDialog.current?.close();
    handleResult(result, "special");
  };

  return (
    <>
      <ModalDialog
        ref={dialog}
        size="lg"
        label={t("goTo.dialogLabel")}
        title={t("goTo.title")}
        initialFocusRef={inputRef}
        onInitialFocus={() => inputRef.current?.select()}
        onClose={onClose}
        onReturnFocus={returnFocusToGrid}
        onSubmit={() => submitTarget(draft)}
      >
        <div className="mt-4 space-y-3">
          <Field label={t("goTo.referenceLabel")}>
            <TextInput
              ref={inputRef}
              className="w-full"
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
          </Field>

          {errorCode ? (
            <p id={errorId} className="text-control text-danger">
              {t(errorCodeToMessageKey(errorCode))}
            </p>
          ) : null}

          {recentTargets.length > 0 ? (
            <div>
              <div className="mb-1 text-caption font-semibold uppercase tracking-wider text-fg-muted">
                {t("goTo.recent")}
              </div>
              {renderTargetButtons(recentTargets, submitTarget, setDraft)}
            </div>
          ) : null}

          {namedRangeNames.length > 0 ? (
            <div>
              <div className="mb-1 text-caption font-semibold uppercase tracking-wider text-fg-muted">
                {t("goTo.namedRanges")}
              </div>
              {renderTargetButtons(namedRangeNames, submitTarget, setDraft)}
            </div>
          ) : null}
        </div>

        <div className="mt-5 flex items-center justify-between gap-2">
          <Button onClick={() => setSpecialDialogOpen(true)}>
            {t("goTo.specialButton")}
          </Button>
          <div className="flex justify-end gap-2">
            <Button onClick={closeDialog}>
              {t("goTo.cancel")}
            </Button>
            <Button type="submit" variant="primary">
              {t("goTo.ok")}
            </Button>
          </div>
        </div>
      </ModalDialog>

      {specialDialogOpen ? (
        <GoToSpecialDialog displayLanguage={displayLanguage}
          dialogRef={specialDialog}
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
          onClose={() => setSpecialDialogOpen(false)}
          onSubmit={submitSpecialTarget}
        />
      ) : null}
    </>
  );
}

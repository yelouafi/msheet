import { useCallback, useEffect, useId, useRef, useState } from "react";
import type {
  SpreadsheetHyperlinkAuthoringDraft,
  SpreadsheetHyperlinkErrorCode,
  SpreadsheetHyperlinkTargetKind,
} from "./spreadsheet-ui-session";
import type {WorkbookHyperlinkCommand, SpreadsheetHyperlinkAuthoringReadModel, SpreadsheetHyperlinkCommand} from "./spreadsheet-ui-session";
import type {DisplayLanguageSetting} from "./display-language";
import {getUiStrings, type UiMessageKey} from "./ui-messages";
type HyperlinkCommand = WorkbookHyperlinkCommand | SpreadsheetHyperlinkCommand;
interface HyperlinkDialogViewProps<C extends HyperlinkCommand> {
  onClose(): void;
  returnFocusToGrid(): void;
  displayLanguage?: DisplayLanguageSetting;
  draft: SpreadsheetHyperlinkAuthoringDraft;
  setDraft: React.Dispatch<React.SetStateAction<SpreadsheetHyperlinkAuthoringDraft>>;
  model: Omit<SpreadsheetHyperlinkAuthoringReadModel, "command" | "removeCommand" | "activateCommand" | "sheets" | "namedRangeNames"> & {
    readonly command: C | null; readonly removeCommand?: C;
    readonly sheets: readonly {readonly id: string; readonly name: string}[];
    readonly namedRangeNames: readonly string[];
  };
  dispatch(command: C): {ok: true} | {ok: false; code: SpreadsheetHyperlinkErrorCode} | Promise<{ok: true} | {ok: false; code: SpreadsheetHyperlinkErrorCode}>;
}

const ERROR_KEYS: Record<SpreadsheetHyperlinkErrorCode, UiMessageKey> = {
  alreadyExists: "hyperlink.error.writeRejected",
  editing: "hyperlink.error.editing",
  invalidEmail: "hyperlink.error.invalidEmail",
  invalidReference: "hyperlink.error.invalidReference",
  invalidUrl: "hyperlink.error.invalidUrl",
  missingTarget: "hyperlink.error.missingTarget",
  noHyperlink: "hyperlink.error.noHyperlink",
  notActiveCell: "hyperlink.error.writeRejected",
  unknownName: "hyperlink.error.unknownName",
  unknownSheet: "hyperlink.error.unknownSheet",
  unsafeProtocol: "hyperlink.error.unsafeProtocol",
  writeRejected: "hyperlink.error.writeRejected",
};

const TARGET_LABEL_KEYS: Record<SpreadsheetHyperlinkTargetKind, UiMessageKey> = {
  url: "hyperlink.target.url",
  email: "hyperlink.target.email",
  sheet: "hyperlink.target.sheet",
  range: "hyperlink.target.range",
  namedRange: "hyperlink.target.namedRange",
};

export function HyperlinkDialogView<C extends HyperlinkCommand>({onClose, returnFocusToGrid, draft, setDraft, model, dispatch, displayLanguage}: HyperlinkDialogViewProps<C>) {
  const {t} = getUiStrings(displayLanguage);
  const titleId = useId();
  const firstControlRef = useRef<HTMLSelectElement>(null);
  const [executionError, setExecutionError] = useState<SpreadsheetHyperlinkErrorCode | null>(null);
  const [pending, setPending] = useState(false);
  const pendingRef = useRef(false);

  const closeDialog = useCallback(() => {
    onClose();
    requestAnimationFrame(() => returnFocusToGrid());
  }, [onClose, returnFocusToGrid]);

  useEffect(() => {
    firstControlRef.current?.focus();
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key !== "Escape") return;
      event.preventDefault();
      closeDialog();
    };
    document.addEventListener("keydown", handleKeyDown);
    return () => document.removeEventListener("keydown", handleKeyDown);
  }, [closeDialog]);

  const updateDraft = (partial: Partial<SpreadsheetHyperlinkAuthoringDraft>) => {
    setExecutionError(null);
    setDraft((current) => ({ ...current, ...partial }));
  };

  const changeTargetKind = (targetKind: SpreadsheetHyperlinkTargetKind) => {
    updateDraft({
      targetKind,
      targetText: targetKind === "range"
        ? "A1"
        : targetKind === "namedRange"
          ? model.namedRangeNames[0] ?? ""
          : "",
      sheetId: model.activeCell.sheetId,
    });
  };

  const execute = async (command: C | null | undefined) => {
    if (!command || pendingRef.current) return;
    pendingRef.current = true; setPending(true);
    try {
      const result = await dispatch(command);
      if (result.ok) closeDialog(); else setExecutionError(result.code);
    } catch {setExecutionError("writeRejected");}
    finally {pendingRef.current = false; setPending(false);}
  };
  const submit = () => {void execute(model.command);};
  const remove = () => {void execute(model.removeCommand);};

  const errorCode = executionError ?? model.errorCode;

  return (
    <div
      className="fixed inset-0 z-[80] flex items-center justify-center bg-black/25 p-4"
      onMouseDown={(event) => {
        if (event.target === event.currentTarget) closeDialog();
      }}
    >
      <form
        data-testid="hyperlink-dialog"
        role="dialog"
        aria-modal="true"
        aria-labelledby={titleId}
        className="max-h-[calc(100dvh-32px)] overflow-y-auto w-full max-w-[460px] rounded-2xl border border-gray-200 bg-white p-5 shadow-[0_24px_64px_rgba(15,23,42,0.24)]"
        onSubmit={(event) => {
          event.preventDefault();
          submit();
        }}
      >
        <h2 id={titleId} className="text-[18px] font-semibold text-gray-900">
          {t(model.existing ? "hyperlink.editTitle" : "hyperlink.createTitle")}
        </h2>

        <label className="mt-4 block text-[12px] font-medium text-gray-700">
          {t("hyperlink.targetType")}
          <select
            ref={firstControlRef}
            data-testid="hyperlink-target-kind"
            className="mt-1 h-9 w-full rounded-md border border-gray-300 bg-white px-2 text-[13px]"
            value={draft.targetKind}
            onChange={(event) => changeTargetKind(event.target.value as SpreadsheetHyperlinkTargetKind)}
          >
            {(Object.keys(TARGET_LABEL_KEYS) as SpreadsheetHyperlinkTargetKind[]).map((kind) => (
              <option key={kind} value={kind}>{t(TARGET_LABEL_KEYS[kind])}</option>
            ))}
          </select>
        </label>

        <label className="mt-3 block text-[12px] font-medium text-gray-700">
          {t("hyperlink.displayText")}
          <input
            data-testid="hyperlink-display-text"
            className="mt-1 h-9 w-full rounded-md border border-gray-300 px-2 text-[13px]"
            value={draft.displayText}
            onChange={(event) => updateDraft({ displayText: event.target.value })}
          />
        </label>

        {draft.targetKind === "range" || draft.targetKind === "sheet" ? (
          <label className="mt-3 block text-[12px] font-medium text-gray-700">
            {t("hyperlink.sheet")}
            <select
              data-testid="hyperlink-sheet"
              className="mt-1 h-9 w-full rounded-md border border-gray-300 bg-white px-2 text-[13px]"
              value={draft.sheetId}
              onChange={(event) => updateDraft({ sheetId: event.target.value })}
            >
              {model.sheets.map((sheet) => (
                <option key={sheet.id} value={sheet.id}>{sheet.name}</option>
              ))}
            </select>
          </label>
        ) : null}

        {draft.targetKind !== "sheet" ? (
          <label className="mt-3 block text-[12px] font-medium text-gray-700">
            {draft.targetKind === "email"
              ? t("hyperlink.address")
              : draft.targetKind === "range"
                ? t("hyperlink.reference")
                : draft.targetKind === "namedRange"
                  ? t("hyperlink.namedRange")
                  : t("hyperlink.url")}
            {draft.targetKind === "namedRange" ? (
              <select
                data-testid="hyperlink-target"
                className="mt-1 h-9 w-full rounded-md border border-gray-300 bg-white px-2 text-[13px]"
                value={draft.targetText}
                onChange={(event) => updateDraft({ targetText: event.target.value })}
              >
                <option value="">—</option>
                {model.namedRangeNames.map((name) => <option key={name}>{name}</option>)}
              </select>
            ) : (
              <input
                data-testid="hyperlink-target"
                type={draft.targetKind === "email" ? "email" : "text"}
                className="mt-1 h-9 w-full rounded-md border border-gray-300 px-2 text-[13px]"
                value={draft.targetText}
                placeholder={draft.targetKind === "url" ? "https://example.com" : undefined}
                onChange={(event) => updateDraft({ targetText: event.target.value })}
              />
            )}
          </label>
        ) : null}

        <label className="mt-3 block text-[12px] font-medium text-gray-700">
          {t("hyperlink.tooltip")}
          <input
            data-testid="hyperlink-tooltip"
            className="mt-1 h-9 w-full rounded-md border border-gray-300 px-2 text-[13px]"
            value={draft.tooltip}
            onChange={(event) => updateDraft({ tooltip: event.target.value })}
          />
        </label>

        {errorCode && errorCode !== "missingTarget" ? (
          <p role="alert" className="mt-3 text-[12px] text-red-600">{t(ERROR_KEYS[errorCode])}</p>
        ) : null}

        <div className="mt-5 flex items-center justify-between gap-2">
          <div>
            {model.removeCommand ? (
              <button
                type="button"
                data-testid="hyperlink-remove"
                className="rounded-lg px-3 py-2 text-[13px] text-red-700 hover:bg-red-50"
                disabled={pending}
                onClick={remove}
              >
                {t("hyperlink.remove")}
              </button>
            ) : null}
          </div>
          <div className="flex gap-2">
            <button
              type="button"
              className="rounded-lg bg-gray-100 px-4 py-2 text-[13px] text-gray-800 hover:bg-gray-200"
              onClick={closeDialog}
            >
              {t("hyperlink.cancel")}
            </button>
            <button
              type="submit"
              data-testid="hyperlink-save"
              disabled={pending || !model.command}
              className="rounded-lg bg-green-700 px-5 py-2 text-[13px] font-medium text-white hover:bg-green-800 disabled:cursor-not-allowed disabled:bg-gray-300"
            >
              {t("hyperlink.save")}
            </button>
          </div>
        </div>
      </form>
    </div>
  );
}

import { useRef } from "react";
import type {
  HyperlinkAuthoringDraft,
  HyperlinkErrorCode,
  HyperlinkTargetKind,
} from "./spreadsheet-ui-session";
import type {WorkbookHyperlinkCommand, WorkbookHyperlinkReadModel} from "./spreadsheet-ui-session";
import type {DisplayLanguageSetting} from "./display-language";
import {getUiStrings, type UiMessageKey} from "./ui-messages";
import {ModalDialog, type ModalDialogHandle} from "./kit/ModalDialog";
import {Button} from "./kit/Button";
import {Field} from "./kit/Field";
import {Select, TextInput} from "./kit/inputs";
import {InlineError} from "./kit/InlineError";
import {useSessionSubmit} from "./kit/use-session-submit";
interface HyperlinkDialogViewProps {
  onClose(): void;
  returnFocusToGrid(): void;
  displayLanguage?: DisplayLanguageSetting;
  draft: HyperlinkAuthoringDraft;
  setDraft: React.Dispatch<React.SetStateAction<HyperlinkAuthoringDraft>>;
  model: WorkbookHyperlinkReadModel;
  dispatch(command: WorkbookHyperlinkCommand): {ok: true} | {ok: false; code: HyperlinkErrorCode} | Promise<{ok: true} | {ok: false; code: HyperlinkErrorCode}>;
}

const ERROR_KEYS: Record<HyperlinkErrorCode, UiMessageKey> = {
  alreadyExists: "hyperlink.error.writeRejected",
  editing: "hyperlink.error.editing",
  invalidEmail: "hyperlink.error.invalidEmail",
  wholeAxisUnsupported: "referenceField.wholeAxisUnsupported",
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

const TARGET_LABEL_KEYS: Record<HyperlinkTargetKind, UiMessageKey> = {
  url: "hyperlink.target.url",
  email: "hyperlink.target.email",
  sheet: "hyperlink.target.sheet",
  range: "hyperlink.target.range",
  namedRange: "hyperlink.target.namedRange",
};

export function HyperlinkDialogView({onClose, returnFocusToGrid, draft, setDraft, model, dispatch, displayLanguage}: HyperlinkDialogViewProps) {
  const {t} = getUiStrings(displayLanguage);
  const dialog = useRef<ModalDialogHandle>(null);
  const firstControlRef = useRef<HTMLSelectElement>(null), targetTextRef = useRef<HTMLInputElement>(null);
  // The dialog opens on the field the user types the link into (the address); targets picked from a list start on the
  // target type instead.
  const initialFocusRef = {get current(): HTMLElement | null {return targetTextRef.current ?? firstControlRef.current;}};
  const submission = useSessionSubmit<HyperlinkErrorCode>({toError: () => "writeRejected"});
  const {busy: pending, setError: setExecutionError} = submission;

  const updateDraft = (partial: Partial<HyperlinkAuthoringDraft>) => {
    setExecutionError(undefined);
    setDraft((current) => ({ ...current, ...partial }));
  };

  const changeTargetKind = (targetKind: HyperlinkTargetKind) => {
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

  const execute = async (command: WorkbookHyperlinkCommand | null | undefined) => {
    if (!command) return;
    const result = await submission.run(() => dispatch(command));
    if (!result) return;
    if (result.ok) dialog.current?.close(); else setExecutionError(result.code);
  };
  const submit = () => {void execute(model.command);};
  const remove = () => {void execute(model.removeCommand);};

  const errorCode = submission.error ?? model.errorCode;
  const targetLabel = draft.targetKind === "email"
    ? t("hyperlink.address")
    : draft.targetKind === "range"
      ? t("hyperlink.reference")
      : draft.targetKind === "namedRange"
        ? t("hyperlink.namedRange")
        : t("hyperlink.url");

  return (
    <ModalDialog
      ref={dialog}
      testId="hyperlink-dialog"
      size="lg"
      title={t(model.existing ? "hyperlink.editTitle" : "hyperlink.createTitle")}
      initialFocusRef={initialFocusRef}
      onClose={onClose}
      onReturnFocus={returnFocusToGrid}
      onSubmit={submit}
      footer={<>
        {model.removeCommand ? (
          <Button variant="danger-subtle" className="mr-auto" data-testid="hyperlink-remove" disabled={pending} onClick={remove}>
            {t("hyperlink.remove")}
          </Button>
        ) : null}
        <Button onClick={() => dialog.current?.close()}>{t("hyperlink.cancel")}</Button>
        <Button type="submit" variant="primary" data-testid="hyperlink-save" disabled={pending || !model.command}>
          {t("hyperlink.save")}
        </Button>
      </>}
    >
      <div className="mt-4 flex flex-col gap-3">
        <Field label={t("hyperlink.targetType")}>
          <Select
            ref={firstControlRef}
            data-testid="hyperlink-target-kind"
            value={draft.targetKind}
            onChange={(event) => changeTargetKind(event.target.value as HyperlinkTargetKind)}
          >
            {(Object.keys(TARGET_LABEL_KEYS) as HyperlinkTargetKind[]).map((kind) => (
              <option key={kind} value={kind}>{t(TARGET_LABEL_KEYS[kind])}</option>
            ))}
          </Select>
        </Field>

        <Field label={t("hyperlink.displayText")}>
          <TextInput
            data-testid="hyperlink-display-text"
            value={draft.displayText}
            onChange={(event) => updateDraft({ displayText: event.target.value })}
          />
        </Field>

        {draft.targetKind === "range" || draft.targetKind === "sheet" ? (
          <Field label={t("hyperlink.sheet")}>
            <Select
              data-testid="hyperlink-sheet"
              value={draft.sheetId}
              onChange={(event) => updateDraft({ sheetId: event.target.value })}
            >
              {model.sheets.map((sheet) => (
                <option key={sheet.id} value={sheet.id}>{sheet.name}</option>
              ))}
            </Select>
          </Field>
        ) : null}

        {draft.targetKind !== "sheet" ? (
          <Field label={targetLabel}>
            {draft.targetKind === "namedRange" ? (
              <Select
                data-testid="hyperlink-target"
                value={draft.targetText}
                onChange={(event) => updateDraft({ targetText: event.target.value })}
              >
                <option value="">—</option>
                {model.namedRangeNames.map((name) => <option key={name}>{name}</option>)}
              </Select>
            ) : (
              <TextInput
                ref={targetTextRef}
                data-testid="hyperlink-target"
                type={draft.targetKind === "email" ? "email" : "text"}
                value={draft.targetText}
                placeholder={draft.targetKind === "url" ? "https://example.com" : undefined}
                onChange={(event) => updateDraft({ targetText: event.target.value })}
              />
            )}
          </Field>
        ) : null}

        <Field label={t("hyperlink.tooltip")}>
          <TextInput
            data-testid="hyperlink-tooltip"
            value={draft.tooltip}
            onChange={(event) => updateDraft({ tooltip: event.target.value })}
          />
        </Field>

        {errorCode && errorCode !== "missingTarget" ? (
          <InlineError>{t(ERROR_KEYS[errorCode])}</InlineError>
        ) : null}
      </div>
    </ModalDialog>
  );
}

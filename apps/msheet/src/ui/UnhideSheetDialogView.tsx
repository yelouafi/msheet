import {useRef, useState} from "react";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {ModalDialog, type ModalDialogHandle} from "./kit/ModalDialog";
import {Button} from "./kit/Button";
import {Field} from "./kit/Field";
import {InlineError} from "./kit/InlineError";
import {Select} from "./kit/inputs";
import {useSessionSubmit} from "./kit/use-session-submit";

export interface UnhideSheetDialogViewProps {
  hiddenSheets: readonly {id: string; name: string}[];
  displayLanguage?: DisplayLanguageSetting;
  onReturnFocus?: () => void;
  onClose(): void;
  onSubmit(sheetId: string): boolean | Promise<boolean>;
}

export function UnhideSheetDialogView({hiddenSheets, onClose, onSubmit, displayLanguage, onReturnFocus}: UnhideSheetDialogViewProps) {
  const {t} = getUiStrings(displayLanguage);
  const dialog = useRef<ModalDialogHandle>(null), selectRef = useRef<HTMLSelectElement>(null);
  const [sheetId, setSheetId] = useState(hiddenSheets[0]?.id ?? "");
  const submission = useSessionSubmit<boolean>({toError: () => true}), {busy: pending, error: failed, setError: setFailed} = submission;
  return <ModalDialog ref={dialog} title={t("sheet.unhideTitle")} description={t("sheet.unhideDescription")} testId="unhide-sheet-dialog"
    initialFocusRef={selectRef} onClose={onClose} onReturnFocus={onReturnFocus}
    onSubmit={() => {
      if (!sheetId) return;
      void submission.run(() => onSubmit(sheetId)).then(ok => {
        if (ok) dialog.current?.close(); else if (ok === false) setFailed(true);
      });
    }}
    footer={<>
      <Button onClick={() => dialog.current?.close()}>{t("sheet.cancel")}</Button>
      <Button type="submit" variant="primary" data-testid="unhide-sheet-submit" disabled={pending || !hiddenSheets.some(sheet => sheet.id === sheetId)}>{t("sheet.unhide")}</Button>
    </>}>
    <Field className="mt-4" label={t("sheet.unhideSelection")}>
      <Select ref={selectRef} data-testid="unhide-sheet-select" value={sheetId} onChange={event => {setSheetId(event.target.value); setFailed(undefined);}}>
        {hiddenSheets.map(sheet => <option key={sheet.id} value={sheet.id}>{sheet.name}</option>)}
      </Select>
    </Field>
    {failed ? <InlineError className="mt-3 rounded-popover bg-danger-subtle px-3 py-2">{t("sheet.unhideFailed")}</InlineError> : null}
  </ModalDialog>;
}

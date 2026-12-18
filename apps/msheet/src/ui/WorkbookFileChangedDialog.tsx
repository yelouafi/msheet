import {useRef} from "react";
import type {WorkbookFileChangedChoice} from "../browser-persistence/workbook-library-host";
import type {DisplayLanguageSetting} from "./display-language";
import {getUiStrings} from "./ui-messages";
import {Button} from "./kit/Button";
import {Choice, ChoiceList} from "./kit/ChoiceList";
import {ModalDialog, type ModalDialogHandle} from "./kit/ModalDialog";

/**
 * Save found the linked file changed on disk since msheet last read or wrote it: overwrite it, save elsewhere, or
 * cancel. Closing the dialog any other way cancels. Save as… is the safe first focus; Overwrite is the danger action.
 */
export function WorkbookFileChangedDialog({fileName, onChoose, returnFocusToGrid, displayLanguage}: {
  fileName: string; onChoose(choice: WorkbookFileChangedChoice): void;
  returnFocusToGrid(): void; displayLanguage?: DisplayLanguageSetting;
}) {
  const {t} = getUiStrings(displayLanguage), dialog = useRef<ModalDialogHandle>(null), safe = useRef<HTMLButtonElement>(null);
  const choice = useRef<WorkbookFileChangedChoice>("cancel");
  const choose = (next: WorkbookFileChangedChoice) => {choice.current = next; dialog.current?.close();};
  return <ModalDialog ref={dialog} title={t("fileChanged.title")} testId="workbook-file-changed-dialog" size="lg" initialFocusRef={safe}
    onClose={() => onChoose(choice.current)} onReturnFocus={returnFocusToGrid} dismissOnBackdrop
    footer={<Button onClick={() => choose("cancel")}>{t("library.cancel")}</Button>}>
    <p className="mt-3">{t("fileChanged.message", {fileName})}</p>
    <ChoiceList className="mt-4">
      <Choice action={<Button ref={safe} variant="primary" onClick={() => choose("saveAs")}>{t("fileChanged.saveAs")}</Button>}
        description={t("fileChanged.saveAsHint")} />
      <Choice action={<Button variant="danger-subtle" onClick={() => choose("overwrite")}>{t("fileChanged.overwrite", {fileName})}</Button>}
        description={t("fileChanged.overwriteHint")} />
    </ChoiceList>
  </ModalDialog>;
}

import {useRef} from "react";
import type {WorkbookLibraryEntry} from "../browser-persistence/workbook-library";
import type {DisplayLanguageSetting} from "./display-language";
import {getUiStrings} from "./ui-messages";
import {workbookFileStem, workbookLibraryLabel} from "./workbook-library-label";
import {Button} from "./kit/Button";
import {Choice, ChoiceList} from "./kit/ChoiceList";
import {ModalDialog, type ModalDialogHandle} from "./kit/ModalDialog";

export type WorkbookReopenChoice = "open" | "replace" | "both" | "cancel";
/** `hasVersions`: the saved copy has a version history, which "Replace saved copy" deletes with it. */
export interface WorkbookReopenPrompt {entry: WorkbookLibraryEntry; fileName: string; exact: boolean; hasVersions?: boolean}
export type ChooseWorkbookReopen = (prompt: WorkbookReopenPrompt) => Promise<WorkbookReopenChoice>;

export function WorkbookReopenDialog({prompt, onChoose, returnFocusToGrid, displayLanguage}: {
  prompt: WorkbookReopenPrompt; onChoose(choice: WorkbookReopenChoice): void;
  returnFocusToGrid(): void; displayLanguage?: DisplayLanguageSetting;
}) {
  const {t, language} = getUiStrings(displayLanguage), dialog = useRef<ModalDialogHandle>(null), primary = useRef<HTMLButtonElement>(null);
  const choice = useRef<WorkbookReopenChoice>("cancel");
  const choose = (next: WorkbookReopenChoice) => {choice.current = next; dialog.current?.close();};
  const primaryChoice = prompt.exact ? "open" : "both";
  // Replacing loses the edits saved in this browser since the copy was created (version 1).
  const loses = prompt.entry.version > 1;
  const option = (value: "open" | "replace" | "both") => {
    const action = <Button ref={value === primaryChoice ? primary : undefined}
      variant={value === primaryChoice ? "primary" : value === "replace" && loses ? "danger-subtle" : "secondary"} onClick={() => choose(value)}>
      {t(value === "open" ? "fileReopen.openSaved" : value === "both" ? "fileReopen.keepBoth" : "fileReopen.replaceSaved")}
    </Button>;
    return <Choice key={value} action={action}
      description={t(value === "open" ? "fileReopen.openSavedHint" : value === "both" ? "fileReopen.keepBothHint" : prompt.hasVersions ? "fileReopen.replaceHintHistory" : "fileReopen.replaceHint")}
      warning={value === "replace" && loses ? t("fileReopen.lossWarning") : undefined} />;
  };
  // Name the saved entry only when the library shows it under another name than the file's.
  const label = workbookLibraryLabel(prompt.entry, t("workbook.untitled")), fileStem = workbookFileStem(prompt.fileName);
  const named = label.toLowerCase() !== fileStem.toLowerCase() && label.toLowerCase() !== prompt.fileName.toLowerCase();
  const values = {fileName: prompt.fileName, name: label,
    date: new Date(prompt.entry.updatedAt).toLocaleString(language, {dateStyle: "medium", timeStyle: "short"})};
  return <ModalDialog ref={dialog} title={t("fileReopen.title")} testId="workbook-reopen-dialog" size="lg" initialFocusRef={primary}
    onClose={() => onChoose(choice.current)} onReturnFocus={returnFocusToGrid} dismissOnBackdrop
    footer={<Button onClick={() => choose("cancel")}>{t("library.cancel")}</Button>}>
    <p className="mt-3">{t(prompt.exact ? named ? "fileReopen.exactNamed" : "fileReopen.exact"
      : named ? "fileReopen.differentNamed" : "fileReopen.different", values)}</p>
    <ChoiceList className="mt-4">
      {option(primaryChoice)}
      {option("replace")}
      {option(prompt.exact ? "both" : "open")}
    </ChoiceList>
  </ModalDialog>;
}

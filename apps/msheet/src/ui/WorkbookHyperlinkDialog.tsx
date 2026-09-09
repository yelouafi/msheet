import {useState} from "react";
import {HyperlinkDialogView} from "./HyperlinkDialogView";
import {getWorkbookHyperlinkReadModel, type WorkbookHyperlinkCommand, type WorkbookSession} from "./spreadsheet-ui-session";
import type {DisplayLanguageSetting} from "./display-language";
export function WorkbookHyperlinkDialog({session, onClose, returnFocusToGrid, displayLanguage}: {
  session: WorkbookSession; onClose(): void; returnFocusToGrid(): void; displayLanguage?: DisplayLanguageSetting;
}) {
  const [snapshot] = useState(session.snapshot);
  const [draft, setDraft] = useState(() => ({...getWorkbookHyperlinkReadModel(snapshot).draft}));
  return <HyperlinkDialogView<WorkbookHyperlinkCommand> onClose={onClose} returnFocusToGrid={returnFocusToGrid} displayLanguage={displayLanguage}
    draft={draft} setDraft={setDraft} model={getWorkbookHyperlinkReadModel(snapshot, draft)} dispatch={async command => {
      const result = await session.execute(command);
      return result.status === "rejected" ? {ok: false, code: "writeRejected"} : {ok: true};
    }} />;
}

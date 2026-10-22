import {useEffect, useState, useSyncExternalStore} from "react";
import {createWorkbookDataValidationEditor, type WorkbookSession} from "./spreadsheet-ui-session";
import type {DisplayLanguageSetting} from "./display-language";
import {DataValidationDialogView} from "./DataValidationDialogView";

export function WorkbookDataValidationDialog({session, displayLanguage = "", onClose, returnFocusToGrid}: {
  session: WorkbookSession; displayLanguage?: DisplayLanguageSetting; onClose: () => void; returnFocusToGrid: () => void;
}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot);
  const [binding, setBinding] = useState<{session: WorkbookSession; editor: ReturnType<typeof createWorkbookDataValidationEditor>}>();
  useEffect(() => {setBinding({session, editor: createWorkbookDataValidationEditor(session)});}, [session]);
  const editor = binding?.session === session ? binding.editor : undefined;
  const unavailable = editor && !snapshot.workbook.sheets.some(sheet => sheet.id === editor.sheetId && sheet.visibility === "visible");
  useEffect(() => {if (unavailable) {onClose(); returnFocusToGrid();}}, [unavailable, onClose, returnFocusToGrid]);
  if (!editor || unavailable) return null;
  const model = editor.read();
  return model ? <DataValidationDialogView actions={editor} picker={session} viewModel={model} displayLanguage={displayLanguage}
    readError={model.sourceReadError} onClose={onClose} returnFocusToGrid={returnFocusToGrid} /> : null;
}

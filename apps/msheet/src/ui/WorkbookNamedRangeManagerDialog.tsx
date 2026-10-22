import {useMemo, useSyncExternalStore} from "react";
import {getWorkbookNamedRangeManagerReadModel, type WorkbookSession} from "./spreadsheet-ui-session";
import {NamedRangeManagerView} from "./NamedRangeManagerView";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";

export function WorkbookNamedRangeManagerDialog({session, displayLanguage, onClose, returnFocusToGrid}: {
  session: WorkbookSession;
  displayLanguage?: DisplayLanguageSetting;
  onClose: () => void;
  returnFocusToGrid: () => void;
}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot);
  const actions = useMemo(() => ({dispatchCommand: session.dispatchNamedRangeCommand}), [session]);
  return <NamedRangeManagerView picker={session} model={{actions, viewModel: getWorkbookNamedRangeManagerReadModel(snapshot)}}
    t={getUiStrings(displayLanguage).t} onClose={onClose} returnFocusToGrid={returnFocusToGrid} />;
}

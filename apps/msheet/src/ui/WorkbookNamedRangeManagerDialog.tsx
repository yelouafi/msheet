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
  const actions = useMemo(() => ({
    dispatchCommand: session.dispatchNamedRangeCommand,
    captureSelection: () => {
      const snapshot = session.snapshot();
      return {sheetId: snapshot.activeSheetId, selection: snapshot.selection};
    },
    restoreSelection: (saved: {sheetId: string; selection: ReturnType<WorkbookSession["snapshot"]>["selection"]}) => session.restoreSelection(saved.sheetId, saved.selection),
  }), [session]);
  return <NamedRangeManagerView model={{actions, viewModel: getWorkbookNamedRangeManagerReadModel(snapshot)}}
    t={getUiStrings(displayLanguage).t} onClose={onClose} returnFocusToGrid={returnFocusToGrid} />;
}

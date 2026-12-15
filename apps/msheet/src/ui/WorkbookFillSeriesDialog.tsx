import {useCallback, useState, useSyncExternalStore} from "react";
import {getWorkbookToolbarFillReadModel, type WorkbookSession} from "./spreadsheet-ui-session";
import type {WorkbookCommandOutcome} from "@msheet/workbook-runtime";
import type {DisplayLanguageSetting} from "./display-language";
import {FillSeriesDialogView} from "./FillSeriesDialogView";

/** Browser drafts/pending/error presentation only. */
export function WorkbookFillSeriesDialog({session, onClose, returnFocusToGrid, onOutcome, onError, displayLanguage}: {
  session: WorkbookSession;
  displayLanguage?: DisplayLanguageSetting;
  onClose: () => void;
  returnFocusToGrid?: () => void;
  onOutcome: (outcome: WorkbookCommandOutcome) => void;
  onError: (error: unknown) => void;
}) {
  const subscribe = useCallback((listener: () => void) => session.subscribe(listener), [session]);
  const snapshot = useSyncExternalStore(subscribe, session.snapshot, session.snapshot);
  const model = getWorkbookToolbarFillReadModel(snapshot);
  const [error, setError] = useState<string>();
  return <FillSeriesDialogView displayLanguage={displayLanguage} viewModel={model.series} error={error} onClose={onClose} returnFocusToGrid={returnFocusToGrid} onSubmit={async options => {
    setError(undefined);
    try {
      const result = await session.fillSelection(options);
      onOutcome(result);
      if (result.status === "rejected") {setError(result.message); return false;}
      return true;
    } catch (failure) {onError(failure); return false;}
  }} />;
}

import {useMemo, useSyncExternalStore} from "react";
import {getWorkbookStatusBarReadModel, getWorkbookToolbarSheetViewReadModel, createWorkbookSheetZoomCommand, type WorkbookSession, type WorkbookSessionCommand} from "./spreadsheet-ui-session";
import type {DisplayLanguageSetting} from "./display-language";
import {getUiStrings} from "./ui-messages";
import {StatusBarContent} from "./StatusBarContent";

export function WorkbookStatusBar({session, execute, displayLanguage}: {
  session: WorkbookSession; execute: (command: WorkbookSessionCommand, returnFocus?: boolean) => void; displayLanguage?: DisplayLanguageSetting;
}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot);
  const zoom = getWorkbookToolbarSheetViewReadModel(snapshot).zoom;
  const model = useMemo(() => ({...getWorkbookStatusBarReadModel(snapshot), ...snapshot.workbook.settings}), [snapshot]);
  const {t} = getUiStrings(displayLanguage);
  const dispatch = (command: WorkbookSessionCommand | null) => command ? (returnFocus = true) => execute(command, returnFocus) : null;
  return <StatusBarContent model={model} t={t} sheetId={snapshot.activeSheetId} zoom={zoom.percent} onZoomChange={value => execute(createWorkbookSheetZoomCommand(snapshot, value), false)}
    zoomIn={dispatch(zoom.zoomIn)} zoomOut={dispatch(zoom.zoomOut)}
    resetZoom={dispatch(zoom.reset)} />;
}

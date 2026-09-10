import {useMemo, useSyncExternalStore} from "react";
import {getWorkbookStatusBarReadModel, type WorkbookSession} from "./spreadsheet-ui-session";
import type {WorkbookGridView} from "./spreadsheet-ui-renderer";
import type {DisplayLanguageSetting} from "./display-language";
import {getUiStrings} from "./ui-messages";
import {StatusBarContent} from "./StatusBarContent";

export function WorkbookStatusBar({session, view, displayLanguage}: {
  session: WorkbookSession; view: WorkbookGridView; displayLanguage?: DisplayLanguageSetting;
}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot);
  const grid = useSyncExternalStore(view.subscribe, view.snapshot);
  const model = useMemo(() => ({...getWorkbookStatusBarReadModel(snapshot), ...snapshot.workbook.settings}), [snapshot]);
  const {t} = getUiStrings(displayLanguage);
  return <StatusBarContent model={model} t={t} zoom={grid.zoomPercent} onZoomChange={zoom => view.setZoom(zoom)} />;
}

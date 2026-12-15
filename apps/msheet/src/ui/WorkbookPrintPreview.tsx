import {measurePrintTextWidthPx} from "./workbook-print-text-measurement";
import type {SpreadsheetPrintPreviewContext} from "@msheet/renderer";
import {useMemo, useRef, useState, useSyncExternalStore} from "react";
import {createSpreadsheetPrintPreviewViewModel} from "@msheet/renderer";
import {PrintPreviewView} from "./PrintPreviewView";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {createWorkbookPrintSettingsCommand, getWorkbookPrintReadModel, getWorkbookPrintControlsReadModel,
  type SpreadsheetPrintCommand, type WorkbookSession} from "./spreadsheet-ui-session";

export function WorkbookPrintPreview({session, displayLanguage, onClose, workbookName, returnFocusToGrid, measureTextWidthPx = measurePrintTextWidthPx}: {
  measureTextWidthPx?: SpreadsheetPrintPreviewContext["measureTextWidthPx"];
  session: WorkbookSession; displayLanguage?: DisplayLanguageSetting; onClose(): void; workbookName?: string; returnFocusToGrid?: () => void;
}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot), {t} = getUiStrings(displayLanguage);
  const [openedAt] = useState(() => new Date()), [pending, setPending] = useState(false), [error, setError] = useState<string>();
  const busy = useRef(false);
  const model = useMemo(() => {
    try {
      const readModel = getWorkbookPrintReadModel(snapshot);
      return {readModel, viewModel: createSpreadsheetPrintPreviewViewModel(readModel, {
        measureTextWidthPx, maxPages: 1_000, maxAxisItems: 100_000,
        workbookName: workbookName ?? t("workbook.untitled"), now: openedAt, locale: readModel.locale,
      })};
    } catch (failure) {return {error: failure instanceof Error ? failure.message : String(failure)};}
  }, [snapshot, workbookName, openedAt, t, measureTextWidthPx]);
  const controls = getWorkbookPrintControlsReadModel(snapshot);
  const dispatch = (intent: SpreadsheetPrintCommand) => {
    if (busy.current) return;
    setError(undefined);
    if (intent.kind === "setPrintScope") {session.setPrintScope(intent.scope); return;}
    busy.current = true; setPending(true);
    void session.execute(createWorkbookPrintSettingsCommand(snapshot, intent)).then(result => {
      if (result.status === "rejected") setError(result.message);
    }, failure => setError(failure instanceof Error ? failure.message : String(failure)))
      .finally(() => {busy.current = false; setPending(false);});
  };
  // A failed read still presents scope/settings controls so a smaller print area
  // can be chosen. Never expose an incomplete page collection to browser printing.
  const readModel = model.readModel ?? {...controls, sheets: []};
  return <PrintPreviewView onClose={onClose} returnFocusToGrid={returnFocusToGrid} displayLanguage={displayLanguage} activeSettings={controls.activeSettings}
    readModel={readModel} viewModel={model.viewModel ?? {pages: [], pageCount: 0, warnings: []}}
    settingsDisabled={!controls.enabled} pending={pending} error={model.error ?? error}
    actions={{setScope: scope => dispatch({kind: "setPrintScope", scope}),
      updateActiveSheetSettings: settings => dispatch({kind: "setActiveSheetPrintSettings", settings}), dispatchPrintCommand: dispatch}} />;
}

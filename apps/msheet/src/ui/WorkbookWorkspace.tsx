import {WorkbookRemoveDuplicatesDialog} from "./WorkbookRemoveDuplicatesDialog";
import {getWorkbookObjectDuplicationReadModel} from "./spreadsheet-ui-session";
import {WorkbookNamedRangeManagerDialog} from "./WorkbookNamedRangeManagerDialog";
import {WorkbookPrintPreview} from "./WorkbookPrintPreview";
import {WorkbookHyperlinkDialog} from "./WorkbookHyperlinkDialog";
import {getWorkbookHyperlinkReadModel, getWorkbookHyperlinkDestination} from "./spreadsheet-ui-session";
import {openSafeHyperlinkUrl} from "./hyperlink-browser";
import {WorkbookSlicerEditorPanel} from "./WorkbookSlicerEditorPanel";
import {getWorkbookSelectedSlicerId} from "./spreadsheet-ui-session";
import {WorkbookCreatePivotDialog} from "./WorkbookCreatePivotDialog";
import {WorkbookPivotTablePanel} from "./WorkbookPivotTablePanel";
import {WorkbookInsertChartButton} from "./WorkbookInsertChartButton";
import {WorkbookChartEditorPanel} from "./WorkbookChartEditorPanel";
import {WorkbookValidationFeedback} from "./WorkbookValidationFeedback";
import {WorkbookDataValidationDialog} from "./WorkbookDataValidationDialog";
import {WorkbookConditionalFormatPanel} from "./WorkbookConditionalFormatPanel";
import {WorkbookSettingsDialog} from "./WorkbookSettingsDialog";
import {WorkbookGoToDialog} from "./WorkbookGoToDialog";
import {WorkbookFileWarnings, type WorkbookFileNotice} from "./WorkbookFileWarnings";
import {useCallback, useEffect, useLayoutEffect, useRef, useState, useSyncExternalStore} from "react";
import type {WorkbookInteractionController, WorkbookInteractionResult} from "@msheet/interaction";
import {canInsertWorkbookPivot, getWorkbookActivePivotReport, getWorkbookChartPanelReadModel, getWorkbookDataValidationReadModel, getWorkbookToolbarFillReadModel, type WorkbookSession} from "./spreadsheet-ui-session";
import {WorkbookOpenButton} from "./WorkbookOpenButton";
import {WorkbookSaveCopyButton} from "./WorkbookSaveCopyButton";
import {WorkbookFormattingToolbar} from "./WorkbookFormattingToolbar";
import {WorkbookSheetTabs} from "./WorkbookSheetTabs";
import {WorkbookFormulaBar} from "./WorkbookFormulaBar";
import {WorkbookGrid} from "./WorkbookGrid";
import {WorkbookFindDialog} from "./WorkbookFindDialog";
import {WorkbookFillSeriesDialog} from "./WorkbookFillSeriesDialog";
import {getUiStrings, type UiMessageKey} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";

import type {WorkbookPersistenceState} from "../browser-persistence/workbook-session-persistence";

const directionLabels = {down: "fill.down", up: "fill.up", left: "fill.left", right: "fill.right"} as const satisfies Record<string, UiMessageKey>;
/** Replacement app composition. The host owns runtime lifetime, dimensions and persistence. */
export function WorkbookWorkspace({session, controller, viewport, displayLanguage, onError, persistenceState, onRetrySave, onSaveCopy, onOpenFile, legacyMigrated, onDownloadXlsx, fileNotice, onDisplayLanguageChange}: {
  onDisplayLanguageChange?: (language: DisplayLanguageSetting) => void;
  persistenceState?: WorkbookPersistenceState;
  onRetrySave?: () => void;
  legacyMigrated?: boolean;
  onOpenFile?: (file: File) => Promise<void>;
  onSaveCopy?: () => Promise<void>;
  onDownloadXlsx?: () => Promise<void>;
  fileNotice?: WorkbookFileNotice;
  session: WorkbookSession;
  controller: WorkbookInteractionController;
  viewport?: {width: number; height: number; scrollLeft: number; scrollTop: number};
  displayLanguage?: DisplayLanguageSetting;
  onError: (error: unknown) => void;
}) {
  const [removeDuplicatesOpen, setRemoveDuplicatesOpen] = useState(false);
  const [pivotCreationOpen, setPivotCreationOpen] = useState(false);
  const [validationOpen, setValidationOpen] = useState(false);
  const [conditionalFormatOpen, setConditionalFormatOpen] = useState(false);
  const [settingsOpen, setSettingsOpen] = useState(false);
  const [printOpen, setPrintOpen] = useState(false);
  const [hyperlinkOpen, setHyperlinkOpen] = useState(false);
  const [namedRangesOpen, setNamedRangesOpen] = useState(false);
  const [goToOpen, setGoToOpen] = useState(false);
  const [findMode, setFindMode] = useState<"find" | "replace">();
  const [formulaBarFocused, setFormulaBarFocused] = useState(false);
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot);
  const objectDuplication = getWorkbookObjectDuplicationReadModel(snapshot);
  const [chartEditorObjectId, setChartEditorObjectId] = useState<string | null>(null);
  const [slicerEditorObjectId, setSlicerEditorObjectId] = useState<string | null>(null);
  const selectedSlicerId = getWorkbookSelectedSlicerId(snapshot);
  const [pivotEditorId, setPivotEditorId] = useState<string | null>(null);
  const selectedPivotId = getWorkbookActivePivotReport(snapshot)?.id ?? null;
  const selectedChartId = getWorkbookChartPanelReadModel(snapshot)?.objectId ?? null;
  useEffect(() => {if (selectedChartId) {setSlicerEditorObjectId(null); setChartEditorObjectId(selectedChartId); setPivotEditorId(null); setConditionalFormatOpen(false);}}, [selectedChartId]);
  useEffect(() => {if (selectedPivotId && !selectedChartId && !selectedSlicerId) {setSlicerEditorObjectId(null); setPivotEditorId(selectedPivotId); setChartEditorObjectId(null); setConditionalFormatOpen(false);}}, [selectedPivotId, selectedChartId, selectedSlicerId]);
  useEffect(() => {if (selectedSlicerId) {setSlicerEditorObjectId(selectedSlicerId); setPivotEditorId(null); setChartEditorObjectId(null); setConditionalFormatOpen(false);}}, [selectedSlicerId]);
  const model = getWorkbookToolbarFillReadModel(snapshot), {t} = getUiStrings(displayLanguage);
  const root = useRef<HTMLDivElement>(null), gridHost = useRef<HTMLDivElement>(null);
  const [size, setSize] = useState({width: 1, height: 1});
  useLayoutEffect(() => {
    if (viewport || !gridHost.current) return;
    const host = gridHost.current;
    let active = true;
    const measure = () => {
      if (!active) return;
      const rect = host.getBoundingClientRect();
      const width = Math.max(1, rect.width), height = Math.max(1, rect.height);
      setSize(previous => previous.width === width && previous.height === height ? previous : {width, height});
    };
    const observer = new ResizeObserver(measure);
    observer.observe(host); measure();
    return () => {active = false; observer.disconnect();};
  }, [viewport !== undefined]);
  const gridViewport = viewport ?? {...size, scrollLeft: 0, scrollTop: 0};
  const [seriesOpen, setSeriesOpen] = useState(false), [message, setMessage] = useState<string>();
  const focusGrid = useCallback(() => root.current?.querySelector<HTMLElement>('[data-testid="workbook-grid"]')?.focus(), []);
  const closeSeries = useCallback(() => {setSeriesOpen(false); focusGrid();}, [focusGrid]);
  const outcome = useCallback((result: WorkbookInteractionResult) => {
    setMessage(result?.status === "rejected" && result.code !== "dataValidation" && result.code !== "canceled" ? result.message : undefined);
  }, []);
  const run = (operation: Promise<WorkbookInteractionResult>) => {
    void operation.then(outcome).catch(onError); focusGrid();
  };
  return <div ref={root} className="msheet-app-shell flex h-full min-h-0 flex-col overflow-hidden bg-white" data-testid="workbook-workspace"
    onKeyDownCapture={event => {
      if (printOpen || hyperlinkOpen || validationOpen || settingsOpen || event.defaultPrevented || event.altKey || event.shiftKey || event.nativeEvent.isComposing) return;
      const target = event.target;
      if (target instanceof Element && target.closest('input, textarea, select, [contenteditable="true"], [role="dialog"]')) return;
      const key = event.key.toLowerCase(), modifier = event.ctrlKey || event.metaKey;
      if (modifier && (key === "f" || key === "h")) {
        event.preventDefault(); event.stopPropagation(); setGoToOpen(false); setSeriesOpen(false);
        setFindMode(key === "f" ? "find" : "replace");
      } else if ((modifier && key === "g") || (!modifier && key === "f5")) {
        event.preventDefault(); event.stopPropagation(); setFindMode(undefined); setSeriesOpen(false); setGoToOpen(true);
      }
    }}>
    <div className="flex flex-wrap items-center gap-1 border-b border-gray-200 p-2">
      {onOpenFile ? <WorkbookOpenButton openFile={onOpenFile} displayLanguage={displayLanguage} /> : null}
      {onSaveCopy ? <WorkbookSaveCopyButton saveCopy={onSaveCopy} displayLanguage={displayLanguage} /> : null}
      {onDownloadXlsx ? <WorkbookSaveCopyButton saveCopy={onDownloadXlsx} displayLanguage={displayLanguage} label={t("file.downloadXlsx")} /> : null}
      {snapshot.pendingCommandCount > 0 ? <button type="button" data-testid="workbook-cancel-calculation"
        className="rounded px-3 py-1 text-sm hover:bg-gray-100" onClick={() => session.cancelPendingCommands()}>{t("workbook.cancelCalculation")}</button> : null}
      <button type="button" className="rounded px-3 py-1 text-sm hover:bg-gray-100 disabled:opacity-40" disabled={snapshot.history.undoDepth === 0} onClick={() => run(controller.dispatch({kind: "undo"}))}>{t("toolbar.undo")}</button>
      <button type="button" className="rounded px-3 py-1 text-sm hover:bg-gray-100 disabled:opacity-40" disabled={snapshot.history.redoDepth === 0} onClick={() => run(controller.dispatch({kind: "redo"}))}>{t("toolbar.redo")}</button>
      <button type="button" className="rounded px-3 py-1 text-sm hover:bg-gray-100" onClick={() => {setGoToOpen(false); setFindMode("find");}}>{t("find.tabFind")}</button>
      <button type="button" className="rounded px-3 py-1 text-sm hover:bg-gray-100" onClick={() => {setGoToOpen(false); setFindMode("replace");}}>{t("find.tabReplace")}</button>
      <button type="button" className="rounded px-3 py-1 text-sm hover:bg-gray-100" onClick={() => {setFindMode(undefined); setGoToOpen(true);}}>{t("goTo.dialogLabel")}</button>
      <button type="button" data-testid="workbook-remove-duplicates" disabled={!!snapshot.editing} className="rounded px-3 py-1 text-sm hover:bg-gray-100 disabled:opacity-40" onClick={() => setRemoveDuplicatesOpen(true)}>{t("toolbar.removeDuplicates.title")}</button>
      <button type="button" data-testid="workbook-named-ranges" disabled={!!snapshot.editing}
        className="rounded px-3 py-1 text-sm hover:bg-gray-100 disabled:opacity-40" onClick={() => setNamedRangesOpen(true)}>{t("namedRanges.title")}</button>
      <button type="button" data-testid="workbook-print-preview" disabled={!!snapshot.editing} className="rounded px-3 py-1 text-sm hover:bg-gray-100 disabled:opacity-40" onClick={() => setPrintOpen(true)}>{t("print.title")}</button>
      <button type="button" data-testid="workbook-hyperlink-edit" disabled={!getWorkbookHyperlinkReadModel(snapshot).enabled}
        className="rounded px-3 py-1 text-sm hover:bg-gray-100 disabled:opacity-40" onClick={() => setHyperlinkOpen(true)}>{t("hyperlink.createTitle")}</button>
      <button type="button" data-testid="workbook-hyperlink-follow" disabled={!getWorkbookHyperlinkDestination(snapshot).ok}
        className="rounded px-3 py-1 text-sm hover:bg-gray-100 disabled:opacity-40" onClick={() => {
          const destination = getWorkbookHyperlinkDestination(session.snapshot());
          if (!destination.ok) return;
          if (destination.kind === "external") openSafeHyperlinkUrl(destination.url);
          else {session.select(destination.sheetId, destination.selection); focusGrid();}
        }}>{t("hyperlink.open")}</button>
      {onDisplayLanguageChange ? <button type="button" className="rounded px-3 py-1 text-sm hover:bg-gray-100" onClick={() => {setGoToOpen(false); setFindMode(undefined); setSeriesOpen(false); setSettingsOpen(true);}}>{t("settings.title")}</button> : null}
      <button type="button" className="rounded px-3 py-1 text-sm hover:bg-gray-100" onClick={() => setConditionalFormatOpen(true)}>{t("conditionalFormat.title")}</button>
      <button type="button" disabled={!getWorkbookDataValidationReadModel(snapshot).enabled} className="rounded px-3 py-1 text-sm hover:bg-gray-100 disabled:opacity-40"
        onClick={() => {setGoToOpen(false); setFindMode(undefined); setSeriesOpen(false); setSettingsOpen(false); setValidationOpen(true);}}>{t("dataValidation.title")}</button>
      <button type="button" disabled={!selectedPivotId} className="rounded px-3 py-1 text-sm hover:bg-gray-100 disabled:opacity-40"
        onClick={() => {setPivotEditorId(selectedPivotId); setChartEditorObjectId(null); setConditionalFormatOpen(false);}}>{t("pivotTable.fieldListTitle")}</button>
      <button type="button" disabled={!canInsertWorkbookPivot(snapshot)} className="rounded px-3 py-1 text-sm hover:bg-gray-100 disabled:opacity-40"
        onClick={() => {setFindMode(undefined); setGoToOpen(false); setSeriesOpen(false); setPivotCreationOpen(true);}}>{t("pivotTable.title")}</button>
      <WorkbookInsertChartButton session={session} snapshot={snapshot} displayLanguage={displayLanguage} onOutcome={outcome} onError={onError} />
      {objectDuplication ? <button type="button" data-testid="workbook-duplicate-object" disabled={!objectDuplication.command}
        className="rounded px-3 py-1 text-sm hover:bg-gray-100 disabled:opacity-40"
        onClick={() => {if (objectDuplication.command) run(session.execute(objectDuplication.command));}}>{t("object.duplicate")}</button> : null}
      {model.directions.map(option => <button key={option.direction} type="button" disabled={!option.enabled}
        className="rounded px-3 py-1 text-sm hover:bg-gray-100 disabled:opacity-40"
        onClick={() => run(session.execute(option.command))}>{t(directionLabels[option.direction])}</button>)}
      <button type="button" disabled={!model.series.enabled} className="rounded px-3 py-1 text-sm hover:bg-gray-100 disabled:opacity-40"
        onClick={() => setSeriesOpen(true)}>{t("fill.series")}</button>
    </div>
    {persistenceState && persistenceState !== "idle" ? <div role={persistenceState === "error" ? "alert" : "status"} className="px-3 py-1 text-sm">
      {t(persistenceState === "saving" ? "workbook.saving" : persistenceState === "saved" ? "workbook.savedLocally" : "feedback.saveFailed")}
      {persistenceState === "error" && onRetrySave ? <button type="button" className="ml-3 rounded px-3 py-1 underline hover:bg-gray-100"
        onClick={onRetrySave}>{t("workbook.retrySave")}</button> : null}
    </div> : null}
    {legacyMigrated ? <p role="note" className="px-3 py-1 text-sm text-blue-800">{t("file.legacyMigrated")}</p> : null}
    <WorkbookValidationFeedback session={session} displayLanguage={displayLanguage} />
    <WorkbookFileWarnings notice={fileNotice} displayLanguage={displayLanguage} />
    <WorkbookFormattingToolbar session={session} displayLanguage={displayLanguage} onOutcome={outcome} onError={onError} returnFocusToGrid={focusGrid} />
    <WorkbookFormulaBar session={session} controller={controller} displayLanguage={displayLanguage} onOutcome={outcome} onError={onError}
      onFocusChange={setFormulaBarFocused} returnFocusToGrid={focusGrid} />
    {message ? <div role="alert" className="px-3 py-1 text-sm text-red-700">{message}</div> : null}
    <div className="flex min-h-0 flex-1">
    <div ref={gridHost} className="min-h-0 flex-1 overflow-hidden" data-testid="workbook-grid-host">
      <WorkbookGrid editorFocus={!formulaBarFocused} session={session} controller={controller} viewport={gridViewport} displayLanguage={displayLanguage} onOutcome={outcome} onError={onError} />
    </div>
    {conditionalFormatOpen ? <div className="relative w-[360px] max-w-full shrink-0" data-testid="workbook-conditional-format-panel">
      <WorkbookConditionalFormatPanel session={session} displayLanguage={displayLanguage} onClose={() => {setConditionalFormatOpen(false); focusGrid();}} onError={onError} />
    </div> : slicerEditorObjectId ? <div className="relative w-[360px] max-w-full shrink-0">
      <WorkbookSlicerEditorPanel session={session} objectId={slicerEditorObjectId} displayLanguage={displayLanguage}
        onClose={() => {setSlicerEditorObjectId(null); focusGrid();}} />
    </div> : pivotEditorId ? <div className="relative w-[360px] max-w-full shrink-0">
      <WorkbookPivotTablePanel session={session} pivotId={pivotEditorId} displayLanguage={displayLanguage}
        onClose={() => {setPivotEditorId(null); focusGrid();}} />
    </div> : chartEditorObjectId ? <div className="relative w-[360px] max-w-full shrink-0" data-testid="workbook-chart-editor-panel">
      <WorkbookChartEditorPanel session={session} objectId={chartEditorObjectId} displayLanguage={displayLanguage}
        onClose={() => setChartEditorObjectId(null)} returnFocusToGrid={focusGrid} />
    </div> : null}
    </div>
    <WorkbookSheetTabs session={session} displayLanguage={displayLanguage} onOutcome={outcome} onError={onError} />
    {pivotCreationOpen ? <WorkbookCreatePivotDialog session={session} displayLanguage={displayLanguage} onClose={() => setPivotCreationOpen(false)} returnFocusToGrid={focusGrid} /> : null}
    {validationOpen ? <WorkbookDataValidationDialog session={session} displayLanguage={displayLanguage} onClose={() => setValidationOpen(false)} returnFocusToGrid={focusGrid} /> : null}
    {settingsOpen && onDisplayLanguageChange ? <WorkbookSettingsDialog session={session} displayLanguage={displayLanguage} onDisplayLanguageChange={onDisplayLanguageChange} onClose={() => setSettingsOpen(false)} returnFocusToGrid={focusGrid} onError={onError} /> : null}
    {printOpen ? <WorkbookPrintPreview session={session} displayLanguage={displayLanguage} onClose={() => setPrintOpen(false)} /> : null}
    {hyperlinkOpen ? <WorkbookHyperlinkDialog session={session} displayLanguage={displayLanguage} onClose={() => setHyperlinkOpen(false)} returnFocusToGrid={focusGrid} /> : null}
    {removeDuplicatesOpen ? <WorkbookRemoveDuplicatesDialog session={session} displayLanguage={displayLanguage} onClose={() => setRemoveDuplicatesOpen(false)} returnFocusToGrid={focusGrid} /> : null}
    {namedRangesOpen ? <WorkbookNamedRangeManagerDialog session={session} displayLanguage={displayLanguage} onClose={() => setNamedRangesOpen(false)} returnFocusToGrid={focusGrid} /> : null}
    {goToOpen ? <WorkbookGoToDialog session={session} displayLanguage={displayLanguage} onClose={() => setGoToOpen(false)} returnFocusToGrid={focusGrid} /> : null}
    {findMode ? <WorkbookFindDialog session={session} initialMode={findMode} displayLanguage={displayLanguage} onClose={() => setFindMode(undefined)} returnFocusToGrid={focusGrid} /> : null}
    {seriesOpen ? <WorkbookFillSeriesDialog session={session} displayLanguage={displayLanguage} onClose={closeSeries} onOutcome={outcome} onError={onError} /> : null}
  </div>;
}

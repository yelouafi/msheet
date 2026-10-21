import {WorkbookColorThemeDialog} from "./WorkbookColorThemeDialog";
import {WorkbookProtectionDialog} from "./WorkbookProtectionDialog";
import {getWorkbookProtectionReadModel} from "./spreadsheet-ui-session";
import {WorkbookNoteDialog} from "./WorkbookNoteDialog";
import {getWorkbookNoteReadModel} from "./spreadsheet-ui-session";
import {WorkbookMessageBanner} from "./WorkbookMessageBanner";
import {InspectorRailView} from "./InspectorRailView";
import {WorkbookIdentityHeader} from "./WorkbookIdentityHeader";
import {WorkbookLibraryDialog, type WorkbookLibraryControls} from "./WorkbookLibraryDialog";
import {ToolbarAdaptiveGroup} from "./WorkbookToolbar";
import {ToolButton, Separator} from "./toolbar-primitives";
import {runWorkbookContextClipboard} from "./workbook-context-clipboard";
import {SearchIcon, UndoIcon, RedoIcon, CopyIcon, CutIcon, PasteIcon, FormatPainterIcon, TableCreateIcon, ChartIcon, PivotTableIcon, GearIcon, TextToColumnsIcon, DeleteIcon} from "./icons";
import {WorkbookCellShiftDialog} from "./WorkbookCellShiftDialog";
import {getWorkbookFormatPainterReadModel, getWorkbookCellShiftDialogReadModel} from "./spreadsheet-ui-session";
import {getWorkbookCommandFinderKeywords} from "./workbook-command-finder-items";
import {WorkbookCommandFinder, type WorkbookFinderHostCommand} from "./WorkbookCommandFinder";
import {WorkbookCreateTableDialog} from "./WorkbookCreateTableControls";
import {WorkbookPasteSpecialDialog} from "./WorkbookPasteSpecialControls";
import {getWorkbookCreateTableReadModel, getWorkbookPasteSpecialReadModel, getWorkbookToolbarSheetViewReadModel} from "./spreadsheet-ui-session";
import {createWorkbookChartInsertionViewModel} from "./spreadsheet-ui-renderer";
import {toggleWorkbookSplit} from "./workbook-split-controls";
import {WorkbookViewControls} from "./WorkbookViewControls";
import {useWorkbookGridView} from "./use-workbook-grid-view";
import {WorkbookTextToColumnsDialog} from "./WorkbookTextToColumnsDialog";
import {useWorkbookDelimitedTextControls, WorkbookDelimitedTextControlsView} from "./WorkbookDelimitedTextControls";
import {WorkbookRemoveDuplicatesDialog} from "./WorkbookRemoveDuplicatesDialog";
import {getWorkbookTextToColumnsAvailability, getWorkbookObjectDuplicationReadModel} from "./spreadsheet-ui-session";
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
import {WorkbookStatusBar} from "./WorkbookStatusBar";
import {WorkbookSheetTabs} from "./WorkbookSheetTabs";
import {WorkbookFormulaBar} from "./WorkbookFormulaBar";
import {WorkbookGrid} from "./WorkbookGrid";
import {WorkbookFindDialog} from "./WorkbookFindDialog";
import {WorkbookFillSeriesDialog} from "./WorkbookFillSeriesDialog";
import {UiLanguageProvider} from "./kit/ui-language";
import {getUiStrings, type UiMessageKey} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";

import type {WorkbookPersistenceState} from "../browser-persistence/workbook-session-persistence";
import type {WorkbookPositionBinding} from "../browser-persistence/workbook-position";

const directionLabels = {down: "fill.down", up: "fill.up", left: "fill.left", right: "fill.right"} as const satisfies Record<string, UiMessageKey>;
/** Replacement app composition. The host owns runtime lifetime, dimensions and persistence. */
export function WorkbookWorkspace({session, controller, viewport, displayLanguage, onError: onHostError, persistenceState, onRetrySave, onSaveCopy, onOpenFile, onDownloadXlsx, fileNotice, unopenableNotice, onDisplayLanguageChange, onNewWorkbook, workbookName, workbookId, library, position}: {
  position?: WorkbookPositionBinding;
  onNewWorkbook?: () => void | Promise<void>;
  workbookId?: string;
  library?: WorkbookLibraryControls;
  workbookName?: string;
  onDisplayLanguageChange?: (language: DisplayLanguageSetting) => void;
  persistenceState?: WorkbookPersistenceState;
  onRetrySave?: () => void;
  onOpenFile?: (file: File) => Promise<void>;
  onSaveCopy?: () => Promise<void>;
  onDownloadXlsx?: () => Promise<void>;
  fileNotice?: WorkbookFileNotice;
  /** Shown when startup could not open the stored workbook and began a new one. */
  unopenableNotice?: {name?: string; reason: string; onDownload?: () => void; onDismiss: () => void};
  session: WorkbookSession;
  controller: WorkbookInteractionController;
  viewport?: {width: number; height: number; scrollLeft: number; scrollTop: number};
  displayLanguage?: DisplayLanguageSetting;
  onError: (error: unknown) => void;
}) {
  const [messageHost, setMessageHost] = useState<HTMLDivElement | null>(null);
  const [message, setMessage] = useState<string>();
  const onError = useCallback((error: unknown) => {
    setMessage(getUiStrings(displayLanguage).t("feedback.operationFailed"));
    try {onHostError(error);} catch { /* Host reporting must not create another unhandled rejection. */ }
  }, [displayLanguage, onHostError]);
  const [cellShiftMode, setCellShiftMode] = useState<"insert" | "delete">();
  const [finderOpen, setFinderOpen] = useState(false), [createTableOpen, setCreateTableOpen] = useState(false), [pasteSpecialOpen, setPasteSpecialOpen] = useState(false);
  const [removeDuplicatesOpen, setRemoveDuplicatesOpen] = useState(false);
  const [textToColumnsOpen, setTextToColumnsOpen] = useState(false);
  const [pivotCreationOpen, setPivotCreationOpen] = useState(false);
  const [validationOpen, setValidationOpen] = useState(false);
  const [conditionalFormatOpen, setConditionalFormatOpen] = useState(false);
  const [colorThemeSession, setColorThemeSession] = useState<WorkbookSession | null>(null);
  useEffect(() => {setColorThemeSession(null);}, [session]);
  const [settingsOpen, setSettingsOpen] = useState(false);
  const [libraryOpen, setLibraryOpen] = useState(false);
  const [printOpen, setPrintOpen] = useState(false);
  const [protectionMode,setProtectionMode] = useState<"sheet"|"cells">();
  useEffect(()=>{setProtectionMode(undefined);},[session]);
  const [noteMode,setNoteMode] = useState<"view"|"edit">();
  useEffect(()=>{setNoteMode(undefined);},[session]);
  const [hyperlinkOpen, setHyperlinkOpen] = useState(false);
  const [namedRangesOpen, setNamedRangesOpen] = useState(false);
  const [goToOpen, setGoToOpen] = useState(false);
  const [findMode, setFindMode] = useState<"find" | "replace">();
  const [formulaBarFocused, setFormulaBarFocused] = useState(false);
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot);
  const {view, model: viewModel, showFormulaBar, setShowFormulaBar} = useWorkbookGridView(onError, snapshot, workbookId);
  const delimitedText = useWorkbookDelimitedTextControls(session, displayLanguage);
  const objectDuplication = getWorkbookObjectDuplicationReadModel(snapshot);
  const [chartEditorObjectId, setChartEditorObjectId] = useState<string | null>(null);
  const [slicerEditorObjectId, setSlicerEditorObjectId] = useState<string | null>(null);
  const selectedSlicerId = getWorkbookSelectedSlicerId(snapshot);
  const [pivotEditorId, setPivotEditorId] = useState<string | null>(null);
  const [inspectorCollapsed, setInspectorCollapsed] = useState(false);
  useEffect(() => setInspectorCollapsed(false), [conditionalFormatOpen, slicerEditorObjectId, pivotEditorId, chartEditorObjectId]);
  const inspectorKind = conditionalFormatOpen ? "conditionalFormat" : slicerEditorObjectId ? "slicer" : pivotEditorId ? "pivotTable" : chartEditorObjectId ? "chart" : null;
  const selectedPivotId = getWorkbookActivePivotReport(snapshot)?.id ?? null;
  const selectedChartId = getWorkbookChartPanelReadModel(snapshot)?.objectId ?? null;
  useEffect(() => {if (selectedChartId) {setSlicerEditorObjectId(null); setChartEditorObjectId(selectedChartId); setPivotEditorId(null); setConditionalFormatOpen(false);}}, [selectedChartId]);
  useEffect(() => {if (selectedPivotId && !selectedChartId && !selectedSlicerId) {setSlicerEditorObjectId(null); setPivotEditorId(selectedPivotId); setChartEditorObjectId(null); setConditionalFormatOpen(false);}}, [selectedPivotId, selectedChartId, selectedSlicerId]);
  useEffect(() => {if (selectedSlicerId) {setSlicerEditorObjectId(selectedSlicerId); setPivotEditorId(null); setChartEditorObjectId(null); setConditionalFormatOpen(false);}}, [selectedSlicerId]);
  const painter = getWorkbookFormatPainterReadModel(snapshot);
  const model = getWorkbookToolbarFillReadModel(snapshot), {t} = getUiStrings(displayLanguage);
  const root = useRef<HTMLDivElement>(null), gridHost = useRef<HTMLDivElement>(null);
  const newButton = useRef<HTMLButtonElement>(null), openButton = useRef<HTMLButtonElement>(null);
  const finderButton = useRef<HTMLButtonElement>(null), downloadButton = useRef<HTMLButtonElement>(null), chartButton = useRef<HTMLButtonElement>(null);
  const workspaceSession = useRef(session); workspaceSession.current = session;
  const saveButton = useRef<HTMLButtonElement>(null), printButton = useRef<HTMLButtonElement>(null);
  useEffect(() => {
    const handle = (event: KeyboardEvent) => {
      if (event.defaultPrevented || event.isComposing || snapshot.editing) return;
      const primary = event.ctrlKey || event.metaKey;
      const finderShortcut = event.altKey && !primary && !event.shiftKey && event.key === "/"
        || primary && event.shiftKey && !event.altKey && event.key.toLowerCase() === "p";
      const formulaShortcut = event.altKey && !primary && !event.shiftKey && (event.key === "=" || event.code === "Equal");
      if (!finderShortcut && !formulaShortcut && (event.altKey || !primary)) return;
      if (root.current?.querySelector('[role="dialog"], [data-testid="print-preview"]')) return;
      const target = event.target;
      if (target instanceof Element && target.closest('input, textarea, select, [contenteditable="true"], [role="dialog"]')) return;
      if (target instanceof Node && target !== document && target !== document.body && target !== document.documentElement && !root.current?.contains(target)) return;
      if (formulaShortcut) {if (workspaceSession.current.startFormulaSuggestion("sum")) event.preventDefault(); return;}
      if (finderShortcut) {event.preventDefault(); finderButton.current?.click(); return;}
      const key = event.key.toLowerCase();
      const button = event.shiftKey ? key === "s" ? saveButton.current : null
        : key === "n" ? newButton.current : key === "o" ? openButton.current : key === "p" ? printButton.current : null;
      if (button && !button.disabled) {event.preventDefault(); button.click();}
    };
    document.addEventListener("keydown", handle);
    return () => document.removeEventListener("keydown", handle);
  }, [snapshot.editing]);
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
  const [seriesOpen, setSeriesOpen] = useState(false);
  const focusGrid = useCallback(() => root.current?.querySelector<HTMLElement>('[data-testid="workbook-grid"]')?.focus(), []);
  const collapseInspector = () => {setInspectorCollapsed(true); focusGrid();};
  const focusSheet = useCallback(() => {
    if (session.snapshot().editing) root.current?.querySelector<HTMLTextAreaElement>('textarea[aria-label="Cell editor"]')?.focus({preventScroll: true});
    else focusGrid();
  }, [session, focusGrid]);
  const closeSeries = useCallback(() => {setSeriesOpen(false); focusGrid();}, [focusGrid]);
  const outcome = useCallback((result: WorkbookInteractionResult) => {
    setMessage(result?.status === "rejected" && result.code !== "dataValidation" && result.code !== "canceled" ? result.message : undefined);
  }, []);
  const run = (operation: () => Promise<WorkbookInteractionResult>) => {
    try {void operation().then(outcome).catch(onError);} catch (error) {onError(error);}
    focusGrid();
  };
  const clipboard = (mode: "copy" | "cut" | "paste") => {
    const captured = session.snapshot();
    void runWorkbookContextClipboard(mode, controller, () => {
      const current = session.snapshot();
      return root.current !== null && workspaceSession.current === session
        && current.activeSheetId === captured.activeSheetId && current.selection === captured.selection
        && current.workbook.revision === captured.workbook.revision && current.editing === captured.editing;
    }, focusGrid).then(result => {if (result) outcome(result);}).catch(onError);
  };
  const hostCommands: WorkbookFinderHostCommand[] = [];
  {
    const add = (id: string, category: "file" | "edit" | "format" | "insert" | "data" | "view" | "tools", label: UiMessageKey,
      enabled: boolean, handler: () => void | Promise<void>, shortcut?: string) => {
      const checked = id === "view-formula-bar" ? showFormulaBar : id === "view-formulas" ? viewModel.showFormulas
        : id === "view-headings" ? viewModel.showHeadings : id === "conditional-formatting" ? conditionalFormatOpen
        : id === "split-horizontally" ? viewModel.splitPreference.horizontalRatio !== null
        : id === "split-vertically" ? viewModel.splitPreference.verticalRatio !== null
        : id === "view-normal" ? viewModel.worksheetViewMode === "normal"
        : id === "view-page-layout" ? viewModel.worksheetViewMode === "page-layout"
        : id === "view-page-break-preview" ? viewModel.worksheetViewMode === "page-break-preview" : undefined;
      const radioGroup = ["view-normal", "view-page-layout", "view-page-break-preview"].includes(id) ? "worksheet-view-mode" : undefined;
      hostCommands.push({id, checked, radioGroup, categoryLabel: t(category === "tools" ? "commandFinder.category.tools" : `menu.${category}`), label: t(label), enabled, run: handler,
        keywords: getWorkbookCommandFinderKeywords(id), ...(shortcut ? {shortcut} : {})});
    };
    const editable = !snapshot.editing;
    add("command-finder", "tools", "commandFinder.open", true, () => {
      // Reopen after the selection closes the finder so its query and focus reset.
      requestAnimationFrame(() => {if (root.current && workspaceSession.current === session) setFinderOpen(true);});
    }, "Alt+/");
    if (onNewWorkbook) add("file-new-workbook", "file", "file.newWorkbook", editable, () => newButton.current?.click(), "Ctrl+N");
    if (library) add("file-workbooks", "file", "library.title", editable, () => setLibraryOpen(true));
    if (onOpenFile) add("file-open-workbook", "file", "file.openWorkbook", editable, () => openButton.current?.click(), "Ctrl+O");
    if (onSaveCopy) add("file-save-copy", "file", "file.saveCopy", editable, () => saveButton.current?.click(), "Ctrl+Shift+S");
    if (onDownloadXlsx) add("file-download-xlsx", "file", "file.downloadXlsx", editable, () => downloadButton.current?.click());
    for (const command of delimitedText.commands) add(command.id, "file", command.id === "file-import-delimited" ? "toolbar.importDelimitedText"
      : command.id === "file-export-csv" ? "toolbar.exportCsv" : "toolbar.exportTsv", command.enabled, command.run);
    add("print", "file", "print.command", editable, () => setPrintOpen(true), "Ctrl+P");
    if (onDisplayLanguageChange) add("settings", "file", "toolbar.settings", true, () => setSettingsOpen(true));
    add("find", "edit", "find.title", editable, () => setFindMode("find"), "Ctrl+F");
    add("replace", "edit", "find.replaceTitle", editable, () => setFindMode("replace"), "Ctrl+H");
    add("go-to", "edit", "goTo.title", editable, () => setGoToOpen(true), "Ctrl+G");
    add("fill-series", "edit", "fill.series", model.series.enabled, () => setSeriesOpen(true));
    for (const mode of ["insert", "delete"] as const) add(`${mode}-cells`, mode === "insert" ? "insert" : "edit",
      mode === "insert" ? "cellShift.insertCells" : "cellShift.deleteCells", getWorkbookCellShiftDialogReadModel(snapshot, mode).enabled, () => setCellShiftMode(mode));
    add("paste-special", "edit", "pasteSpecial.title", getWorkbookPasteSpecialReadModel(snapshot).enabled, () => setPasteSpecialOpen(true));
    add("create-table", "insert", "createTable.title", getWorkbookCreateTableReadModel(snapshot).enabled, () => setCreateTableOpen(true), "Ctrl+T");
    const protection = getWorkbookProtectionReadModel(snapshot);
    add(protection.protected?"unprotect-sheet":"protect-sheet","tools",protection.protected?"protection.unprotect":"protection.protect",protection.canOpen,()=>setProtectionMode("sheet"));
    add("cell-locking","format","protection.cells",protection.canOpen,()=>setProtectionMode("cells"));
    const note = getWorkbookNoteReadModel(snapshot);
    for (const item of note.options) if (item.effect) hostCommands.push({id:item.id,categoryLabel:t("menu.insert"),
      label:t(item.id as UiMessageKey)+(note.reason === "threaded" ? ` — ${t("note.threaded")}` : ""),enabled:item.enabled,run:()=>setNoteMode(item.effect!.mode)});
    add("insert-hyperlink", "insert", "hyperlink.insert", getWorkbookHyperlinkReadModel(snapshot).enabled, () => setHyperlinkOpen(true), "Ctrl+K");
    add("insert-chart", "insert", "toolbar.insertChart", createWorkbookChartInsertionViewModel(snapshot).enabled, () => chartButton.current?.click());
    add("insert-pivot-table", "insert", "toolbar.insertPivotTable", canInsertWorkbookPivot(snapshot), () => setPivotCreationOpen(true));
    add("conditional-formatting", "format", "toolbar.conditionalFormatting", editable, () => setConditionalFormatOpen(value => !value));
    add("remove-duplicates", "data", "toolbar.removeDuplicates", editable, () => setRemoveDuplicatesOpen(true));
    add("text-to-columns", "data", "textToColumns.title", getWorkbookTextToColumnsAvailability(snapshot), () => setTextToColumnsOpen(true));
    add("named-range-manager", "data", "namedRanges.title", editable, () => setNamedRangesOpen(true));
    add("data-validation", "data", "dataValidation.title", getWorkbookDataValidationReadModel(snapshot).enabled, () => setValidationOpen(true));
    add("zoom-in", "view", "status.zoomIn", viewModel.canZoomIn, () => {view.stepZoom(1);});
    add("zoom-out", "view", "status.zoomOut", viewModel.canZoomOut, () => {view.stepZoom(-1);});
    add("zoom-reset", "view", "status.resetZoom", viewModel.canResetZoom, () => {view.setZoom(100);});
    for (const mode of ["normal", "page-layout", "page-break-preview"] as const) add(`view-${mode}`, "view",
      mode === "normal" ? "view.normal" : mode === "page-layout" ? "view.pageLayout" : "view.pageBreakPreview", true, () => {view.setWorksheetViewMode(mode);});
    add("view-formula-bar", "view", "view.formulaBar", editable, () => setShowFormulaBar(!showFormulaBar));
    add("view-formulas", "view", "view.formulas", editable, () => {view.setShowFormulas(!view.snapshot().showFormulas);});
    add("view-headings", "view", "view.headings", editable, () => {view.setShowHeadings(!view.snapshot().showHeadings);});
    for (const axis of ["horizontal", "vertical"] as const) add(axis === "horizontal" ? "split-horizontally" : "split-vertically", "view",
      axis === "horizontal" ? "view.splitHorizontally" : "view.splitVertically", getWorkbookToolbarSheetViewReadModel(snapshot).split.enabled,
      async () => {if (await toggleWorkbookSplit(session, view, axis, () => root.current !== null && workspaceSession.current === session, outcome)) focusSheet();});
    add("remove-split-panes", "view", "view.removeSplit", viewModel.splitPreference.horizontalRatio !== null || viewModel.splitPreference.verticalRatio !== null,
      () => {view.removeSplit(session.snapshot().activeSheetId);});
  }
  return <UiLanguageProvider displayLanguage={displayLanguage}><div ref={root} className="msheet-app-shell flex h-full min-h-0 flex-col overflow-hidden bg-white" data-testid="workbook-workspace" data-workbook-id={workbookId}
    onKeyDownCapture={event => {
      if (protectionMode || noteMode || printOpen || hyperlinkOpen || validationOpen || settingsOpen || colorThemeSession === session || event.defaultPrevented || event.altKey || event.shiftKey || event.nativeEvent.isComposing) return;
      const target = event.target;
      if (target instanceof Element && target.closest('input, textarea, select, [contenteditable="true"], [role="dialog"]')) return;
      const key = event.key.toLowerCase(), modifier = event.ctrlKey || event.metaKey;
      if (modifier && (key === "f" || key === "h")) {
        event.preventDefault(); event.stopPropagation(); setGoToOpen(false); setSeriesOpen(false);
        setFindMode(key === "f" ? "find" : "replace");
      } else if ((modifier && key === "g") || (!modifier && key === "f5")) {
        event.preventDefault(); event.stopPropagation(); setFindMode(undefined); setSeriesOpen(false); setGoToOpen(true);
      } else if (modifier && key === "k" && getWorkbookHyperlinkReadModel(session.snapshot()).enabled) {
        event.preventDefault(); event.stopPropagation(); setHyperlinkOpen(true);
      } else if (modifier && key === "t" && getWorkbookCreateTableReadModel(session.snapshot()).enabled) {
        event.preventDefault(); event.stopPropagation(); setCreateTableOpen(true);
      }
    }}>
    <WorkbookIdentityHeader session={session} workbookName={workbookName} displayLanguage={displayLanguage} onError={onError} />
    <WorkbookCommandFinder onEditColorTheme={() => setColorThemeSession(session)} showMenuBar session={session} controller={controller} open={finderOpen} onClose={() => setFinderOpen(false)}
      hostCommands={hostCommands} displayLanguage={displayLanguage} onOutcome={outcome} onError={onError} returnFocusToSheet={focusSheet} />
    <WorkbookFormattingToolbar session={session} displayLanguage={displayLanguage} onOutcome={outcome} onError={onError} returnFocusToGrid={focusGrid}
      onOpenConditionalFormat={() => {setConditionalFormatOpen(true); focusGrid();}}
      trailing={<ToolButton testId="workbook-command-finder-open" buttonRef={finderButton} title={t("commandFinder.open")} onClick={() => setFinderOpen(true)}><SearchIcon /></ToolButton>}
      quickTools={<>
        <ToolButton testId="workbook-remove-duplicates" title={t("toolbar.removeDuplicates.title")} disabled={!!snapshot.editing} onClick={() => setRemoveDuplicatesOpen(true)}><DeleteIcon /></ToolButton>
        <ToolButton testId="workbook-text-to-columns" title={t("textToColumns.title")} disabled={!getWorkbookTextToColumnsAvailability(snapshot)} onClick={() => setTextToColumnsOpen(true)}><TextToColumnsIcon /></ToolButton>
        <ToolButton title={t("toolbar.createTable")} disabled={!getWorkbookCreateTableReadModel(snapshot).enabled} onClick={() => setCreateTableOpen(true)}><TableCreateIcon /></ToolButton>
        <Separator />
        <ToolButton title={t("toolbar.insertChart")} disabled={!createWorkbookChartInsertionViewModel(snapshot).enabled} onClick={() => chartButton.current?.click()}><ChartIcon /></ToolButton>
        <ToolButton title={t("pivotTable.title")} disabled={!canInsertWorkbookPivot(snapshot)} onClick={() => setPivotCreationOpen(true)}><PivotTableIcon /></ToolButton>
        <ToolButton title={t("find.tabFind")} onClick={() => {setGoToOpen(false); setFindMode("find");}}><SearchIcon /></ToolButton>
        {onDisplayLanguageChange ? <ToolButton title={t("settings.title")} onClick={() => setSettingsOpen(true)}><GearIcon /></ToolButton> : null}
      </>}
      leading={<>
        <ToolButton title={t("toolbar.undo")} disabled={snapshot.history.undoDepth === 0} onClick={() => run(() => controller.dispatch({kind: "undo"}))}><UndoIcon /></ToolButton>
        <ToolButton title={t("toolbar.redo")} disabled={snapshot.history.redoDepth === 0} onClick={() => run(() => controller.dispatch({kind: "redo"}))}><RedoIcon /></ToolButton>
        <Separator />
        <ToolbarAdaptiveGroup priority="compact">
          <ToolButton title={t("toolbar.copy")} disabled={!!snapshot.editing} onClick={() => clipboard("copy")}><CopyIcon /></ToolButton>
          <ToolButton title={t("toolbar.cut")} disabled={!!snapshot.editing} onClick={() => clipboard("cut")}><CutIcon /></ToolButton>
          <ToolButton testId="workbook-format-painter" title={t("toolbar.formatPainter")} active={painter.active} disabled={!painter.enabled} onClick={() => {
            try {outcome(controller.startFormatPainting()); focusGrid();} catch (error) {onError(error);}
          }}><FormatPainterIcon /></ToolButton>
          <ToolButton title={t("toolbar.paste")} disabled={!!snapshot.editing} onClick={() => clipboard("paste")}><PasteIcon /></ToolButton>
        </ToolbarAdaptiveGroup>
        {snapshot.pendingCommandCount > 0 ? <ToolButton testId="workbook-cancel-calculation" title={t("workbook.cancelCalculation")} onClick={() => session.cancelPendingCommands()}>×</ToolButton> : null}
        <Separator />
      </>}>
      {library ? <button type="button" data-testid="workbook-library-button" disabled={!!snapshot.editing || snapshot.pendingCommandCount > 0}
        className="rounded px-3 py-1 text-sm hover:bg-gray-100 disabled:opacity-40" onClick={() => setLibraryOpen(true)}>{t("library.title")}</button> : null}
      {onNewWorkbook ? <button ref={newButton} type="button" data-testid="workbook-new" disabled={!!snapshot.editing || snapshot.pendingCommandCount > 0}
        className="rounded px-3 py-1 text-sm hover:bg-gray-100 disabled:opacity-40" onClick={async () => {
          try {await onNewWorkbook();} catch (error) {onError(error); setMessage(t("file.newWorkbookFailed"));}
        }}>{t("file.newWorkbook")}</button> : null}
      {onOpenFile ? <WorkbookOpenButton buttonRef={openButton} disabled={!!snapshot.editing} openFile={onOpenFile} messageHost={messageHost} displayLanguage={displayLanguage} returnFocusToGrid={focusGrid} /> : null}
      {onSaveCopy ? <WorkbookSaveCopyButton buttonRef={saveButton} disabled={!!snapshot.editing} saveCopy={onSaveCopy} displayLanguage={displayLanguage} /> : null}
      {onDownloadXlsx ? <WorkbookSaveCopyButton buttonRef={downloadButton} disabled={!!snapshot.editing} saveCopy={onDownloadXlsx} displayLanguage={displayLanguage} label={t("file.downloadXlsx")} /> : null}
      <WorkbookDelimitedTextControlsView controls={delimitedText} displayLanguage={displayLanguage} />
      <button type="button" data-testid="workbook-sheet-protection" disabled={!getWorkbookProtectionReadModel(snapshot).canOpen} className="rounded px-3 py-1 text-sm hover:bg-gray-100 disabled:opacity-40" onClick={()=>setProtectionMode("sheet")}>{t(getWorkbookProtectionReadModel(snapshot).protected?"protection.unprotect":"protection.protect")}</button>
      <button type="button" data-testid="workbook-cell-locking" disabled={!getWorkbookProtectionReadModel(snapshot).canOpen} className="rounded px-3 py-1 text-sm hover:bg-gray-100 disabled:opacity-40" onClick={()=>setProtectionMode("cells")}>{t("protection.cells")}</button>
      <WorkbookViewControls session={session} onOutcome={outcome} onError={onError} view={view} showFormulaBar={showFormulaBar} setShowFormulaBar={setShowFormulaBar}
        editing={!!snapshot.editing} displayLanguage={displayLanguage} returnFocusToSheet={focusSheet} />
      <button type="button" className="rounded px-3 py-1 text-sm hover:bg-gray-100" onClick={() => {setGoToOpen(false); setFindMode("replace");}}>{t("find.tabReplace")}</button>
      <button type="button" className="rounded px-3 py-1 text-sm hover:bg-gray-100" onClick={() => {setFindMode(undefined); setGoToOpen(true);}}>{t("goTo.dialogLabel")}</button>
      <button type="button" data-testid="workbook-named-ranges" disabled={!!snapshot.editing}
        className="rounded px-3 py-1 text-sm hover:bg-gray-100 disabled:opacity-40" onClick={() => setNamedRangesOpen(true)}>{t("namedRanges.title")}</button>
      <button ref={printButton} type="button" data-testid="workbook-print-preview" disabled={!!snapshot.editing} className="rounded px-3 py-1 text-sm hover:bg-gray-100 disabled:opacity-40" onClick={() => setPrintOpen(true)}>{t("print.title")}</button>
      <button type="button" data-testid="workbook-hyperlink-edit" disabled={!getWorkbookHyperlinkReadModel(snapshot).enabled}
        className="rounded px-3 py-1 text-sm hover:bg-gray-100 disabled:opacity-40" onClick={() => setHyperlinkOpen(true)}>{t("hyperlink.createTitle")}</button>
      <button type="button" data-testid="workbook-hyperlink-follow" disabled={!getWorkbookHyperlinkDestination(snapshot).ok}
        className="rounded px-3 py-1 text-sm hover:bg-gray-100 disabled:opacity-40" onClick={() => {
          const destination = getWorkbookHyperlinkDestination(session.snapshot());
          if (!destination.ok) return;
          if (destination.kind === "external") openSafeHyperlinkUrl(destination.url);
          else {session.select(destination.sheetId, destination.selection); focusGrid();}
        }}>{t("hyperlink.open")}</button>

      <button type="button" disabled={!getWorkbookDataValidationReadModel(snapshot).enabled} className="rounded px-3 py-1 text-sm hover:bg-gray-100 disabled:opacity-40"
        onClick={() => {setGoToOpen(false); setFindMode(undefined); setSeriesOpen(false); setSettingsOpen(false); setValidationOpen(true);}}>{t("dataValidation.title")}</button>
      <button type="button" disabled={!selectedPivotId} className="rounded px-3 py-1 text-sm hover:bg-gray-100 disabled:opacity-40"
        onClick={() => {setPivotEditorId(selectedPivotId); setChartEditorObjectId(null); setConditionalFormatOpen(false);}}>{t("pivotTable.fieldListTitle")}</button>

      <div hidden><WorkbookInsertChartButton buttonRef={chartButton} session={session} snapshot={snapshot} displayLanguage={displayLanguage} onOutcome={outcome} onError={onError} /></div>
      {objectDuplication ? <button type="button" data-testid="workbook-duplicate-object" disabled={!objectDuplication.command}
        className="rounded px-3 py-1 text-sm hover:bg-gray-100 disabled:opacity-40"
        onClick={() => {const command = objectDuplication.command; if (command) run(() => session.execute(command));}}>{t("object.duplicate")}</button> : null}
      {model.directions.map(option => <button key={option.direction} type="button" disabled={!option.enabled}
        className="rounded px-3 py-1 text-sm hover:bg-gray-100 disabled:opacity-40"
        onClick={() => run(() => session.execute(option.command))}>{t(directionLabels[option.direction])}</button>)}
      <button type="button" disabled={!model.series.enabled} className="rounded px-3 py-1 text-sm hover:bg-gray-100 disabled:opacity-40"
        onClick={() => setSeriesOpen(true)}>{t("fill.series")}</button>
    </WorkbookFormattingToolbar>
    {persistenceState && persistenceState !== "idle" ? <div role={persistenceState === "error" ? "alert" : "status"} className="px-3 py-1 text-sm">
      {t(persistenceState === "saving" ? "workbook.saving" : persistenceState === "saved" ? "workbook.savedLocally" : "feedback.saveFailed")}
      {persistenceState === "error" && onRetrySave ? <button type="button" className="ml-3 rounded px-3 py-1 underline hover:bg-gray-100"
        onClick={onRetrySave}>{t("workbook.retrySave")}</button> : null}
    </div> : null}
    <WorkbookValidationFeedback session={session} displayLanguage={displayLanguage} />
    {onOpenFile || unopenableNotice ? <div ref={setMessageHost} className="shrink-0">
    {unopenableNotice ? <WorkbookMessageBanner testId="unopenable-workbook-notice" name={unopenableNotice.name}
      message={name => t(unopenableNotice.name ? "recovery.unopenable" : "recovery.unopenableUntitled", {name, reason: unopenableNotice.reason, path: `${t("menu.file")} > ${t("library.title")}`})}
      displayLanguage={displayLanguage} onDismiss={() => {unopenableNotice.onDismiss(); focusGrid();}}
      actions={unopenableNotice.onDownload ? <button type="button" className="rounded border border-amber-300 px-2 py-0.5 hover:bg-amber-100 focus-visible:ring-2 focus-visible:ring-amber-700"
        onClick={unopenableNotice.onDownload}>{t("recovery.download")}</button> : undefined} /> : null}
    </div> : null}
    <WorkbookFileWarnings notice={fileNotice} displayLanguage={displayLanguage} />
    {showFormulaBar ? <WorkbookFormulaBar session={session} controller={controller} displayLanguage={displayLanguage} onOutcome={outcome} onError={onError}
      onFocusChange={setFormulaBarFocused} returnFocusToGrid={focusGrid} /> : null}
    {message ? <div role="alert" className="px-3 py-1 text-sm text-red-700">{message}</div> : null}
    <div className="flex min-h-0 flex-1">
    <div ref={gridHost} className="min-h-0 flex-1 overflow-hidden" data-testid="workbook-grid-host">
      <WorkbookGrid position={position} editorFocus={!showFormulaBar || !formulaBarFocused} session={session} controller={controller} viewport={gridViewport} options={viewModel.options} view={view} displayLanguage={displayLanguage} onOutcome={outcome} onError={onError} />
    </div>
    {inspectorKind ? <InspectorRailView kind={inspectorKind} collapsed={inspectorCollapsed} onCollapsedChange={setInspectorCollapsed} displayLanguage={displayLanguage}>
      <div className="relative h-full w-full" data-testid={conditionalFormatOpen ? "workbook-conditional-format-panel" : chartEditorObjectId ? "workbook-chart-editor-panel" : undefined}>
      {conditionalFormatOpen ? <WorkbookConditionalFormatPanel session={session} displayLanguage={displayLanguage}
        onClose={() => {setConditionalFormatOpen(false); focusGrid();}} onCollapse={collapseInspector} onError={onError} />
      : slicerEditorObjectId ? <WorkbookSlicerEditorPanel session={session} objectId={slicerEditorObjectId} displayLanguage={displayLanguage}
        onClose={() => {setSlicerEditorObjectId(null); focusGrid();}} onCollapse={collapseInspector} />
      : pivotEditorId ? <WorkbookPivotTablePanel session={session} pivotId={pivotEditorId} displayLanguage={displayLanguage}
        onClose={() => {setPivotEditorId(null); focusGrid();}} onCollapse={collapseInspector} />
      : chartEditorObjectId ? <WorkbookChartEditorPanel session={session} objectId={chartEditorObjectId} displayLanguage={displayLanguage}
        onClose={() => setChartEditorObjectId(null)} onCollapse={collapseInspector} returnFocusToGrid={focusGrid} /> : null}
      </div>
    </InspectorRailView> : null}
    </div>
    <WorkbookSheetTabs session={session} displayLanguage={displayLanguage} onOutcome={outcome} onError={onError} />
    <WorkbookStatusBar session={session} view={view} displayLanguage={displayLanguage} />

    {cellShiftMode ? <WorkbookCellShiftDialog key={cellShiftMode} session={session} mode={cellShiftMode} displayLanguage={displayLanguage}
      onClose={() => setCellShiftMode(undefined)} returnFocusToGrid={focusGrid} onOutcome={outcome} onError={onError} /> : null}
    {createTableOpen ? <WorkbookCreateTableDialog session={session} displayLanguage={displayLanguage} onError={onError} returnFocusToGrid={focusGrid} onClose={() => setCreateTableOpen(false)} /> : null}
    {pasteSpecialOpen ? <WorkbookPasteSpecialDialog session={session} displayLanguage={displayLanguage} onOutcome={outcome} onError={onError} returnFocusToGrid={focusGrid} onClose={() => setPasteSpecialOpen(false)} /> : null}
    {pivotCreationOpen ? <WorkbookCreatePivotDialog session={session} displayLanguage={displayLanguage} onClose={() => setPivotCreationOpen(false)} returnFocusToGrid={focusGrid} /> : null}
    {validationOpen ? <WorkbookDataValidationDialog session={session} displayLanguage={displayLanguage} onClose={() => setValidationOpen(false)} returnFocusToGrid={focusGrid} /> : null}
    {libraryOpen && library && onNewWorkbook ? <WorkbookLibraryDialog library={library} displayLanguage={displayLanguage} onClose={() => setLibraryOpen(false)} onNewWorkbook={onNewWorkbook} onImport={() => openButton.current?.click()} onRetrySave={onRetrySave} /> : null}
    {colorThemeSession === session ? <WorkbookColorThemeDialog session={session} onClose={() => setColorThemeSession(null)} returnFocusToGrid={focusSheet} displayLanguage={displayLanguage} /> : null}
    {settingsOpen && onDisplayLanguageChange ? <WorkbookSettingsDialog session={session} displayLanguage={displayLanguage} onDisplayLanguageChange={onDisplayLanguageChange} onClose={() => setSettingsOpen(false)} returnFocusToGrid={focusSheet} onError={onError} /> : null}
    {printOpen ? <WorkbookPrintPreview returnFocusToGrid={focusGrid} workbookName={snapshot.workbook.settings.workbookName ?? workbookName} session={session} displayLanguage={displayLanguage} onClose={() => setPrintOpen(false)} /> : null}
    {protectionMode ? <WorkbookProtectionDialog session={session} mode={protectionMode} displayLanguage={displayLanguage} onClose={()=>setProtectionMode(undefined)} returnFocusToGrid={focusGrid} /> : null}
    {noteMode ? <WorkbookNoteDialog session={session} mode={noteMode} displayLanguage={displayLanguage} onClose={()=>setNoteMode(undefined)} returnFocusToGrid={focusGrid} /> : null}
    {hyperlinkOpen ? <WorkbookHyperlinkDialog session={session} displayLanguage={displayLanguage} onClose={() => setHyperlinkOpen(false)} returnFocusToGrid={focusGrid} /> : null}
    {removeDuplicatesOpen ? <WorkbookRemoveDuplicatesDialog session={session} displayLanguage={displayLanguage} onClose={() => setRemoveDuplicatesOpen(false)} returnFocusToGrid={focusGrid} /> : null}
    {textToColumnsOpen ? <WorkbookTextToColumnsDialog session={session} displayLanguage={displayLanguage} onClose={() => setTextToColumnsOpen(false)} returnFocusToGrid={focusGrid} /> : null}
    {namedRangesOpen ? <WorkbookNamedRangeManagerDialog session={session} displayLanguage={displayLanguage} onClose={() => setNamedRangesOpen(false)} returnFocusToGrid={focusGrid} /> : null}
    {goToOpen ? <WorkbookGoToDialog session={session} displayLanguage={displayLanguage} onClose={() => setGoToOpen(false)} returnFocusToGrid={focusGrid} /> : null}
    {findMode ? <WorkbookFindDialog session={session} initialMode={findMode} displayLanguage={displayLanguage} onClose={() => setFindMode(undefined)} returnFocusToGrid={focusGrid} /> : null}
    {seriesOpen ? <WorkbookFillSeriesDialog session={session} displayLanguage={displayLanguage} onClose={closeSeries} onOutcome={outcome} onError={onError} /> : null}
  </div></UiLanguageProvider>;
}

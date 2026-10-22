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
import {toggleWorkbookSplit} from "./workbook-split-controls";
import {useWorkbookGridView} from "./use-workbook-grid-view";
import {WorkbookTextToColumnsDialog} from "./WorkbookTextToColumnsDialog";
import {useWorkbookDelimitedTextControls, WorkbookDelimitedTextControlsView} from "./WorkbookDelimitedTextControls";
import {WorkbookBorderStylePopover} from "./WorkbookBorderStyleControls";
import {WorkbookTextStylePopover} from "./WorkbookFontColorControls";
import {WorkbookTablePopover} from "./WorkbookTableControls";
import {WorkbookOutlinePopover} from "./WorkbookOutlineControls";
import {useWorkbookOpenFile, useWorkbookSaveCopy} from "./workbook-file-commands";
import {WorkbookRemoveDuplicatesDialog} from "./WorkbookRemoveDuplicatesDialog";
import {getWorkbookTextToColumnsAvailability, getWorkbookObjectDuplicationReadModel} from "./spreadsheet-ui-session";
import {WorkbookNamedRangeManagerDialog} from "./WorkbookNamedRangeManagerDialog";
import {WorkbookPrintPreview} from "./WorkbookPrintPreview";
import {WorkbookHyperlinkDialog} from "./WorkbookHyperlinkDialog";
import {getWorkbookHyperlinkReadModel, getWorkbookToolbarBordersReadModel, getWorkbookToolbarFormattingReadModel, getWorkbookToolbarTableReadModel, getWorkbookOutlineReadModel} from "./spreadsheet-ui-session";
import {WorkbookSlicerEditorPanel} from "./WorkbookSlicerEditorPanel";
import {getWorkbookSelectedSlicerId} from "./spreadsheet-ui-session";
import {WorkbookCreatePivotDialog} from "./WorkbookCreatePivotDialog";
import {WorkbookPivotTablePanel} from "./WorkbookPivotTablePanel";
import {useWorkbookChartInsertion} from "./WorkbookInsertChartButton";
import {WorkbookChartEditorPanel} from "./WorkbookChartEditorPanel";
import {WorkbookValidationFeedback} from "./WorkbookValidationFeedback";
import {WorkbookDataValidationDialog} from "./WorkbookDataValidationDialog";
import {WorkbookConditionalFormatPanel} from "./WorkbookConditionalFormatPanel";
import {WorkbookSettingsDialog} from "./WorkbookSettingsDialog";
import {WorkbookGoToDialog} from "./WorkbookGoToDialog";
import {WorkbookFileWarnings, type WorkbookFileNotice} from "./WorkbookFileWarnings";
import {useCallback, useEffect, useLayoutEffect, useMemo, useReducer, useRef, useState, useSyncExternalStore} from "react";
import {blocksWorkspaceShortcuts, initialSurfaceState, surfaceOpens, surfaceReducer, type SurfaceModal} from "./surface-state";
import type {WorkbookInteractionController, WorkbookInteractionResult} from "@msheet/interaction";
import {canInsertWorkbookPivot, getWorkbookActivePivotReport, getWorkbookChartPanelReadModel, getWorkbookDataValidationReadModel, getWorkbookToolbarFillReadModel, type WorkbookSession} from "./spreadsheet-ui-session";
import {WorkbookFormattingToolbar} from "./WorkbookFormattingToolbar";
import {WorkbookStatusBar} from "./WorkbookStatusBar";
import {WorkbookSheetTabs} from "./WorkbookSheetTabs";
import {WorkbookFormulaBar} from "./WorkbookFormulaBar";
import {WorkbookGrid} from "./WorkbookGrid";
import {WorkbookFindDialog} from "./WorkbookFindDialog";
import {WorkbookFillSeriesDialog} from "./WorkbookFillSeriesDialog";
import {UiLanguageProvider} from "./kit/ui-language";
import {BLOCKING_DIALOG_SELECTOR, DIALOG_SURFACE_SELECTOR} from "./kit/ModalDialog";
import {SurfaceModalHostProvider, type SurfaceModalHost} from "./surface-modal-host";
import {getUiStrings, type UiMessageKey} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";

import type {WorkbookPersistenceState} from "../browser-persistence/workbook-session-persistence";
import type {WorkbookPositionBinding} from "../browser-persistence/workbook-position";

/** A popover opened by a menu command, anchored below the toolbar (it has no toolbar trigger). */
type CommandPopover = {kind: "borderStyle"} | {kind: "textStyle"} | {kind: "table"; tableId: string} | {kind: "outline"; axis: "row" | "column"};
const noFileOperation = async () => {};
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
  const [surface, dispatchSurface] = useReducer(surfaceReducer, initialSurfaceState);
  // A session change clears every surface before anything renders against the new session.
  const [surfaceSession, setSurfaceSession] = useState(session);
  const [commandPopover, setCommandPopover] = useState<CommandPopover | null>(null);
  if (surfaceSession !== session) {setSurfaceSession(session); dispatchSurface({type: "reset"}); setCommandPopover(null);}
  const openModal = (modal: SurfaceModal) => dispatchSurface({type: "openModal", modal});
  const closeModal = (id: SurfaceModal["id"]) => dispatchSurface({type: "closeModal", id});
  const {modal, panel, card} = surface;
  // Every modal lives in this slot. Sheet-tab dialogs, merge confirmations and the CSV/TSV import are rendered by the component that opened them;
  // Paste special and Create Table opened from the toolbar or the grid are rendered below like the rest.
  const modalHost = useMemo<SurfaceModalHost>(() => ({modal, standalone: false, open: modal => dispatchSurface({type: "openModal", modal}),
    close: id => dispatchSurface({type: "closeModal", id})}), [modal]);
  const [formulaBarFocused, setFormulaBarFocused] = useState(false);
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot);
  const {view, model: viewModel, showFormulaBar, setShowFormulaBar} = useWorkbookGridView(onError, snapshot, workbookId);
  const delimitedText = useWorkbookDelimitedTextControls(session, displayLanguage, modalHost);
  const objectDuplication = getWorkbookObjectDuplicationReadModel(snapshot);
  const selectedSlicerId = getWorkbookSelectedSlicerId(snapshot);
  const selectedPivotId = getWorkbookActivePivotReport(snapshot)?.id ?? null;
  const selectedChartId = getWorkbookChartPanelReadModel(snapshot)?.objectId ?? null;
  useEffect(() => {dispatchSurface({type: "selectionChanged", selection: {chartId: selectedChartId, pivotId: selectedPivotId, slicerId: selectedSlicerId}});},
    [session, selectedChartId, selectedPivotId, selectedSlicerId]);
  const painter = getWorkbookFormatPainterReadModel(snapshot);
  const model = getWorkbookToolbarFillReadModel(snapshot), {t} = getUiStrings(displayLanguage);
  const root = useRef<HTMLDivElement>(null), gridHost = useRef<HTMLDivElement>(null), commandPopoverAnchor = useRef<HTMLElement | null>(null);
  const finderButton = useRef<HTMLButtonElement>(null);
  const workspaceSession = useRef(session); workspaceSession.current = session;
  // File shortcuts run the same host commands as the File menu; the document listener reads the latest ones.
  const fileShortcuts = useRef<Partial<Record<"n" | "o" | "p" | "shift+s", {enabled: boolean; run(): void}>>>({});
  useEffect(() => {
    const handle = (event: KeyboardEvent) => {
      if (event.defaultPrevented || event.isComposing || snapshot.editing) return;
      const primary = event.ctrlKey || event.metaKey;
      const finderShortcut = event.altKey && !primary && !event.shiftKey && event.key === "/"
        || primary && event.shiftKey && !event.altKey && event.key.toLowerCase() === "p";
      const formulaShortcut = event.altKey && !primary && !event.shiftKey && (event.key === "=" || event.code === "Equal");
      if (!finderShortcut && !formulaShortcut && (event.altKey || !primary)) return;
      if (root.current?.querySelector(`${BLOCKING_DIALOG_SELECTOR}, [data-testid="print-preview"]`)) return;
      const target = event.target;
      if (target instanceof Element && target.closest(`input, textarea, select, [contenteditable="true"], ${DIALOG_SURFACE_SELECTOR}`)) return;
      if (target instanceof Node && target !== document && target !== document.body && target !== document.documentElement && !root.current?.contains(target)) return;
      if (formulaShortcut) {if (workspaceSession.current.startFormulaSuggestion("sum")) event.preventDefault(); return;}
      if (finderShortcut) {event.preventDefault(); finderButton.current?.click(); return;}
      const key = event.key.toLowerCase();
      const command = event.shiftKey ? key === "s" ? fileShortcuts.current["shift+s"] : undefined
        : key === "n" || key === "o" || key === "p" ? fileShortcuts.current[key] : undefined;
      // Synchronous inside the key press: opening the file picker needs this user gesture.
      if (command?.enabled) {event.preventDefault(); command.run();}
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
  const focusGrid = useCallback(() => root.current?.querySelector<HTMLElement>('[data-testid="workbook-grid"]')?.focus(), []);
  const collapseInspector = () => {dispatchSurface({type: "setPanelCollapsed", collapsed: true}); focusGrid();};
  const focusSheet = useCallback(() => {
    if (session.snapshot().editing) root.current?.querySelector<HTMLTextAreaElement>('textarea[aria-label="Cell editor"]')?.focus({preventScroll: true});
    else focusGrid();
  }, [session, focusGrid]);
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
  const editing = !!snapshot.editing;
  const openFile = useWorkbookOpenFile({openFile: onOpenFile ?? noFileOperation, disabled: editing, displayLanguage, returnFocusToGrid: focusGrid, messageHost});
  const saveCopy = useWorkbookSaveCopy({saveCopy: onSaveCopy ?? noFileOperation, disabled: editing, displayLanguage});
  const downloadXlsx = useWorkbookSaveCopy({saveCopy: onDownloadXlsx ?? noFileOperation, disabled: editing, displayLanguage});
  const chart = useWorkbookChartInsertion({session, snapshot, onOutcome: outcome, onError});
  const newWorkbook = {enabled: !editing && snapshot.pendingCommandCount === 0, run: () => {
    if (onNewWorkbook) void (async () => {try {await onNewWorkbook();} catch (error) {onError(error); setMessage(t("file.newWorkbookFailed"));}})();
  }};
  const openPrint = () => dispatchSurface({type: "openFullscreen", fullscreen: {kind: "print"}});
  fileShortcuts.current = {n: onNewWorkbook ? newWorkbook : undefined, o: onOpenFile ? openFile : undefined,
    p: {enabled: !editing, run: openPrint}, "shift+s": onSaveCopy ? saveCopy : undefined};
  const activeTable = getWorkbookToolbarTableReadModel(snapshot).activeTable, outlineAxes = getWorkbookOutlineReadModel(snapshot).axes;
  // A table options popover belongs to the table it opened for; selecting elsewhere closes it.
  if (commandPopover?.kind === "table" && commandPopover.tableId !== activeTable?.id) setCommandPopover(null);
  // An outline popover exists only while its axis has groups (ungrouping the last one closes it).
  const outlinedAxes = outlineAxes.filter(axis => axis.groups.length > 0).map(axis => axis.axis);
  if (commandPopover?.kind === "outline" && !outlinedAxes.includes(commandPopover.axis)) setCommandPopover(null);
  const closeCommandPopover = useCallback(() => setCommandPopover(null), []);
  // A command popover is anchored to its toolbar control while that is visible, else to the menu bar menu holding it.
  const openCommandPopover = (next: CommandPopover, category: "format" | "data", owner?: string) => {
    const control = owner ? root.current?.querySelector<HTMLElement>(`[data-testid="${owner}"]`) : null;
    const visible = !!control && control.getClientRects().length > 0 && !control.closest("[hidden]");
    commandPopoverAnchor.current = visible ? control : root.current?.querySelector<HTMLElement>(`[aria-controls="app-menu-${category}"]`) ?? null;
    setCommandPopover(next);
  };
  const tableOptions = getWorkbookToolbarTableReadModel(snapshot), formatting = getWorkbookToolbarFormattingReadModel(snapshot);
  const hostCommands: WorkbookFinderHostCommand[] = [];
  const checkedHostCommands: Partial<Record<string, boolean>> = {
    "view-formula-bar": showFormulaBar, "view-formulas": viewModel.showFormulas, "view-headings": viewModel.showHeadings,
    "conditional-formatting": panel?.kind === "conditionalFormat",
    "split-horizontally": viewModel.splitPreference.horizontalRatio !== null, "split-vertically": viewModel.splitPreference.verticalRatio !== null,
    "view-normal": viewModel.worksheetViewMode === "normal", "view-page-layout": viewModel.worksheetViewMode === "page-layout",
    "view-page-break-preview": viewModel.worksheetViewMode === "page-break-preview",
  };
  {
    const add = (id: string, category: "file" | "edit" | "format" | "insert" | "data" | "view" | "tools", label: UiMessageKey,
      enabled: boolean, handler: () => void | Promise<void>, shortcut?: string) => {
      const checked = checkedHostCommands[id];
      const radioGroup = ["view-normal", "view-page-layout", "view-page-break-preview"].includes(id) ? "worksheet-view-mode" : undefined;
      hostCommands.push({id, checked, radioGroup, categoryLabel: t(category === "tools" ? "commandFinder.category.tools" : `menu.${category}`), label: t(label), enabled, run: handler,
        keywords: getWorkbookCommandFinderKeywords(id), ...(shortcut ? {shortcut} : {})});
    };
    const editable = !snapshot.editing;
    add("command-finder", "tools", "commandFinder.open", true, () => {
      // Reopen after the selection closes the finder so its query and focus reset.
      requestAnimationFrame(() => {if (root.current && workspaceSession.current === session) dispatchSurface({type: "openFinder"});});
    }, "Alt+/");
    if (onNewWorkbook) add("file-new-workbook", "file", "file.newWorkbook", newWorkbook.enabled, newWorkbook.run, "Ctrl+N");
    if (library) add("file-workbooks", "file", "library.title", editable, () => openModal({id: "library"}));
    if (onOpenFile) add("file-open-workbook", "file", "file.openWorkbook", openFile.enabled, openFile.run, "Ctrl+O");
    if (onSaveCopy) add("file-save-copy", "file", "file.saveCopy", saveCopy.enabled, saveCopy.run, "Ctrl+Shift+S");
    if (onDownloadXlsx) add("file-download-xlsx", "file", "file.downloadXlsx", downloadXlsx.enabled, downloadXlsx.run);
    for (const command of delimitedText.commands) add(command.id, "file", command.id === "file-import-delimited" ? "toolbar.importDelimitedText"
      : command.id === "file-export-csv" ? "toolbar.exportCsv" : "toolbar.exportTsv", command.enabled, command.run);
    add("print", "file", "print.command", editable, openPrint, "Ctrl+P");
    if (onDisplayLanguageChange) add("settings", "file", "toolbar.settings", true, () => openModal({id: "settings"}));
    // Menu and finder entries open these surfaces as the former toolbar buttons did (Find/Replace close Go To, and Go To
    // closes the Find card).
    add("find", "edit", "find.title", editable, () => dispatchSurface(surfaceOpens.findButton("find")), "Ctrl+F");
    add("replace", "edit", "find.replaceTitle", editable, () => dispatchSurface(surfaceOpens.findButton("replace")), "Ctrl+H");
    add("go-to", "edit", "goTo.title", editable, () => dispatchSurface(surfaceOpens.goToButton()), "Ctrl+G");
    add("fill-series", "edit", "fill.series", model.series.enabled, () => openModal({id: "series"}));
    for (const mode of ["insert", "delete"] as const) add(`${mode}-cells`, mode === "insert" ? "insert" : "edit",
      mode === "insert" ? "cellShift.insertCells" : "cellShift.deleteCells", getWorkbookCellShiftDialogReadModel(snapshot, mode).enabled, () => openModal({id: "cellShift", args: {mode}}));
    add("paste-special", "edit", "pasteSpecial.title", getWorkbookPasteSpecialReadModel(snapshot).enabled, () => openModal({id: "pasteSpecial"}));
    add("create-table", "insert", "createTable.title", getWorkbookCreateTableReadModel(snapshot).enabled, () => openModal({id: "createTable"}), "Ctrl+T");
    const protection = getWorkbookProtectionReadModel(snapshot);
    add(protection.protected?"unprotect-sheet":"protect-sheet","tools",protection.protected?"protection.unprotect":"protection.protect",protection.canOpen,()=>openModal({id: "protection", args: {mode: "sheet"}}));
    add("cell-locking","format","protection.cells",protection.canOpen,()=>openModal({id: "protection", args: {mode: "cells"}}));
    const note = getWorkbookNoteReadModel(snapshot);
    for (const item of note.options) if (item.effect) hostCommands.push({id:item.id,categoryLabel:t("menu.insert"),
      label:t(item.id as UiMessageKey)+(note.reason === "threaded" ? ` — ${t("note.threaded")}` : ""),enabled:item.enabled,run:()=>openModal({id: "note", args: {mode: item.effect!.mode}})});
    add("insert-hyperlink", "insert", "hyperlink.insert", getWorkbookHyperlinkReadModel(snapshot).enabled, () => openModal({id: "hyperlink"}), "Ctrl+K");
    add("insert-chart", "insert", "toolbar.insertChart", chart.enabled, chart.run);
    add("insert-pivot-table", "insert", "toolbar.insertPivotTable", canInsertWorkbookPivot(snapshot), () => openModal({id: "pivotCreation"}));
    add("conditional-formatting", "format", "toolbar.conditionalFormatting", editable, () => dispatchSurface({type: "toggleConditionalFormat"}));
    add("border-style-options", "format", "menu.borderOptions", getWorkbookToolbarBordersReadModel(snapshot).enabled,
      () => openCommandPopover({kind: "borderStyle"}, "format", "workbook-toolbar-borders"));
    add("text-style-options", "format", "menu.textStyleOptions", formatting.enabled,
      () => openCommandPopover({kind: "textStyle"}, "format", "workbook-font-color-pickers"));
    add("duplicate-object", "edit", "object.duplicate", !!objectDuplication?.command, () => {
      const command = getWorkbookObjectDuplicationReadModel(session.snapshot())?.command; if (command) run(() => session.execute(command));
    });
    add("remove-duplicates", "data", "toolbar.removeDuplicates", editable, () => openModal({id: "removeDuplicates"}));
    add("text-to-columns", "data", "textToColumns.title", getWorkbookTextToColumnsAvailability(snapshot), () => openModal({id: "textToColumns"}));
    add("named-range-manager", "data", "namedRanges.title", editable, () => openModal({id: "namedRanges"}));
    add("data-validation", "data", "dataValidation.title", getWorkbookDataValidationReadModel(snapshot).enabled, () => dispatchSurface(surfaceOpens.dataValidationButton()));
    add("table-options", "data", "menu.tableOptions", editable && tableOptions.enabled && !!activeTable,
      () => {if (activeTable) openCommandPopover({kind: "table", tableId: activeTable.id}, "data");});
    for (const axis of outlineAxes) add(axis.axis === "row" ? "outline-rows" : "outline-columns", "data", axis.axis === "row" ? "menu.rowOutline" : "menu.columnOutline",
      axis.groups.length > 0 && axis.levels.some(level => level.enabled), () => openCommandPopover({kind: "outline", axis: axis.axis}, "data"));
    add("pivot-field-list", "data", "pivotTable.fieldListTitle", !!selectedPivotId, () => {if (selectedPivotId) dispatchSurface({type: "openPivotFields", pivotId: selectedPivotId});});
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
  return <UiLanguageProvider displayLanguage={displayLanguage}><SurfaceModalHostProvider value={modalHost}><div ref={root} className="msheet-app-shell flex h-full min-h-0 flex-col overflow-hidden bg-white" data-testid="workbook-workspace" data-workbook-id={workbookId}
    onKeyDownCapture={event => {
      if (blocksWorkspaceShortcuts(surface) || event.defaultPrevented || event.altKey || event.shiftKey || event.nativeEvent.isComposing) return;
      const target = event.target;
      if (target instanceof Element && target.closest(`input, textarea, select, [contenteditable="true"], ${DIALOG_SURFACE_SELECTOR}`)) return;
      const key = event.key.toLowerCase(), modifier = event.ctrlKey || event.metaKey;
      if (modifier && (key === "f" || key === "h")) {
        event.preventDefault(); event.stopPropagation(); dispatchSurface(surfaceOpens.findShortcut(key === "f" ? "find" : "replace"));
      } else if ((modifier && key === "g") || (!modifier && key === "f5")) {
        event.preventDefault(); event.stopPropagation(); dispatchSurface(surfaceOpens.goToShortcut());
      } else if (modifier && key === "k" && getWorkbookHyperlinkReadModel(session.snapshot()).enabled) {
        event.preventDefault(); event.stopPropagation(); openModal({id: "hyperlink"});
      } else if (modifier && key === "t" && getWorkbookCreateTableReadModel(session.snapshot()).enabled) {
        event.preventDefault(); event.stopPropagation(); openModal({id: "createTable"});
      }
    }}>
    <WorkbookIdentityHeader session={session} workbookName={workbookName} displayLanguage={displayLanguage} onError={onError} />
    <WorkbookCommandFinder onEditColorTheme={() => openModal({id: "colorTheme"})} showMenuBar session={session} controller={controller} open={surface.finder} onClose={() => dispatchSurface({type: "closeFinder"})}
      hostCommands={hostCommands} displayLanguage={displayLanguage} onOutcome={outcome} onError={onError} returnFocusToSheet={focusSheet} />
    <WorkbookFormattingToolbar session={session} displayLanguage={displayLanguage} onOutcome={outcome} onError={onError} returnFocusToGrid={focusGrid}
      onOpenConditionalFormat={() => {dispatchSurface({type: "openConditionalFormat"}); focusGrid();}}
      trailing={<ToolButton testId="workbook-command-finder-open" buttonRef={finderButton} title={t("commandFinder.open")} onClick={() => dispatchSurface({type: "openFinder"})}><SearchIcon /></ToolButton>}
      quickTools={<>
        <ToolButton testId="workbook-remove-duplicates" title={t("toolbar.removeDuplicates.title")} disabled={!!snapshot.editing} onClick={() => openModal({id: "removeDuplicates"})}><DeleteIcon /></ToolButton>
        <ToolButton testId="workbook-text-to-columns" title={t("textToColumns.title")} disabled={!getWorkbookTextToColumnsAvailability(snapshot)} onClick={() => openModal({id: "textToColumns"})}><TextToColumnsIcon /></ToolButton>
        <ToolButton title={t("toolbar.createTable")} disabled={!getWorkbookCreateTableReadModel(snapshot).enabled} onClick={() => openModal({id: "createTable"})}><TableCreateIcon /></ToolButton>
        <Separator />
        <ToolButton title={t("toolbar.insertChart")} disabled={!chart.enabled} onClick={chart.run}><ChartIcon /></ToolButton>
        <ToolButton title={t("pivotTable.title")} disabled={!canInsertWorkbookPivot(snapshot)} onClick={() => openModal({id: "pivotCreation"})}><PivotTableIcon /></ToolButton>
        <ToolButton title={t("find.tabFind")} onClick={() => dispatchSurface(surfaceOpens.findButton("find"))}><SearchIcon /></ToolButton>
        {onDisplayLanguageChange ? <ToolButton title={t("settings.title")} onClick={() => openModal({id: "settings"})}><GearIcon /></ToolButton> : null}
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
      </>} />
    {onOpenFile ? openFile.view : null}{saveCopy.view}{downloadXlsx.view}
    <WorkbookDelimitedTextControlsView controls={delimitedText} displayLanguage={displayLanguage} />
    <WorkbookBorderStylePopover session={session} displayLanguage={displayLanguage} onError={onError} open={commandPopover?.kind === "borderStyle"}
      anchorRef={commandPopoverAnchor} onClose={closeCommandPopover} onReturnFocus={focusGrid} />
    <WorkbookTextStylePopover session={session} displayLanguage={displayLanguage} onOutcome={outcome} onError={onError} returnFocusToGrid={focusGrid}
      open={commandPopover?.kind === "textStyle"} anchorRef={commandPopoverAnchor} onClose={closeCommandPopover} />
    <WorkbookTablePopover session={session} displayLanguage={displayLanguage} onOutcome={outcome} onError={onError} returnFocusToGrid={focusGrid}
      open={commandPopover?.kind === "table"} anchorRef={commandPopoverAnchor} onClose={closeCommandPopover} />
    {outlinedAxes.map(axis => <WorkbookOutlinePopover key={axis} session={session} axis={axis} displayLanguage={displayLanguage} onOutcome={outcome}
      onError={onError} returnFocusToGrid={focusGrid} open={commandPopover?.kind === "outline" && commandPopover.axis === axis}
      anchorRef={commandPopoverAnchor} onClose={closeCommandPopover} testId={`workbook-outline-popover-${axis}-panel`} />)}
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
    {panel ? <InspectorRailView kind={panel.kind} collapsed={panel.collapsed} onCollapsedChange={collapsed => dispatchSurface({type: "setPanelCollapsed", collapsed})} displayLanguage={displayLanguage}>
      <div className="relative h-full w-full" data-testid={panel.kind === "conditionalFormat" ? "workbook-conditional-format-panel" : panel.kind === "chart" ? "workbook-chart-editor-panel" : undefined}>
      {panel.kind === "conditionalFormat" ? <WorkbookConditionalFormatPanel session={session} displayLanguage={displayLanguage}
        onClose={() => {dispatchSurface({type: "closePanel", kind: "conditionalFormat"}); focusGrid();}} onCollapse={collapseInspector} onError={onError} />
      : panel.kind === "slicer" && panel.targetId ? <WorkbookSlicerEditorPanel session={session} objectId={panel.targetId} displayLanguage={displayLanguage}
        onClose={() => {dispatchSurface({type: "closePanel", kind: "slicer"}); focusGrid();}} onCollapse={collapseInspector} />
      : panel.kind === "pivotTable" && panel.targetId ? <WorkbookPivotTablePanel session={session} pivotId={panel.targetId} displayLanguage={displayLanguage}
        onClose={() => {dispatchSurface({type: "closePanel", kind: "pivotTable"}); focusGrid();}} onCollapse={collapseInspector} />
      : panel.kind === "chart" && panel.targetId ? <WorkbookChartEditorPanel session={session} objectId={panel.targetId} displayLanguage={displayLanguage}
        onClose={() => dispatchSurface({type: "closePanel", kind: "chart"})} onCollapse={collapseInspector} returnFocusToGrid={focusGrid} /> : null}
      </div>
    </InspectorRailView> : null}
    </div>
    <WorkbookSheetTabs session={session} displayLanguage={displayLanguage} onOutcome={outcome} onError={onError} />
    <WorkbookStatusBar session={session} view={view} displayLanguage={displayLanguage} />

    {modal?.id === "cellShift" ? <WorkbookCellShiftDialog key={modal.args.mode} session={session} mode={modal.args.mode} displayLanguage={displayLanguage}
      onClose={() => closeModal("cellShift")} returnFocusToGrid={focusGrid} onOutcome={outcome} onError={onError} /> : null}
    {modal?.id === "createTable" ? <WorkbookCreateTableDialog session={session} displayLanguage={displayLanguage} onError={onError} returnFocusToGrid={focusGrid} onClose={() => closeModal("createTable")} /> : null}
    {modal?.id === "pasteSpecial" ? <WorkbookPasteSpecialDialog session={session} displayLanguage={displayLanguage} onOutcome={outcome} onError={onError} returnFocusToGrid={focusGrid} onClose={() => closeModal("pasteSpecial")} /> : null}
    {modal?.id === "pivotCreation" ? <WorkbookCreatePivotDialog session={session} displayLanguage={displayLanguage} onClose={() => closeModal("pivotCreation")} returnFocusToGrid={focusGrid} /> : null}
    {modal?.id === "validation" ? <WorkbookDataValidationDialog session={session} displayLanguage={displayLanguage} onClose={() => closeModal("validation")} returnFocusToGrid={focusGrid} /> : null}
    {modal?.id === "library" && library && onNewWorkbook ? <WorkbookLibraryDialog library={library} displayLanguage={displayLanguage} onClose={() => closeModal("library")} onNewWorkbook={onNewWorkbook} onImport={openFile.run} onRetrySave={onRetrySave} /> : null}
    {modal?.id === "colorTheme" ? <WorkbookColorThemeDialog session={session} onClose={() => closeModal("colorTheme")} returnFocusToGrid={focusSheet} displayLanguage={displayLanguage} /> : null}
    {modal?.id === "settings" && onDisplayLanguageChange ? <WorkbookSettingsDialog session={session} displayLanguage={displayLanguage} onDisplayLanguageChange={onDisplayLanguageChange} onClose={() => closeModal("settings")} returnFocusToGrid={focusSheet} onError={onError} /> : null}
    {surface.fullscreen?.kind === "print" ? <WorkbookPrintPreview returnFocusToGrid={focusGrid} workbookName={snapshot.workbook.settings.workbookName ?? workbookName} session={session} displayLanguage={displayLanguage} onClose={() => dispatchSurface({type: "closeFullscreen"})} /> : null}
    {modal?.id === "protection" ? <WorkbookProtectionDialog session={session} mode={modal.args.mode} displayLanguage={displayLanguage} onClose={()=>closeModal("protection")} returnFocusToGrid={focusGrid} /> : null}
    {modal?.id === "note" ? <WorkbookNoteDialog session={session} mode={modal.args.mode} displayLanguage={displayLanguage} onClose={()=>closeModal("note")} returnFocusToGrid={focusGrid} /> : null}
    {modal?.id === "hyperlink" ? <WorkbookHyperlinkDialog session={session} displayLanguage={displayLanguage} onClose={() => closeModal("hyperlink")} returnFocusToGrid={focusGrid} /> : null}
    {modal?.id === "removeDuplicates" ? <WorkbookRemoveDuplicatesDialog session={session} displayLanguage={displayLanguage} onClose={() => closeModal("removeDuplicates")} returnFocusToGrid={focusGrid} /> : null}
    {modal?.id === "textToColumns" ? <WorkbookTextToColumnsDialog session={session} displayLanguage={displayLanguage} onClose={() => closeModal("textToColumns")} returnFocusToGrid={focusGrid} /> : null}
    {modal?.id === "namedRanges" ? <WorkbookNamedRangeManagerDialog session={session} displayLanguage={displayLanguage} onClose={() => closeModal("namedRanges")} returnFocusToGrid={focusGrid} /> : null}
    {modal?.id === "goTo" ? <WorkbookGoToDialog session={session} displayLanguage={displayLanguage} onClose={() => closeModal("goTo")} returnFocusToGrid={focusGrid} /> : null}
    {card?.kind === "find" ? <WorkbookFindDialog session={session} initialMode={card.args.mode} displayLanguage={displayLanguage} onClose={() => dispatchSurface({type: "closeCard"})} returnFocusToGrid={focusGrid} /> : null}
    {modal?.id === "series" ? <WorkbookFillSeriesDialog session={session} displayLanguage={displayLanguage} onClose={() => closeModal("series")} returnFocusToGrid={focusGrid} onOutcome={outcome} onError={onError} /> : null}
  </div></SurfaceModalHostProvider></UiLanguageProvider>;
}

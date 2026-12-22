import type {ChooseWorkbookReopen} from "./WorkbookReopenDialog";
import type {WorkbookSaveAsFormat} from "./WorkbookSaveAsDialog";
import {workbookLibraryProblem} from "./workbook-library-problem";
import {recentWorkbookItems} from "./workbook-library-rows";
import {WorkbookLibraryConflict} from "../browser-persistence/workbook-library";
import {WorkbookLibrarySaveError, type WorkbookFileChangedChoice, type WorkbookFileSaveFailure} from "../browser-persistence/workbook-library-host";
import type {WorkbookFileHandle} from "../browser-persistence/workbook-file-access";
import type {WorkbookSaveResult} from "../workbook-save";
import {workbookOpenRefusalReason} from "../workbook-open-error";
import type {AppMenuItemSource} from "./AppMenuBarContent";
import {getWorkbookProtectionReadModel} from "./spreadsheet-ui-session";
import {getWorkbookNoteReadModel} from "./spreadsheet-ui-session";
import {MessageBanner, WorkbookMessageBanner} from "./WorkbookMessageBanner";
import {WorkbookMessageArea, type MessageAreaItem} from "./WorkbookMessageArea";
import {nextSaveFailureShown} from "./message-area";
import {getWorkbookSheetFeedbackText} from "./WorkbookSheetFeedback";
import {Button} from "./kit/Button";
import {InspectorRailView} from "./InspectorRailView";
import {WorkbookIdentityHeader, workbookSaveStateText, type WorkbookFileLinkState} from "./WorkbookIdentityHeader";
import type {WorkbookLibraryControls} from "./WorkbookLibraryDialog";
import type {WorkbookVersionHistoryControls} from "./WorkbookVersionHistoryDialog";
import {ToolbarAdaptiveGroup} from "./WorkbookToolbar";
import {ToolButton, Separator} from "./toolbar-primitives";
import {runWorkbookContextClipboard} from "./workbook-context-clipboard";
import {SearchIcon, UndoIcon, RedoIcon, CopyIcon, CutIcon, PasteIcon, FormatPainterIcon, CloseIcon, LinkIcon, ChartIcon, FilterIcon, CommandFinderIcon, ChevronDownIcon, WarningIcon} from "./icons";
import {WorkbookCellShiftDialog} from "./WorkbookCellShiftDialog";
import {getWorkbookFormatPainterReadModel, getWorkbookCellShiftDialogReadModel} from "./spreadsheet-ui-session";
import {getWorkbookCommandFinderKeywords, getWorkbookDisabledReasonKey} from "./workbook-command-finder-items";
import {WorkbookCommandFinder, type WorkbookFinderHostCommand} from "./WorkbookCommandFinder";
import {WorkbookCreateTableDialog} from "./WorkbookCreateTableControls";
import {getWorkbookCreateTableReadModel, getWorkbookPasteSpecialReadModel, getWorkbookToolbarSheetViewReadModel} from "./spreadsheet-ui-session";
import {toggleWorkbookSplit} from "./workbook-split-controls";
import {useWorkbookGridView} from "./use-workbook-grid-view";
import {useWorkbookDelimitedTextControls, WorkbookDelimitedTextControlsView} from "./WorkbookDelimitedTextControls";
import {WorkbookBorderStylePopover} from "./WorkbookBorderStyleControls";
import {WorkbookTextStylePopover} from "./WorkbookFontColorControls";
import {WorkbookOutlinePopover} from "./WorkbookOutlineControls";
import {useWorkbookOpenFile, useWorkbookSaveCopy, type WorkbookOpenFileOptions} from "./workbook-file-commands";
import {useWorkbookFileDrop, type DroppedFileHandle} from "./use-workbook-file-drop";
import {DropOverlay} from "./kit/DropOverlay";
import {useMountedRef} from "./use-mounted-ref";
import {getWorkbookTextToColumnsAvailability, getWorkbookTextToColumnsDisabledReason, getWorkbookObjectDuplicationReadModel, getWorkbookObjectDuplicationDisabledReason} from "./spreadsheet-ui-session";
import {WorkbookHyperlinkDialog} from "./WorkbookHyperlinkDialog";
import {getWorkbookToolbarFilterReadModel, getWorkbookHyperlinkReadModel, getWorkbookToolbarBordersReadModel, getWorkbookToolbarFormattingReadModel, getWorkbookToolbarTableReadModel, getWorkbookOutlineReadModel} from "./spreadsheet-ui-session";
import {getWorkbookSelectedSlicerId} from "./spreadsheet-ui-session";
import {useWorkbookChartInsertion} from "./WorkbookInsertChartButton";
import {WorkbookValidationFeedback} from "./WorkbookValidationFeedback";
import {WorkbookGoToDialog} from "./WorkbookGoToDialog";
import {WorkbookFileWarnings, droppedFilesMessage, hasWorkbookFileWarnings, type WorkbookFileNotice} from "./WorkbookFileWarnings";
import {useCallback, useEffect, useLayoutEffect, useMemo, useReducer, useRef, useState, useSyncExternalStore, type KeyboardEvent as ReactKeyboardEvent, type ReactNode} from "react";
import {blocksWorkspaceShortcuts, initialSurfaceState, surfaceOpens, surfaceReducer, type SurfaceModal, type SurfacePanel, type SurfacePanelKind} from "./surface-state";
import {findShortcut, type KeyInput, type WorkbookInteractionController, type WorkbookInteractionResult} from "@msheet/interaction";
import {WORKSPACE_SHORTCUTS, getWorkbookShortcutLabel} from "./workbook-shortcuts";
import {captureWorkbookConditionalFormatTarget, canInsertWorkbookPivot, getWorkbookActivePivotReport, getWorkbookChartPanelReadModel, getWorkbookDataValidationReadModel, getWorkbookToolbarFillReadModel, type WorkbookRangeTargetTracker, type WorkbookSession} from "./spreadsheet-ui-session";
import {WorkbookFormattingToolbar} from "./WorkbookFormattingToolbar";
import {WorkbookStatusBar} from "./WorkbookStatusBar";
import {WorkbookSheetTabs} from "./WorkbookSheetTabs";
import {WorkbookFormulaBar} from "./WorkbookFormulaBar";
import {WorkbookGrid} from "./WorkbookGrid";
import {WorkbookFindDialog} from "./WorkbookFindDialog";
import {UiLanguageProvider} from "./kit/ui-language";
import {CommitFieldScopeProvider} from "./kit/use-commit-field";
import {useInspectorPanelScope} from "./inspector-panel-scope";
import {getPanelHistoryCommand} from "./panel-history-shortcuts";
import {BLOCKING_DIALOG_SELECTOR, DIALOG_SURFACE_SELECTOR, ModalPickSurface} from "./kit/ModalDialog";
import {createLazySurface, LazySurfaceBoundary} from "./kit/lazy-surface";
import {retryChunkUrl} from "./lazy-chunk";
import {preloadWorkspaceSurfaces, scheduleWorkspaceSurfacePreload, workspaceSurfaces} from "./workspace-surfaces";
import {SurfaceModalHostProvider, type SurfaceModalHost} from "./surface-modal-host";
import {getUiStrings, type UiMessageKey} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import type {NamedRangeCapture} from "./WorkbookNamedRangePanel";

import type {WorkbookPersistenceState} from "../browser-persistence/workbook-session-persistence";
import type {WorkbookPositionBinding} from "../browser-persistence/workbook-position";
import type {WorkbookRegionalSettings} from "../browser-persistence/default-workbook-settings";

// Loaded on first use: the data validation and named-range panels are not needed before the grid is usable.
// After a failed load the production build imports a panel's chunk under a new URL (lazy-chunk.ts).
const dataValidationPanel = createLazySurface(failures => (failures === 0 || import.meta.env.DEV ? import("./WorkbookDataValidationPanel")
  : import(/* @vite-ignore */ retryChunkUrl("__msheet_lazy_chunk__src/ui/WorkbookDataValidationPanel.tsx__", import.meta.url)) as Promise<typeof import("./WorkbookDataValidationPanel")>)
  .then(module => module.WorkbookDataValidationPanel));
const namedRangePanel = createLazySurface(failures => (failures === 0 || import.meta.env.DEV ? import("./WorkbookNamedRangePanel")
  : import(/* @vite-ignore */ retryChunkUrl("__msheet_lazy_chunk__src/ui/WorkbookNamedRangePanel.tsx__", import.meta.url)) as Promise<typeof import("./WorkbookNamedRangePanel")>)
  .then(module => module.WorkbookNamedRangePanel));
const preloadLazySurfaces = () => Promise.all([preloadWorkspaceSurfaces(), dataValidationPanel.preload(), namedRangePanel.preload()]);
const {WorkbookColorThemeDialog, WorkbookCreatePivotDialog, WorkbookFileChangedDialog, WorkbookFillSeriesDialog, WorkbookLibraryDialog, WorkbookVersionHistoryDialog, WorkbookReopenDialog, WorkbookSaveAsDialog, WorkbookNoteDialog, WorkbookPasteSpecialDialog,
  WorkbookPrintPreview, WorkbookProtectionDialog, WorkbookRemoveDuplicatesDialog, WorkbookSettingsDialog, WorkbookTextToColumnsDialog,
  WorkbookChartEditorPanel, WorkbookConditionalFormatPanel, WorkbookPivotTablePanel, WorkbookSlicerEditorPanel, WorkbookTableDesignPanel} = workspaceSurfaces;
/** Whether the panel kind's surface has loaded; panels not in the lazy chunk count as loaded. */
const panelSurfaceReady = (kind: SurfacePanelKind) => (kind === "chart" ? WorkbookChartEditorPanel : kind === "pivotTable" ? WorkbookPivotTablePanel
  : kind === "slicer" ? WorkbookSlicerEditorPanel : kind === "conditionalFormat" ? WorkbookConditionalFormatPanel : undefined)?.ready() ?? true;
/** Whether a panel's target still exists: charts and slicers are sheet objects; conditional formatting owns its captured sheet. */
const panelTargetExists = (snapshot: ReturnType<WorkbookSession["snapshot"]>, panel: SurfacePanel) =>
  panel.kind === "pivotTable" && panel.targetId ? snapshot.workbook.pivotEditor(panel.targetId) !== null
    : (panel.kind === "chart" || panel.kind === "slicer") && panel.targetId ? !!snapshot.workbook.object(panel.targetId)
    : panel.kind === "conditionalFormat" && panel.capture ? snapshot.workbook.sheets.some(sheet => sheet.id === panel.capture!.sheetId && sheet.visibility === "visible")
    : true;
/** Starts loading a surface a command is about to open; a failure stays silent (the surface's slot reports it). */
const preloadSurface = (surface: {preload(): Promise<void>}) => {surface.preload().catch(() => {});};
/** A popover opened by a menu command, anchored below the toolbar (it has no toolbar trigger). */
type CommandPopover = {kind: "borderStyle"} | {kind: "textStyle"} | {kind: "outline"; axis: "row" | "column"};
const noFileOperation = async () => {};
const DOCUMENT_SHORTCUTS = WORKSPACE_SHORTCUTS.filter(binding => binding.listener === "document");
const CAPTURE_SHORTCUTS = WORKSPACE_SHORTCUTS.filter(binding => binding.listener === "workspace");
const WINDOW_SHORTCUTS = WORKSPACE_SHORTCUTS.filter(binding => binding.listener === "window");
/**
 * The information row a file notice adds: a clean open of a disk file (now a browser copy), a clean download, or the
 * copy Make a copy switched to.
 */
const fileInfoNotice = (notice: WorkbookFileNotice | undefined, id: number) => notice && !notice.diagnostics.length
  && (notice.operation === "open" || notice.operation === "save" || notice.operation === "copy" || notice.operation === "restore") ? {notice, id} : undefined;
/** "Opened “name”. N other dropped files…" after a dropped file switched to its saved copy (no open row says it). */
const switchDropNotice = (notice: WorkbookFileNotice | undefined, id: number) => notice?.operation === "switch" && (notice.droppedFiles ?? 0) > 1
  ? {kind: "opened" as "opened" | "ready", name: notice.fileName, count: notice.droppedFiles ?? 0, id} : undefined;
/** Whether the host can switch away from this workbook now (New workbook, Make a copy, File > Open recent): no edit or command is running. */
const canSwitchWorkbook = (snapshot: ReturnType<WorkbookSession["snapshot"]>) => !snapshot.editing && snapshot.pendingCommandCount === 0;
/** Whether keyboard focus is in a field that takes typed text (its value may be an uncommitted draft). */
const textEntryFocused = () => {
  const active = document.activeElement;
  return active instanceof HTMLTextAreaElement || active instanceof HTMLElement && active.isContentEditable
    || active instanceof HTMLInputElement && !["button", "checkbox", "color", "file", "hidden", "image", "radio", "range", "reset", "submit"].includes(active.type);
};
const toKeyInput = (event: KeyboardEvent): KeyInput => ({key: event.key, code: event.code, ctrl: event.ctrlKey, meta: event.metaKey,
  shift: event.shiftKey, alt: event.altKey, composing: event.isComposing});
/** Replacement app composition. The host owns runtime lifetime, dimensions and persistence. */
export function WorkbookWorkspace({session, controller, viewport, displayLanguage, onError: onHostError, persistenceState, onRetrySave, onSave, onSaveGesture, fileLink, pickOpenFile, droppedFileHandle, saveToNewFile, onUnlinkFile, onSaveCopy, onOpenFile, onDownloadXlsx, onMakeCopy, workbookFileName, fileNotice, otherTabWarning, historyWarning, versionHistory, unopenableNotice, onDisplayLanguageChange, onSaveDefaultWorkbookSettings, onNewWorkbook, workbookName, workbookId, library, position}: {
  position?: WorkbookPositionBinding;
  onNewWorkbook?: () => void | Promise<void>;
  workbookId?: string;
  library?: WorkbookLibraryControls;
  workbookName?: string;
  onDisplayLanguageChange?: (language: DisplayLanguageSetting) => void;
  /** Saves the regional settings used by new and imported workbooks (a browser preference). */
  onSaveDefaultWorkbookSettings?: (settings: WorkbookRegionalSettings) => void;
  persistenceState?: WorkbookPersistenceState;
  onRetrySave?: () => void;
  /**
   * Save (mod+S, File > Save): saves the workbook in this browser now, retrying a failed save, and resolves whether
   * everything is saved afterwards. The workspace commits an active cell edit first. With a linked file it also writes
   * the file and resolves that outcome; `confirmFileChanged` asks the user when the file changed on disk.
   */
  onSave?: (confirmFileChanged: () => Promise<WorkbookFileChangedChoice>) => Promise<WorkbookSaveResult>;
  /**
   * Called synchronously in the user's Save gesture, before anything waits (a file permission request needs the
   * gesture); `pendingDraft` when Save will first commit a draft (the workbook name) the session does not know about.
   */
  onSaveGesture?: (pendingDraft: boolean) => void;
  /** The linked disk file Save writes, for the header. */
  fileLink?: WorkbookFileLinkState | null;
  /** Open… through the browser's file picker (a linked file); without it Open… uses the file input. */
  pickOpenFile?: () => Promise<{file: File; handle: WorkbookFileHandle} | null>;
  /** Reads a dropped file's handle during the drop, so a dropped .msheet is linked like one opened by Open…. */
  droppedFileHandle?: DroppedFileHandle;
  /**
   * Save as… .msheet through the browser's save picker, which it starts before it waits (so call it in the user's
   * gesture): resolves null when the picker is cancelled, else the file written and whether the workbook is now linked
   * to it (it is not when its changes are not saved in this browser: the file is then a copy). Without it, Save as
   * downloads.
   */
  saveToNewFile?: (suggestedName: string) => Promise<{fileName: string; linked: boolean} | null>;
  /** Removes the link to the disk file (offered when the file was moved or deleted). */
  onUnlinkFile?: () => Promise<void>;
  /** Open… and a file dropped on the window; `options.droppedFiles` says how many were dropped when there were several. */
  onOpenFile?: (file: File, choose: ChooseWorkbookReopen, options?: WorkbookOpenFileOptions) => Promise<void>;
  /** Downloads the workbook as .msheet, named `fileName` (without the extension) when given, else after the workbook. */
  onSaveCopy?: (fileName?: string) => Promise<void>;
  /** Downloads the workbook as .xlsx, named like `onSaveCopy`. */
  onDownloadXlsx?: (fileName?: string) => Promise<void>;
  /**
   * Make a copy: duplicates the current workbook in the browser library and switches to the copy (the host then posts a
   * "copy" file notice). A rejection is shown as an error row.
   */
  onMakeCopy?: () => Promise<void>;
  /** The current workbook's original file name (a library entry's source or file name); Save as defaults to its format. */
  workbookFileName?: string | null;
  fileNotice?: WorkbookFileNotice;
  /**
   * "This workbook is also open in another tab": the host posts it (a new id each time) when this tab opens a workbook
   * another tab already has open, and clears it when the other tab lets the workbook go or the user dismisses it.
   */
  otherTabWarning?: {readonly id: number; onDismiss(): void};
  /** A version-history snapshot could not be kept (the save itself succeeded); posted again after a dismissal. */
  historyWarning?: {readonly id: number; onDismiss(): void};
  /** File > Version history… for the current workbook. */
  versionHistory?: WorkbookVersionHistoryControls;
  /** Shown when startup could not open the stored workbook and began a new one. */
  unopenableNotice?: {name?: string; reason: string; onDownload?: () => void; onDismiss: () => void};
  session: WorkbookSession;
  controller: WorkbookInteractionController;
  viewport?: {width: number; height: number; scrollLeft: number; scrollTop: number};
  displayLanguage?: DisplayLanguageSetting;
  onError: (error: unknown) => void;
}) {
  // Notices for the message area; each new one gets its own id (docs/ui-shell.md, "Shell layout").
  const noticeIds = useRef(0);
  // XLSX loss diagnostics stay until dismissed: the host replaces its notice on every file operation, and a later clean
  // operation (Save a Copy, a lossless download) does not remove the earlier warnings.
  const [seenFileNotice, setSeenFileNotice] = useState(fileNotice);
  const [fileWarnings, setFileWarnings] = useState(() => hasWorkbookFileWarnings(fileNotice) ? {notice: fileNotice, id: 0} : undefined);
  const [openCancelled, setOpenCancelled] = useState<number>();
  const [replacementFailure, setReplacementFailure] = useState(() => fileNotice?.replacementRemovalFailed ? 0 : undefined);
  // A clean open ("you are editing a browser copy") or download ("Downloaded …"); with diagnostics the warning row says it.
  const [fileInfo, setFileInfo] = useState(() => fileInfoNotice(fileNotice, 0));
  // "Opened the first of N dropped files." for a CSV/TSV import preview or a switch to a saved copy; a workbook open
  // says it in its own notice row.
  const [dropInfo, setDropInfo] = useState(() => switchDropNotice(fileNotice, 0));
  // "Couldn’t link “Plan.msheet” to this workbook…": an "Open saved copy" whose relink failed; stays until dismissed.
  const [relinkFailure, setRelinkFailure] = useState(() => fileNotice?.relinkFailed ? {id: 0, fileName: fileNotice.fileName, target: fileNotice.relinkFailed.target} : undefined);
  if (fileNotice !== seenFileNotice) {
    setSeenFileNotice(fileNotice);
    if (fileNotice?.replacementRemovalFailed) setReplacementFailure(++noticeIds.current);
    if (fileNotice?.operation === "cancel") setOpenCancelled(++noticeIds.current);
    if (fileNotice?.relinkFailed) setRelinkFailure({id: ++noticeIds.current, fileName: fileNotice.fileName, target: fileNotice.relinkFailed.target});
    if (hasWorkbookFileWarnings(fileNotice)) setFileWarnings({notice: fileNotice, id: ++noticeIds.current});
    const info = fileInfoNotice(fileNotice, noticeIds.current + 1);
    if (info) {noticeIds.current++; setFileInfo(info);}
    const dropped = switchDropNotice(fileNotice, noticeIds.current + 1);
    if (dropped) {noticeIds.current++; setDropInfo(dropped);}
  }
  // "All changes are saved in this browser.": each confirmed Save posts it anew (restarting its timeout). It answers
  // that Save only: it goes as soon as another command commits or runs, or the save state leaves "saved".
  const [saveConfirmation, setSaveConfirmation] = useState<{id: number; revision: number; sawSaved: boolean; fileName?: string}>();
  // "Could not save to “Plan.msheet” (…)": stays until dismissed or the next Save writes the file.
  const [fileSaveFailure, setFileSaveFailure] = useState<{id: number; fileName: string; reason: WorkbookFileSaveFailure}>();
  // "Saved a copy to “Rescue.msheet”…": Save as… wrote a file it could not link (the changes are not saved in this browser).
  const [savedCopy, setSavedCopy] = useState<{id: number; fileName: string}>();
  // The save failure appears on "error" and stays through a retry until the host confirms "saved" (message-area.ts).
  const [saveFailureShown, setSaveFailureShown] = useState(() => nextSaveFailureShown(false, persistenceState));
  if (nextSaveFailureShown(saveFailureShown, persistenceState) !== saveFailureShown) setSaveFailureShown(!saveFailureShown);
  // The notice the message area shows: the header offers Retry while a save failure waits behind another notice.
  const [visibleNotice, setVisibleNotice] = useState<string | null>(null);
  // Sheet operations ("Sheet added") are information notices; mounting does not replay an earlier one.
  const [sheetFeedbackSeen, setSheetFeedbackSeen] = useState(() => ({session, id: session.snapshot().sheetCommandFeedback?.id ?? 0}));
  if (sheetFeedbackSeen.session !== session) setSheetFeedbackSeen({session, id: session.snapshot().sheetCommandFeedback?.id ?? 0});
  const [message, setMessageState] = useState<{text: string; id: number}>();
  const setMessage = useCallback((text?: string) => setMessageState(text === undefined ? undefined : {text, id: ++noticeIds.current}), []);
  const onError = useCallback((error: unknown) => {
    setMessage(getUiStrings(displayLanguage).t("feedback.operationFailed"));
    try {onHostError(error);} catch { /* Host reporting must not create another unhandled rejection. */ }
  }, [displayLanguage, onHostError, setMessage]);
  const confirmedSnapshot = session.snapshot();
  if (saveConfirmation) {
    if (confirmedSnapshot.workbook.revision !== saveConfirmation.revision || confirmedSnapshot.pendingCommandCount > 0
      || persistenceState === "error" || saveConfirmation.sawSaved && persistenceState !== "saved") setSaveConfirmation(undefined);
    else if (!saveConfirmation.sawSaved && persistenceState === "saved") setSaveConfirmation({...saveConfirmation, sawSaved: true});
  }
  const [surface, dispatchSurface] = useReducer(surfaceReducer, initialSurfaceState);
  // A session change clears every surface before anything renders against the new session.
  const [surfaceSession, setSurfaceSession] = useState(session);
  const [commandPopover, setCommandPopover] = useState<CommandPopover | null>(null);
  if (surfaceSession !== session) {setSurfaceSession(session); dispatchSurface({type: "reset"}); setCommandPopover(null);}
  const openModal = (modal: SurfaceModal) => dispatchSurface({type: "openModal", modal});
  const closeModal = (id: SurfaceModal["id"]) => dispatchSurface({type: "closeModal", id});
  const {modal, panel, card} = surface;
  const panelScope = useInspectorPanelScope(panel, dispatchSurface);
  // Each "Data validation…" captures the selection anew when it runs (before the lazy panel loads): a new target
  // replaces a clean panel, a dirty one blocks it. The workspace owns each capture until its panel is neither shown nor
  // waiting to be shown.
  const dataValidationTargets = useRef(0);
  const dataValidationCaptures = useRef(new Map<string, {session: WorkbookSession; tracker: WorkbookRangeTargetTracker}>());
  const openDataValidation = useCallback(() => {
    const targetId = `selection-${++dataValidationTargets.current}`, current = session.snapshot();
    dataValidationCaptures.current.set(targetId, {session, tracker: session.trackRangeTarget(current.activeSheetId, current.selection)});
    dispatchSurface({type: "openDataValidation", targetId});
  }, [session]);
  const shownCapture = panel?.kind === "dataValidation" ? panel.targetId : undefined;
  const waitingCapture = panel?.pendingExit?.next?.kind === "dataValidation" ? panel.pendingExit.next.targetId : undefined;
  useEffect(() => {
    for (const [targetId, capture] of dataValidationCaptures.current) if (capture.session !== session || (targetId !== shownCapture && targetId !== waitingCapture)) {
      capture.tracker.dispose(); dataValidationCaptures.current.delete(targetId);
    }
  }, [session, shownCapture, waitingCapture]);
  useEffect(() => () => {for (const capture of dataValidationCaptures.current.values()) capture.tracker.dispose(); dataValidationCaptures.current.clear();}, []);
  // "Named range manager…" captures the selection when it runs (before the lazy panel loads): the first new name refers to it.
  const [namedRangeCapture, setNamedRangeCapture] = useState<NamedRangeCapture>();
  const openNamedRanges = useCallback(() => {
    const current = session.snapshot();
    setNamedRangeCapture({sheetId: current.activeSheetId, selection: current.selection});
    dispatchSurface({type: "openNamedRanges"});
  }, [session]);
  // One line after an object panel lost its target while holding a draft (the draft is discarded, nothing dispatched),
  // or after a panel's notice (a stale data validation save). Data validation keeps its draft on a lost target (#REF!).
  const [panelNotice, setPanelNotice] = useState<{text: string; id: number}>();
  // Every modal lives in this slot. Sheet-tab dialogs, merge confirmations and the CSV/TSV import are rendered by the component that opened them;
  // Paste special and Create Table opened from the toolbar or the grid are rendered below like the rest.
  const modalCollapsed = surface.modalCollapsed === true;
  const modalHost = useMemo<SurfaceModalHost>(() => ({modal, collapsed: modalCollapsed, standalone: false, open: modal => dispatchSurface({type: "openModal", modal}),
    close: id => dispatchSurface({type: "closeModal", id}), setCollapsed: (id, collapsed) => dispatchSurface({type: "setModalCollapsed", id, collapsed})}), [modal, modalCollapsed]);
  const [formulaBarFocused, setFormulaBarFocused] = useState(false);
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot);
  const {view, model: viewModel, showFormulaBar, setShowFormulaBar, showMenus, setShowMenus} = useWorkbookGridView(onError, snapshot, workbookId);
  const delimitedText = useWorkbookDelimitedTextControls(session, displayLanguage, modalHost);
  const objectDuplication = getWorkbookObjectDuplicationReadModel(snapshot);
  const selectedSlicerId = getWorkbookSelectedSlicerId(snapshot);
  const selectedPivotId = getWorkbookActivePivotReport(snapshot)?.id ?? null;
  const selectedChartId = getWorkbookChartPanelReadModel(snapshot)?.objectId ?? null;
  // A field picking from the grid keeps its panel: selections made while it picks never switch the inspector.
  const referencePicking = Boolean(snapshot.referencePick);
  useEffect(() => {dispatchSurface({type: "selectionChanged", selection: {chartId: selectedChartId, pivotId: selectedPivotId, slicerId: selectedSlicerId}, referencePicking});},
    // When the pick ends the current selection is recorded again (it may have changed before the pick restored it).
    [session, selectedChartId, selectedPivotId, selectedSlicerId, referencePicking]);
  const painter = getWorkbookFormatPainterReadModel(snapshot);
  const model = getWorkbookToolbarFillReadModel(snapshot), {t, language} = getUiStrings(displayLanguage);
  const root = useRef<HTMLDivElement>(null), gridHost = useRef<HTMLDivElement>(null);
  const commandPopoverOrigin = useRef<{category: "format" | "data"; owner?: string}>(undefined);
  const commandPopoverAnchor = useMemo(() => ({
    get current() {
      const origin = commandPopoverOrigin.current;
      if (!origin) return null;
      const {category, owner} = origin;
      const find = (selector: string) => root.current?.querySelector<HTMLElement>(selector) ?? null;
      const control = owner ? find(`[data-testid="${owner}"]`) : null;
      if (control && control.getClientRects().length > 0 && !control.closest("[hidden]")) return control;
      const fallbacks = [`[aria-controls="app-menu-${category}"]`, '[data-testid="app-menu-more"]',
        '[data-testid="workbook-show-menus"]', '[data-testid="workbook-command-finder-open"]']
        .map(find).filter((element): element is HTMLElement => !!element && !element.closest("[hidden]"));
      // In a layout-free environment use the first trigger present.
      return fallbacks.find(element => element.getClientRects().length > 0) ?? fallbacks[0] ?? null;
    },
  }), []);
  const finderButton = useRef<HTMLButtonElement>(null);
  const workspaceSession = useRef(session); workspaceSession.current = session;
  // Host shortcuts (WORKSPACE_SHORTCUTS) run synchronously inside the key press, which opening the file picker needs;
  // each returns whether it handled the key. The document listener reads the latest ones.
  const shortcutRuns = useRef<Partial<Record<string, () => boolean>>>({});
  useEffect(() => {
    const handle = (event: KeyboardEvent) => {
      if (event.defaultPrevented || snapshot.editing) return;
      // `inert` does not stop document listeners: a locked workspace (a file is opening) takes no shortcuts.
      if (root.current?.closest("[inert]")) return;
      const binding = findShortcut(DOCUMENT_SHORTCUTS, toKeyInput(event));
      if (!binding) return;
      if (root.current?.querySelector(`${BLOCKING_DIALOG_SELECTOR}, [data-testid="print-preview"]`)) return;
      const target = event.target;
      if (target instanceof Element && target.closest(`input, textarea, select, [contenteditable="true"], ${DIALOG_SURFACE_SELECTOR}`)) return;
      if (target instanceof Node && target !== document && target !== document.body && target !== document.documentElement && !root.current?.contains(target)) return;
      if (shortcutRuns.current[binding.commandId]?.()) event.preventDefault();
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
  // Make a copy switches to the copy, and Open saved copy to the saved workbook (a new workspace, posted with its
  // notice): keyboard focus continues on its grid.
  useEffect(() => {if (fileNotice?.operation === "copy" || fileNotice?.operation === "switch" || fileNotice?.operation === "restore") focusGrid();}, [fileNotice, focusGrid]);
  // Rarely used surfaces load once the browser is idle after the grid is usable (workspace-surfaces.ts).
  useEffect(() => scheduleWorkspaceSurfacePreload(preloadLazySurfaces), []);
  const collapseInspector = () => {dispatchSurface({type: "setPanelCollapsed", collapsed: true}); focusGrid();};
  /** The panel's object is gone (deleted, or removed by undo): close at once, dropping any draft with a notice. */
  const panelTargetLost = (kind: SurfacePanelKind) => {
    // The panel's fields may already have unmounted with it; the slot still records the draft it held.
    const discarded = !!panel?.dirty || (panelScope?.isDirty() ?? false);
    panelScope?.revertAll();
    dispatchSurface({type: "closePanel", kind, discard: true});
    if (discarded) setPanelNotice({text: t("inspector.draftDiscarded"), id: ++noticeIds.current});
  };
  // A panel still loading cannot notice that its target went away (Insert chart undone, its sheet deleted): close its slot here. Loaded
  // panels report the loss themselves.
  const loadingTargetLost = !!panel && !panelSurfaceReady(panel.kind) && !panelTargetExists(snapshot, panel);
  useEffect(() => {if (loadingTargetLost && panel) panelTargetLost(panel.kind);});
  // Workbook undo/redo from panel controls without a draft (the grid's chords, docs/ui-shell.md "Apply semantics").
  const handlePanelKeyDown = (event: ReactKeyboardEvent<HTMLDivElement>) => {
    if (event.defaultPrevented) return;
    const command = getPanelHistoryCommand(toKeyInput(event.nativeEvent), event.target, event.currentTarget, panelScope);
    if (!command) return;
    event.preventDefault(); event.stopPropagation();
    try {void controller.dispatch({kind: command}).then(outcome).catch(onError);} catch (error) {onError(error);}
  };
  const focusSheet = useCallback(() => {
    if (session.snapshot().editing) root.current?.querySelector<HTMLTextAreaElement>('textarea[aria-label="Cell editor"]')?.focus({preventScroll: true});
    else focusGrid();
  }, [session, focusGrid]);
  const outcome = useCallback((result: WorkbookInteractionResult) => {
    setMessage(result?.status === "rejected" && result.code !== "dataValidation" && result.code !== "canceled" ? result.message : undefined);
  }, [setMessage]);
  const run = (operation: () => Promise<WorkbookInteractionResult>, returnFocus = true) => {
    try {void operation().then(outcome).catch(onError);} catch (error) {onError(error);}
    if (returnFocus) focusGrid();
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
  const mounted = useMountedRef();
  // Save commits an active cell edit first (keeping the selection); a rejected commit stays in edit mode with its
  // usual feedback and saves nothing. The confirmation appears only when the host reports everything saved.
  // A workbook-name draft commits first (its Enter path); a rejected name keeps its field and error.
  const nameDraft = useRef<(() => Promise<boolean>) | null>(null);
  const save = async () => {
    if (!onSave) return;
    const commitName = nameDraft.current;
    // First, before anything waits: the linked file's permission request needs this gesture.
    onSaveGesture?.(!!commitName);
    const live = () => mounted.current && workspaceSession.current === session;
    if (commitName && (!await commitName() || !live())) return;
    if (session.snapshot().editing) {
      const result = await controller.dispatch({kind: "commitEdit"});
      if (!live()) return;
      outcome(result);
      if (result?.status === "rejected" || session.snapshot().editing) return;
      // The editor (in-cell or formula bar) is done: the next keystroke goes to the grid and starts a new edit.
      focusGrid();
    }
    const saved = await onSave(confirmFileChanged);
    if (!live()) return;
    const after = session.snapshot();
    if (typeof saved === "boolean") {
      setSaveConfirmation(saved ? {id: ++noticeIds.current, revision: after.workbook.revision, sawSaved: false} : undefined);
      return;
    }
    setSaveConfirmation(saved.status === "saved" || saved.status === "upToDate"
      ? {id: ++noticeIds.current, revision: after.workbook.revision, sawSaved: false, fileName: saved.fileName} : undefined);
    if (saved.status === "failed") setFileSaveFailure({id: ++noticeIds.current, fileName: saved.fileName, reason: saved.reason});
    else if (saved.status !== "cancelled") setFileSaveFailure(undefined);
    if (saved.status === "saveAs") openModal({id: "saveAs"});
  };
  const runSave = () => {void save().catch(onError);};
  // View > Menus (Hide menus, Ctrl+Shift+F): a workbook-name draft commits first, as for Save, and a rejected name keeps
  // the row with its error. Either way focus continues on the sheet, before the row (which may hold it) unmounts. Like the
  // formula bar toggle it does nothing during a cell edit, and a command popover anchored to the row or its chevrons closes.
  const toggleMenus = async () => {
    if (session.snapshot().editing) return;
    if (showMenus) {
      const commitName = nameDraft.current;
      if (commitName) {
        if (!await commitName() || !mounted.current || workspaceSession.current !== session) return;
        // While the name committed, the user may have moved on (the finder, a dialog, another control): leave them there.
        const surface = liveSurface.current, focus = document.activeElement;
        if (surface.finder || surface.modal || surface.fullscreen || session.snapshot().editing
          || focus && focus !== document.body && !focus.closest('[data-testid="workbook-title-row"], [data-testid="workbook-grid"]')) return;
      }
      focusSheet();
      setCommandPopover(null);
      setShowMenus(false);
    } else {
      setCommandPopover(null);
      setShowMenus(true);
      focusSheet();
    }
  };
  const runToggleMenus = () => {void toggleMenus().catch(onError);};
  // mod+S never reaches the browser ("Save page"), whatever has focus. With a modal, panel, full-screen view or the
  // finder open, or while the workspace is locked, it does nothing else.
  const saveShortcut = useRef(runSave);
  saveShortcut.current = () => {
    if (surface.modal || surface.panel || surface.fullscreen || surface.finder || root.current?.closest("[inert]")
      || document.querySelector(BLOCKING_DIALOG_SELECTOR)) return;
    runSave();
  };
  useEffect(() => {
    const handle = (event: KeyboardEvent) => {
      if (findShortcut(WINDOW_SHORTCUTS, toKeyInput(event))?.commandId !== "file-save") return;
      event.preventDefault();
      saveShortcut.current();
    };
    window.addEventListener("keydown", handle, true);
    return () => window.removeEventListener("keydown", handle, true);
  }, []);
  const liveSurface = useRef(surface); liveSurface.current = surface;
  // A pending "changed on disk" question is answered "cancel" if the workspace goes away first (a session change).
  const fileChangedAnswers = useRef(new Set<(choice: WorkbookFileChangedChoice) => void>());
  useEffect(() => () => {for (const resolve of fileChangedAnswers.current) resolve("cancel"); fileChangedAnswers.current.clear();}, []);
  function confirmFileChanged(): Promise<WorkbookFileChangedChoice> {
    if (liveSurface.current.modal || !mounted.current || !fileLink) return Promise.resolve("cancel");
    const fileName = fileLink.name;
    return new Promise(resolve => {
      const answer = (choice: WorkbookFileChangedChoice) => {fileChangedAnswers.current.delete(answer); resolve(choice);};
      fileChangedAnswers.current.add(answer);
      dispatchSurface({type: "openModal", modal: {id: "fileChanged", args: {fileName, resolve: answer}}});
    });
  }
  const chooseReopen: ChooseWorkbookReopen = prompt => {
    if (liveSurface.current.modal || !mounted.current) return Promise.resolve("cancel");
    return new Promise(resolve => dispatchSurface({type: "openModal", modal: {id: "reopenFile", args: {prompt, resolve}}}));
  };
  const openFile = useWorkbookOpenFile({openFile: (file, options) => onOpenFile?.(file, chooseReopen, options) ?? noFileOperation(), pickOpen: pickOpenFile,
    importDelimitedText: delimitedText.importFile, disabled: editing, displayLanguage, returnFocusToGrid: focusGrid,
    onDroppedPreview: (count, name) => {if (mounted.current) setDropInfo({kind: "ready", name, count, id: ++noticeIds.current});}});
  // Files dropped on the window open like Open… (the same handler), unless an edit, a focused text field (its draft
  // would commit when the open flow's dialog takes focus), a modal, a full-screen view, the command finder, a pending
  // open or import, or the host's lock (an inert root) holds the workspace.
  const fileDrop = useWorkbookFileDrop({
    canOpen: () => !!onOpenFile && openFile.enabled && !delimitedText.busy && !session.snapshot().editing && !textEntryFocused()
      && !liveSurface.current.modal && !liveSurface.current.fullscreen && !liveSurface.current.finder
      && !root.current?.closest("[inert]") && !document.querySelector(BLOCKING_DIALOG_SELECTOR),
    // Focus moves only once the drop is taken; the open flow's dialog then takes it from the grid.
    onDrop: (files, unsupported, handles) => {openFile.openDropped(files, unsupported, handles); focusGrid();},
    fileHandle: droppedFileHandle,
  });
  // One download at a time across the finder's downloads and the Save as dialog.
  const downloadActive = useRef(false), [downloading, setDownloading] = useState(false);
  const exclusiveDownload = async <T,>(task: () => Promise<T>): Promise<{done: T} | null> => {
    if (downloadActive.current) return null;
    downloadActive.current = true; setDownloading(true);
    try {return {done: await task()};}
    finally {downloadActive.current = false; if (mounted.current) setDownloading(false);}
  };
  const saveCopy = useWorkbookSaveCopy({saveCopy: async () => {await exclusiveDownload(onSaveCopy ?? noFileOperation);},
    disabled: editing || downloading, displayLanguage});
  const downloadXlsx = useWorkbookSaveCopy({saveCopy: async () => {await exclusiveDownload(onDownloadXlsx ?? noFileOperation);},
    disabled: editing || downloading, displayLanguage, noticeKey: "download-xlsx"});
  // Save as… downloads under a typed name and format; the library entry, the workbook name and the history are unchanged.
  const saveAs = {enabled: !editing, run: () => openModal({id: "saveAs"})};
  const saveAsFormats = (["xlsx", "msheet", "csv", "tsv"] as const).filter(format => format === "xlsx" ? !!onDownloadXlsx : format === "msheet" ? !!onSaveCopy : true);
  // Every format's failure reads alike in the dialog (the finder's direct CSV/TSV export keeps its own wording).
  const downloadAs = async (format: WorkbookSaveAsFormat, fileName: string): Promise<string | null | false> => {
    try {
      const outcome = await exclusiveDownload(async (): Promise<string | null | false> => {
        if (format === "msheet" && saveToNewFile) {
          // The picker starts here, before the first wait: it needs the user's click.
          const saved = await saveToNewFile(`${fileName}.msheet`);
          if (!saved) return false;
          if (!mounted.current) return null;
          const after = session.snapshot();
          if (saved.linked) {
            setSaveConfirmation({id: ++noticeIds.current, revision: after.workbook.revision, sawSaved: false, fileName: saved.fileName});
            setFileSaveFailure(undefined);
          } else setSavedCopy({id: ++noticeIds.current, fileName: saved.fileName});
          return null;
        }
        if (format === "csv" || format === "tsv") {
          if (delimitedText.exportAs(format, fileName) !== null) return t("file.saveCopyFailed");
          if (mounted.current) setFileInfo({notice: {fileName: `${fileName}.${format}`, operation: "save", diagnostics: []}, id: ++noticeIds.current});
          return null;
        }
        const download = format === "xlsx" ? onDownloadXlsx : onSaveCopy;
        if (!download) throw Error("No download for this format.");
        await download(fileName); return null;
      });
      return outcome ? outcome.done : t("file.saveCopyFailed");
    } catch {return t("file.saveCopyFailed");}
  };
  // Make a copy: one at a time; a failure is an error row worded as in the workbook library.
  const [copying, setCopying] = useState(false), [copyFailure, setCopyFailure] = useState<{text: string; id: number}>();
  const makeCopy = {enabled: canSwitchWorkbook(snapshot) && !copying, run: () => {
    if (!onMakeCopy || copying) return;
    setCopying(true); setCopyFailure(undefined);
    void (async () => {
      try {await onMakeCopy();}
      catch (failure) {if (mounted.current) setCopyFailure({text: workbookLibraryProblem(failure, t), id: ++noticeIds.current});}
      finally {if (mounted.current) setCopying(false);}
    })();
  }};
  // File > Open recent: one open at a time, through the library's Open. A conflict or a failed save of this workbook is
  // an error row worded as in the library; any other failure is the open refusal naming the workbook.
  // The ref guards the loaded rows' handlers, which may come from an earlier render.
  const [openingRecent, setOpeningRecent] = useState(false), openingRecentRef = useRef(false);
  const [recentFailure, setRecentFailure] = useState<{id: number} & ({kind: "problem"; text: string} | {kind: "refusal"; name: string; failure: unknown})>();
  const openRecent = (id: string, name: string) => {
    if (!library || openingRecentRef.current || !canSwitchWorkbook(session.snapshot())) return;
    openingRecentRef.current = true; setOpeningRecent(true); setRecentFailure(undefined);
    // The host replaces this workspace with the opened workbook's inside the same container: once that workbook's grid
    // has mounted, it takes focus, unless the user put focus somewhere meanwhile.
    const container = root.current?.parentElement ?? null;
    const focusOpenedGrid = (frames: number) => requestAnimationFrame(() => {
      const workspace = Array.from(container?.querySelectorAll<HTMLElement>('[data-testid="workbook-workspace"]') ?? []).find(element => element.dataset.workbookId === id);
      const grid = workspace?.querySelector<HTMLElement>('[data-testid="workbook-grid"]');
      if (grid) {if (document.activeElement === null || document.activeElement === document.body) grid.focus();}
      else if (frames > 0) focusOpenedGrid(frames - 1);
    });
    void (async () => {
      try {
        await library.open(id);
        if (mounted.current) focusGrid(); else focusOpenedGrid(30);
      } catch (failure) {
        if (!mounted.current) return;
        setRecentFailure(failure instanceof WorkbookLibraryConflict || failure instanceof WorkbookLibrarySaveError
          ? {kind: "problem", text: workbookLibraryProblem(failure, t), id: ++noticeIds.current} : {kind: "refusal", name, failure, id: ++noticeIds.current});
      } finally {openingRecentRef.current = false; if (mounted.current) setOpeningRecent(false);}
    })();
  };
  const menuSources = new Map<string, AppMenuItemSource>();
  // Rows are disabled whenever the host would refuse the switch (as New workbook), and while an open runs.
  if (library) menuSources.set("recent-workbooks", {
    enabled: canSwitchWorkbook(snapshot) && !openingRecent, iconId: "recent-workbook",
    emptyLabel: t("menu.noOtherWorkbooks"), failedLabel: t("menu.workbooksUnavailable"), onLoadError: onError,
    load: async () => recentWorkbookItems(await library.list(), library.activeId, t("workbook.untitled"), language, Date.now())
      .map(({entry, label, description}) => ({key: entry.id, label, description, run: () => {focusSheet(); openRecent(entry.id, label);}})),
  });
  const chart = useWorkbookChartInsertion({session, snapshot, onOutcome: outcome, onError});
  const newWorkbook = {enabled: canSwitchWorkbook(snapshot), run: () => {
    if (onNewWorkbook) void (async () => {try {await onNewWorkbook(); if (mounted.current) focusGrid();} catch (error) {onError(error); setMessage(t("file.newWorkbookFailed"));}})();
  }};
  const openPrint = () => dispatchSurface({type: "openFullscreen", fullscreen: {kind: "print"}});
  const runIfEnabled = (command: {enabled: boolean; run(): void}) => () => {if (command.enabled) command.run(); return command.enabled;};
  const openIfEnabled = (enabled: () => boolean, open: () => void) => () => {const run = enabled(); if (run) open(); return run;};
  // Insert/Delete cells: the session answers whether to run its whole-row/column option at once or ask in the dialog.
  const runCellShift = (mode: "insert" | "delete") => {
    const model = getWorkbookCellShiftDialogReadModel(session.snapshot(), mode);
    if (!model.enabled) return false;
    if (model.answer.kind === "direct") {const command = model.answer.option.command; run(() => session.execute(command));}
    else openModal({id: "cellShift", args: {mode}});
    return true;
  };
  shortcutRuns.current = {
    "insert-cells": () => runCellShift("insert"),
    "delete-cells": () => runCellShift("delete"),
    "command-finder": () => {finderButton.current?.click(); return true;},
    "formula-suggestion-sum": () => workspaceSession.current.startFormulaSuggestion("sum"),
    ...onNewWorkbook ? {"file-new-workbook": runIfEnabled(newWorkbook)} : {},
    ...onOpenFile ? {"file-open-workbook": runIfEnabled(openFile)} : {},
    ...onSaveCopy || onDownloadXlsx ? {"file-save-as": runIfEnabled(saveAs)} : {},
    print: runIfEnabled({enabled: !editing, run: openPrint}),
    "view-menus": runIfEnabled({enabled: !editing, run: runToggleMenus}),
    find: () => {dispatchSurface(surfaceOpens.findShortcut("find")); return true;},
    replace: () => {dispatchSurface(surfaceOpens.findShortcut("replace")); return true;},
    "go-to": () => {dispatchSurface(surfaceOpens.goToShortcut()); return true;},
    "insert-hyperlink": openIfEnabled(() => getWorkbookHyperlinkReadModel(session.snapshot()).enabled, () => openModal({id: "hyperlink"})),
    "create-table": openIfEnabled(() => getWorkbookCreateTableReadModel(session.snapshot()).enabled, () => openModal({id: "createTable"})),
  };
  const activeTable = getWorkbookToolbarTableReadModel(snapshot).activeTable, outlineAxes = getWorkbookOutlineReadModel(snapshot).axes;
  // An outline popover exists only while its axis has groups (ungrouping the last one closes it).
  const outlinedAxes = outlineAxes.filter(axis => axis.groups.length > 0).map(axis => axis.axis);
  if (commandPopover?.kind === "outline" && !outlinedAxes.includes(commandPopover.axis)) setCommandPopover(null);
  const closeCommandPopover = useCallback(() => setCommandPopover(null), []);
  // Placement resolves the trigger against the current layout because closing the menu can replace More.
  const openCommandPopover = (next: CommandPopover, category: "format" | "data", owner?: string) => {
    commandPopoverOrigin.current = {category, owner};
    setCommandPopover(next);
  };
  const tableOptions = getWorkbookToolbarTableReadModel(snapshot), formatting = getWorkbookToolbarFormattingReadModel(snapshot);
  const hostCommands: WorkbookFinderHostCommand[] = [];
  const checkedHostCommands: Partial<Record<string, boolean>> = {
    "view-menus": showMenus, "view-formula-bar": showFormulaBar, "view-formulas": viewModel.showFormulas, "view-headings": viewModel.showHeadings,
    "conditional-formatting": panel?.kind === "conditionalFormat",
    "split-horizontally": viewModel.splitPreference.horizontalRatio !== null, "split-vertically": viewModel.splitPreference.verticalRatio !== null,
    "view-normal": viewModel.worksheetViewMode === "normal", "view-page-layout": viewModel.worksheetViewMode === "page-layout",
    "view-page-break-preview": viewModel.worksheetViewMode === "page-break-preview",
  };
  {
    const add = (id: string, category: "file" | "edit" | "format" | "insert" | "data" | "view" | "tools", label: UiMessageKey,
      enabled: boolean, handler: () => void | Promise<void>, disabledReason?: UiMessageKey, hint?: string) => {
      const checked = checkedHostCommands[id];
      const radioGroup = ["view-normal", "view-page-layout", "view-page-break-preview"].includes(id) ? "worksheet-view-mode" : undefined;
      hostCommands.push({id, checked, radioGroup, categoryLabel: t(category === "tools" ? "commandFinder.category.tools" : `menu.${category}`), label: t(label), enabled, run: handler,
        keywords: getWorkbookCommandFinderKeywords(id), ...(!enabled && disabledReason ? {disabledReason: t(disabledReason)} : {}), ...(hint ? {hint} : {})});
    };
    const editable = !snapshot.editing;
    // A session-supplied disabled reason, as the message its command shows.
    const reasonKey = (id: string, reason: string | null | undefined) => reason ? getWorkbookDisabledReasonKey(id, reason) : undefined;
    add("command-finder", "tools", "commandFinder.open", true, () => {
      // Reopen after the selection closes the finder so its query and focus reset.
      requestAnimationFrame(() => {if (root.current && workspaceSession.current === session) dispatchSurface({type: "openFinder"});});
    });
    if (onNewWorkbook) add("file-new-workbook", "file", "file.newWorkbook", newWorkbook.enabled, newWorkbook.run);
    if (library) add("file-workbooks", "file", "library.title", editable, () => openModal({id: "library"}));
    if (onOpenFile) add("file-open-workbook", "file", "file.openWorkbook", openFile.enabled, openFile.run);
    if (onSave) add("file-save", "file", "file.save", true, runSave, undefined, fileLink ? t("file.saveHint", {fileName: fileLink.name}) : undefined);
    if (onSaveCopy || onDownloadXlsx) add("file-save-as", "file", "file.saveAs", saveAs.enabled, saveAs.run);
    if (onMakeCopy) add("file-make-copy", "file", "file.makeCopy", makeCopy.enabled, makeCopy.run);
    if (versionHistory) add("file-version-history", "file", "file.versionHistory", canSwitchWorkbook(snapshot) && !copying, () => openModal({id: "versionHistory"}));
    if (onSaveCopy) add("file-save-copy", "file", "file.saveCopy", saveCopy.enabled, saveCopy.run);
    if (onDownloadXlsx) add("file-download-xlsx", "file", "file.downloadXlsx", downloadXlsx.enabled, downloadXlsx.run);
    for (const command of delimitedText.commands) {
      const isExport = command.id !== "file-import-delimited", enabled = command.enabled && !(isExport && downloading);
      add(command.id, "file", command.id === "file-import-delimited" ? "toolbar.importDelimitedText"
        : command.id === "file-export-csv" ? "toolbar.exportCsv" : "toolbar.exportTsv", enabled, () => {if (!isExport || !downloadActive.current) command.run();});
    }
    add("print", "file", "print.command", editable, openPrint);
    if (onDisplayLanguageChange) add("settings", "file", "toolbar.settings", true, () => openModal({id: "settings"}));
    // Menu and finder entries open these surfaces as the former toolbar buttons did (Find/Replace close Go To, and Go To
    // closes the Find card).
    add("find", "edit", "find.title", editable, () => dispatchSurface(surfaceOpens.findButton("find")));
    add("replace", "edit", "find.replaceTitle", editable, () => dispatchSurface(surfaceOpens.findButton("replace")));
    add("go-to", "edit", "goTo.title", editable, () => dispatchSurface(surfaceOpens.goToButton()));
    add("fill-series", "edit", "fill.series", model.series.enabled, () => openModal({id: "series"}), reasonKey("fill-series", model.series.disabledReason));
    for (const mode of ["insert", "delete"] as const) add(`${mode}-cells`, mode === "insert" ? "insert" : "edit",
      mode === "insert" ? "cellShift.insertCells" : "cellShift.deleteCells", getWorkbookCellShiftDialogReadModel(snapshot, mode).enabled, () => {runCellShift(mode);});
    const pasteSpecial = getWorkbookPasteSpecialReadModel(snapshot);
    add("paste-special", "edit", "pasteSpecial.title", pasteSpecial.enabled, () => openModal({id: "pasteSpecial"}),
      reasonKey("paste-special", pasteSpecial.disabledReason));
    add("create-table", "insert", "createTable.title", getWorkbookCreateTableReadModel(snapshot).enabled, () => openModal({id: "createTable"}));
    const protection = getWorkbookProtectionReadModel(snapshot);
    add(protection.protected?"unprotect-sheet":"protect-sheet","tools",protection.protected?"protection.unprotect":"protection.protect",protection.canOpen,()=>openModal({id: "protection", args: {mode: "sheet"}}));
    add("cell-locking","format","protection.cells",protection.canOpen,()=>openModal({id: "protection", args: {mode: "cells"}}));
    const note = getWorkbookNoteReadModel(snapshot);
    for (const item of note.options) if (item.effect) hostCommands.push({id:item.id,categoryLabel:t("menu.insert"),
      label:t(item.id as UiMessageKey)+(note.reason === "threaded" ? ` — ${t("note.threaded")}` : ""),enabled:item.enabled,run:()=>openModal({id: "note", args: {mode: item.effect!.mode}})});
    add("insert-hyperlink", "insert", "hyperlink.insert", getWorkbookHyperlinkReadModel(snapshot).enabled, () => openModal({id: "hyperlink"}));
    // Inserting a chart opens its editor, and creating a PivotTable its field list: load the panel alongside the command.
    add("insert-chart", "insert", "toolbar.insertChart", chart.enabled, () => {preloadSurface(WorkbookChartEditorPanel); return chart.run();});
    add("insert-pivot-table", "insert", "toolbar.insertPivotTable", canInsertWorkbookPivot(snapshot),
      () => {preloadSurface(WorkbookPivotTablePanel); openModal({id: "pivotCreation"});});
    add("conditional-formatting", "format", "toolbar.conditionalFormatting", editable,
      () => dispatchSurface({type: "toggleConditionalFormat", capture: captureWorkbookConditionalFormatTarget(session.snapshot())}));
    add("border-style-options", "format", "menu.borderOptions", getWorkbookToolbarBordersReadModel(snapshot).enabled,
      () => openCommandPopover({kind: "borderStyle"}, "format", "workbook-toolbar-borders"));
    add("text-style-options", "format", "menu.textStyleOptions", formatting.enabled,
      () => openCommandPopover({kind: "textStyle"}, "format", "workbook-font-color-pickers"));
    add("duplicate-object", "edit", "object.duplicate", !!objectDuplication?.command, () => {
      const command = getWorkbookObjectDuplicationReadModel(session.snapshot())?.command; if (command) run(() => session.execute(command));
    }, reasonKey("duplicate-object", getWorkbookObjectDuplicationDisabledReason(snapshot)));
    add("remove-duplicates", "data", "toolbar.removeDuplicates", editable, () => openModal({id: "removeDuplicates"}));
    add("text-to-columns", "data", "textToColumns.title", getWorkbookTextToColumnsAvailability(snapshot), () => openModal({id: "textToColumns"}),
      reasonKey("text-to-columns", getWorkbookTextToColumnsDisabledReason(snapshot)));
    add("named-range-manager", "data", "namedRanges.title", editable, openNamedRanges);
    add("data-validation", "data", "dataValidation.title", getWorkbookDataValidationReadModel(snapshot).enabled, openDataValidation);
    add("table-options", "data", "menu.tableOptions", editable && tableOptions.enabled && !!activeTable,
      () => {if (activeTable) dispatchSurface({type: "openTableDesign", tableId: activeTable.id});});
    for (const axis of outlineAxes) add(axis.axis === "row" ? "outline-rows" : "outline-columns", "data", axis.axis === "row" ? "menu.rowOutline" : "menu.columnOutline",
      axis.groups.length > 0 && axis.levels.some(level => level.enabled), () => openCommandPopover({kind: "outline", axis: axis.axis}, "data"));
    add("pivot-field-list", "data", "pivotTable.fieldListTitle", !!selectedPivotId, () => {if (selectedPivotId) dispatchSurface({type: "openPivotFields", pivotId: selectedPivotId});});
    const zoom = getWorkbookToolbarSheetViewReadModel(snapshot).zoom;
    for (const [id, label, command] of [["zoom-in", "status.zoomIn", zoom.zoomIn], ["zoom-out", "status.zoomOut", zoom.zoomOut],
      ["zoom-reset", "status.resetZoom", zoom.reset]] as const) add(id, "view", label, command !== null,
        () => {if (command) run(() => session.execute(command));});
    for (const mode of ["normal", "page-layout", "page-break-preview"] as const) add(`view-${mode}`, "view",
      mode === "normal" ? "view.normal" : mode === "page-layout" ? "view.pageLayout" : "view.pageBreakPreview", true, () => {view.setWorksheetViewMode(mode);});
    add("view-menus", "view", "view.menus", editable, toggleMenus);
    add("view-formula-bar", "view", "view.formulaBar", editable, () => setShowFormulaBar(!showFormulaBar));
    add("view-formulas", "view", "view.formulas", editable, () => {view.setShowFormulas(!view.snapshot().showFormulas);});
    add("view-headings", "view", "view.headings", editable, () => {view.setShowHeadings(!view.snapshot().showHeadings);});
    for (const axis of ["horizontal", "vertical"] as const) add(axis === "horizontal" ? "split-horizontally" : "split-vertically", "view",
      axis === "horizontal" ? "view.splitHorizontally" : "view.splitVertically", getWorkbookToolbarSheetViewReadModel(snapshot).split.enabled,
      async () => {if (await toggleWorkbookSplit(session, view, axis, () => root.current !== null && workspaceSession.current === session, outcome)) focusSheet();});
    add("remove-split-panes", "view", "view.removeSplit", viewModel.splitPreference.horizontalRatio !== null || viewModel.splitPreference.verticalRatio !== null,
      () => {view.removeSplit(session.snapshot().activeSheetId);});
  }
  // Toolbar buttons for menu commands run the menu's own host command or session command (docs/ui-shell.md, "Ownership").
  const hostButton = (id: string, label: UiMessageKey, icon: ReactNode) => {
    const command = hostCommands.find(item => item.id === id);
    return command ? <ToolButton commandId={id} title={t(label)} shortcut={getWorkbookShortcutLabel(id)} disabled={!command.enabled} onClick={() => {
      focusSheet();
      try {void Promise.resolve(command.run()).catch(onError);} catch (error) {onError(error);}
    }}>{icon}</ToolButton> : null;
  };
  const filter = getWorkbookToolbarFilterReadModel(snapshot).primary, filterId = filter.active ? "clear-filter" : "create-filter";
  const insertTools = <>
    {hostButton("insert-hyperlink", "toolbar.insertLink", <LinkIcon />)}
    {hostButton("insert-chart", "toolbar.insertChart", <ChartIcon />)}
    {/* One toggle chord for both states (Excel's Ctrl+Shift+L), bound as create-filter. */}
    <ToolButton testId="workbook-toolbar-filter" commandId={filterId} title={t(filter.active ? "contextMenu.clearFilter" : "contextMenu.createFilter")}
      shortcut={getWorkbookShortcutLabel("create-filter")}
      active={filter.active} disabled={!filter.enabled} description={filter.disabledReason ? t(getWorkbookDisabledReasonKey(filterId, filter.disabledReason)) : undefined}
      onClick={() => {const command = getWorkbookToolbarFilterReadModel(session.snapshot()).primary.command; if (command) run(() => session.execute(command));}}><FilterIcon /></ToolButton>
  </>;
  // The message area's notices; it shows the highest-priority one (message-area.ts).
  // Dismissing any of them returns focus to the grid (WorkbookMessageArea `returnFocus`).
  const messageItems: MessageAreaItem[] = [];
  const menusEnabled = !editing;
  const hiddenSaveWarning = !showMenus && persistenceState && persistenceState !== "idle"
    && (persistenceState === "error" || fileLink && !fileLink.upToDate)
    ? workbookSaveStateText(persistenceState, fileLink, t, getWorkbookShortcutLabel("file-save")) : null;
  if (saveFailureShown) messageItems.push({id: "save-failure", tier: "saveFailure", render: () =>
    <MessageBanner tone="danger" testId="workbook-save-failure" actions={onRetrySave
      ? <Button size="sm" disabled={persistenceState === "saving"} onClick={onRetrySave}>{t("workbook.retrySave")}</Button> : undefined}>
      {t("feedback.saveFailed")}
    </MessageBanner>});
  if (fileSaveFailure) messageItems.push({id: `file-save-failure:${fileSaveFailure.id}`, tier: "warning", render: () =>
    <WorkbookMessageBanner tone="warning" testId="workbook-file-save-failure" name={fileSaveFailure.fileName} displayLanguage={displayLanguage}
      message={fileName => {
        const reason = fileSaveFailure.reason;
        if (reason === "browserSave") return t("feedback.fileSaveFailedUnsaved", {fileName});
        if (reason === "conflict") return t("feedback.fileSaveConflict", {fileName});
        // Another tab linked the workbook to another file (named here); Retry saves to it.
        if (reason === "relinked") return t("feedback.fileRelinked", {fileName});
        // The second sentence follows the browser copy's actual state: a failed browser save is never called saved.
        return t(persistenceState === "error" ? "feedback.fileSaveFailedBrowserError" : "feedback.fileSaveFailed",
          {fileName, reason: t(`fileSave.reason.${reason}`)});
      }}
      onDismiss={() => setFileSaveFailure(undefined)} actions={<>
        {/* Another tab saved or deleted the workbook: retrying from this tab can never succeed. */}
        {fileSaveFailure.reason === "conflict" ? null : <Button size="sm" variant="primary" onClick={runSave}>{t("fileSave.retry")}</Button>}
        <Button size="sm" disabled={!saveAs.enabled} onClick={saveAs.run}>{t("fileSave.saveAs")}</Button>
        {/* A moved or deleted file: keep working in this browser without it. */}
        {fileSaveFailure.reason === "notFound" && onUnlinkFile ? <Button size="sm" onClick={() => {
          void onUnlinkFile().then(() => {if (mounted.current) setFileSaveFailure(undefined);}, onError);
        }}>{t("fileSave.unlink")}</Button> : null}
      </>} />});
  if (relinkFailure) messageItems.push({id: `relink-failure:${relinkFailure.id}`, tier: "warning", render: () =>
    <WorkbookMessageBanner tone="warning" testId="workbook-relink-failure" name={relinkFailure.fileName} displayLanguage={displayLanguage}
      message={fileName => relinkFailure.target === null ? t("feedback.relinkFailedUnlinked", {fileName})
        : t("feedback.relinkFailed", {fileName, target: relinkFailure.target})} onDismiss={() => setRelinkFailure(undefined)} />});
  // The answer to Save as: shown at once, also over a save failure (the copy may be the user's only rescue).
  if (savedCopy) messageItems.push({id: `saved-copy:${savedCopy.id}`, tier: "confirmation", render: () =>
    <WorkbookMessageBanner tone="info" role="status" testId="workbook-file-saved-copy" name={savedCopy.fileName} displayLanguage={displayLanguage}
      message={fileName => t("feedback.savedCopyToFile", {fileName})} onDismiss={() => setSavedCopy(undefined)} />});
  if (replacementFailure !== undefined) messageItems.push({id: `replacement-error:${replacementFailure}`, tier: "error", render: () =>
    <MessageBanner tone="danger" testId="workbook-replacement-error" dismissLabel={t("feedback.dismiss")} onDismiss={() => setReplacementFailure(undefined)}>{t("fileReopen.removeFailed")}</MessageBanner>});
  if (copyFailure) messageItems.push({id: `make-copy-error:${copyFailure.id}`, tier: "error", render: () =>
    <MessageBanner tone="danger" testId="workbook-make-copy-error" dismissLabel={t("feedback.dismiss")} onDismiss={() => setCopyFailure(undefined)}>{copyFailure.text}</MessageBanner>});
  if (recentFailure?.kind === "problem") messageItems.push({id: `open-recent-error:${recentFailure.id}`, tier: "error", render: () =>
    <MessageBanner tone="danger" testId="workbook-open-recent-error" dismissLabel={t("feedback.dismiss")} onDismiss={() => setRecentFailure(undefined)}>{recentFailure.text}</MessageBanner>});
  if (recentFailure?.kind === "refusal") messageItems.push({id: `open-recent-refusal:${recentFailure.id}`, tier: "error", render: () =>
    <WorkbookMessageBanner tone="danger" testId="workbook-open-recent-refusal" name={recentFailure.name} displayLanguage={displayLanguage}
      message={name => t("file.openRefusal", {name, reason: workbookOpenRefusalReason(recentFailure.failure, t)})} onDismiss={() => setRecentFailure(undefined)} />});
  if (message) messageItems.push({id: `operation-error:${message.id}`, tier: "error", render: () =>
    <MessageBanner tone="danger" testId="workbook-operation-error" dismissLabel={t("feedback.dismiss")} onDismiss={() => setMessage(undefined)}>{message.text}</MessageBanner>});
  for (const notice of [onOpenFile ? openFile.notice : null, saveCopy.notice, downloadXlsx.notice, delimitedText.notice]) if (notice) messageItems.push(notice);
  if (snapshot.validationFeedback) messageItems.push({id: `validation:${snapshot.validationFeedback.id}`, tier: "validation", render: () =>
    <WorkbookValidationFeedback session={session} displayLanguage={displayLanguage} />});
  if (openCancelled !== undefined) messageItems.push({id: `open-cancelled:${openCancelled}`, tier: "info", render: () =>
    <MessageBanner tone="info" role="status" testId="workbook-open-cancelled" dismissLabel={t("feedback.dismiss")}
      onDismiss={() => setOpenCancelled(undefined)}>{t("fileOpen.cancelled")}</MessageBanner>});
  if (saveConfirmation) messageItems.push({id: `save-confirmation:${saveConfirmation.id}`, tier: "confirmation", render: () =>
    <MessageBanner tone="info" role="status" testId="workbook-save-confirmation" dismissLabel={t("feedback.dismiss")}
      onDismiss={() => setSaveConfirmation(undefined)}>{saveConfirmation.fileName === undefined ? t("feedback.savedInBrowser")
        : t("feedback.savedToFile", {fileName: saveConfirmation.fileName})}</MessageBanner>});
  if (fileInfo) messageItems.push({id: `file-info:${fileInfo.id}`, tier: "info", render: () =>
    <MessageBanner tone="info" role="status" testId={fileInfo.notice.operation === "open" ? "workbook-file-opened"
      : fileInfo.notice.operation === "copy" ? "workbook-copy-made" : fileInfo.notice.operation === "restore" ? "workbook-version-restored" : "workbook-file-downloaded"}
      dismissLabel={t("feedback.dismiss")} onDismiss={() => setFileInfo(undefined)}>
      {t(fileInfo.notice.operation === "open" ? "feedback.openedBrowserCopy" : fileInfo.notice.operation === "copy" ? "feedback.madeCopy"
        : fileInfo.notice.operation === "restore" ? "feedback.versionRestored" : "feedback.downloaded",
        {name: fileInfo.notice.fileName, fileName: fileInfo.notice.fileName, date: fileInfo.notice.fileName})}
      {fileInfo.notice.operation === "open" && (fileInfo.notice.droppedFiles ?? 0) > 1
        ? <> <span data-testid="workbook-drop-info">{droppedFilesMessage(t, language, "opened", fileInfo.notice.fileName, fileInfo.notice.droppedFiles ?? 0)}</span></> : null}
    </MessageBanner>});
  if (dropInfo) messageItems.push({id: `drop-info:${dropInfo.id}`, tier: "info", render: () =>
    <MessageBanner tone="info" role="status" testId="workbook-drop-info" dismissLabel={t("feedback.dismiss")}
      onDismiss={() => setDropInfo(undefined)}>{droppedFilesMessage(t, language, dropInfo.kind, dropInfo.name, dropInfo.count)}</MessageBanner>});
  if (otherTabWarning) messageItems.push({id: `other-tab:${otherTabWarning.id}`, tier: "warning", render: () =>
    <MessageBanner tone="warning" role="status" testId="workbook-other-tab-warning" dismissLabel={t("feedback.dismiss")}
      onDismiss={() => otherTabWarning.onDismiss()}>{t("feedback.openInAnotherTab")}</MessageBanner>});
  if (historyWarning) messageItems.push({id: `history:${historyWarning.id}`, tier: "warning", render: () =>
    <MessageBanner tone="warning" role="status" testId="workbook-history-warning" dismissLabel={t("feedback.dismiss")}
      onDismiss={() => historyWarning.onDismiss()}>{t("feedback.versionNotKept")}</MessageBanner>});
  if (fileWarnings) messageItems.push({id: `file-warnings:${fileWarnings.id}`, tier: "warning", render: () =>
    <WorkbookFileWarnings notice={fileWarnings.notice} displayLanguage={displayLanguage} onDismiss={() => setFileWarnings(undefined)} />});
  if (unopenableNotice) messageItems.push({id: `unopenable:${unopenableNotice.name ?? ""}:${unopenableNotice.reason}`, tier: "warning", render: () =>
    <WorkbookMessageBanner testId="unopenable-workbook-notice" name={unopenableNotice.name}
      message={name => t(unopenableNotice.name ? "recovery.unopenable" : "recovery.unopenableUntitled", {name, reason: unopenableNotice.reason, path: `${t("menu.file")} > ${t("library.title")}`})}
      displayLanguage={displayLanguage} onDismiss={() => unopenableNotice.onDismiss()}
      actions={unopenableNotice.onDownload ? <Button size="sm" onClick={unopenableNotice.onDownload}>{t("recovery.download")}</Button> : undefined} />});
  if (panelNotice) messageItems.push({id: `panel-notice:${panelNotice.id}`, tier: "warning", render: () =>
    <MessageBanner tone="warning" role="status" testId="inspector-notice" dismissLabel={t("feedback.dismiss")} onDismiss={() => setPanelNotice(undefined)}>{panelNotice.text}</MessageBanner>});
  const sheetFeedback = snapshot.sheetCommandFeedback;
  if (sheetFeedback && sheetFeedbackSeen.session === session && sheetFeedback.id > sheetFeedbackSeen.id) messageItems.push({id: `sheet-feedback:${sheetFeedback.id}`, tier: "info", render: () =>
    <MessageBanner tone="info" role="status" testId="workbook-sheet-feedback" dismissLabel={t("feedback.dismiss")}
      onDismiss={() => setSheetFeedbackSeen({session, id: sheetFeedback.id})}>{getWorkbookSheetFeedbackText(sheetFeedback, t)}</MessageBanner>});
  return <UiLanguageProvider displayLanguage={displayLanguage}><SurfaceModalHostProvider value={modalHost}><ModalPickSurface.Provider value={gridHost}><div ref={root} className="msheet-app-shell flex h-full min-h-0 flex-col overflow-hidden bg-surface" data-testid="workbook-workspace" data-workbook-id={workbookId}
    onKeyDownCapture={event => {
      if (blocksWorkspaceShortcuts(surface) || event.defaultPrevented) return;
      const binding = findShortcut(CAPTURE_SHORTCUTS, toKeyInput(event.nativeEvent));
      const target = event.target;
      if (!binding || target instanceof Element && target.closest(`input, textarea, select, [contenteditable="true"], ${DIALOG_SURFACE_SELECTOR}`)) return;
      if (shortcutRuns.current[binding.commandId]?.()) {event.preventDefault(); event.stopPropagation();}
    }}>
    {/* The title and menu row (hideable, View > Menus); the finder stays mounted and places its menu bar there. */}
    <WorkbookCommandFinder onEditColorTheme={() => openModal({id: "colorTheme"})} session={session} controller={controller} open={surface.finder} onClose={() => dispatchSurface({type: "closeFinder"})}
      hostCommands={hostCommands} menuSources={menuSources} displayLanguage={displayLanguage} onOutcome={outcome} onError={onError} returnFocusToSheet={focusSheet}
      renderMenuBar={menuBar => showMenus ? <WorkbookIdentityHeader session={session} workbookName={workbookName} displayLanguage={displayLanguage} onError={onError}
        onRetrySave={saveFailureShown && visibleNotice !== "save-failure" ? onRetrySave : undefined} nameDraft={nameDraft}
        persistenceState={persistenceState} fileLink={fileLink} menuBar={menuBar} onHideMenus={runToggleMenus} hideMenusDisabled={!menusEnabled} /> : null} />
    <WorkbookFormattingToolbar session={session} displayLanguage={displayLanguage} onOutcome={outcome} onError={onError} returnFocusToGrid={focusGrid}
      onOpenConditionalFormat={() => {dispatchSurface({type: "openConditionalFormat", capture: captureWorkbookConditionalFormatTarget(session.snapshot())}); focusGrid();}}
      insertTools={insertTools}
      trailing={<>{hostButton("find", "toolbar.find", <SearchIcon />)}<ToolButton testId="workbook-command-finder-open" buttonRef={finderButton} title={t("commandFinder.open")} onClick={() => dispatchSurface({type: "openFinder"})}><CommandFinderIcon /></ToolButton>
        {showMenus ? null : <>
          {/* With the menus hidden, a failed save or a linked file that is behind stays visible here (the save failure
              banner keeps its Retry); it shows the menus, where the save state explains itself. */}
          {hiddenSaveWarning ? <ToolButton testId="workbook-save-warning" title={hiddenSaveWarning.text} description={hiddenSaveWarning.detail}
            onClick={runToggleMenus}><span className={persistenceState === "error" ? "text-danger" : "text-warning"}><WarningIcon /></span></ToolButton> : null}
          <ToolButton testId="workbook-show-menus" commandId="view-menus" title={t("view.showMenus")} shortcut={getWorkbookShortcutLabel("view-menus")}
            disabled={!menusEnabled} onClick={runToggleMenus}><ChevronDownIcon /></ToolButton>
        </>}</>}
      leading={<>
        <ToolButton title={t("toolbar.undo")} shortcut={getWorkbookShortcutLabel("undo")} disabled={snapshot.history.undoDepth === 0} onClick={() => run(() => controller.dispatch({kind: "undo"}))}><UndoIcon /></ToolButton>
        <ToolButton title={t("toolbar.redo")} shortcut={getWorkbookShortcutLabel("redo")} disabled={snapshot.history.redoDepth === 0} onClick={() => run(() => controller.dispatch({kind: "redo"}))}><RedoIcon /></ToolButton>
        <Separator />
        <ToolbarAdaptiveGroup priority="compact">
          <ToolButton title={t("toolbar.copy")} disabled={!!snapshot.editing} onClick={() => clipboard("copy")}><CopyIcon /></ToolButton>
          <ToolButton title={t("toolbar.cut")} disabled={!!snapshot.editing} onClick={() => clipboard("cut")}><CutIcon /></ToolButton>
          <ToolButton testId="workbook-format-painter" title={t("toolbar.formatPainter")} active={painter.active} disabled={!painter.enabled} onClick={() => {
            try {outcome(controller.startFormatPainting()); focusGrid();} catch (error) {onError(error);}
          }}><FormatPainterIcon /></ToolButton>
          <ToolButton title={t("toolbar.paste")} disabled={!!snapshot.editing} onClick={() => clipboard("paste")}><PasteIcon /></ToolButton>
        </ToolbarAdaptiveGroup>
        {snapshot.pendingCommandCount > 0 ? <ToolButton testId="workbook-cancel-calculation" title={t("workbook.cancelCalculation")} onClick={() => session.cancelPendingCommands()}><CloseIcon /></ToolButton> : null}
        <Separator />
      </>} />
    {onOpenFile ? openFile.view : null}{saveCopy.view}{downloadXlsx.view}
    {fileDrop.shown ? <DropOverlay testId="workbook-drop-overlay" title={t("fileDrop.title")} hint={t("fileDrop.types")} /> : null}
    <WorkbookDelimitedTextControlsView controls={delimitedText} displayLanguage={displayLanguage} />
    <WorkbookBorderStylePopover session={session} displayLanguage={displayLanguage} onError={onError} open={commandPopover?.kind === "borderStyle"}
      anchorRef={commandPopoverAnchor} onClose={closeCommandPopover} onReturnFocus={focusGrid} />
    <WorkbookTextStylePopover session={session} displayLanguage={displayLanguage} onOutcome={outcome} onError={onError} returnFocusToGrid={focusGrid}
      open={commandPopover?.kind === "textStyle"} anchorRef={commandPopoverAnchor} onClose={closeCommandPopover} />
    {outlinedAxes.map(axis => <WorkbookOutlinePopover key={axis} session={session} axis={axis} displayLanguage={displayLanguage} onOutcome={outcome}
      onError={onError} returnFocusToGrid={focusGrid} open={commandPopover?.kind === "outline" && commandPopover.axis === axis}
      anchorRef={commandPopoverAnchor} onClose={closeCommandPopover} testId={`workbook-outline-popover-${axis}-panel`} />)}
    {showFormulaBar ? <WorkbookFormulaBar session={session} controller={controller} displayLanguage={displayLanguage} onOutcome={outcome} onError={onError}
      onFocusChange={setFormulaBarFocused} returnFocusToGrid={focusGrid} /> : null}
    <div className="flex min-h-0 flex-1">
    {/* The message area floats over the grid's top edge, Sheets-like (owner 2026-10-23): the grid never moves. Only the
        banner itself takes pointer events. */}
    <div className="relative flex min-h-0 min-w-0 flex-1" data-testid="workbook-grid-region">
    <div data-testid="workbook-message-layer" style={{position: "absolute"}}
      className="pointer-events-none inset-x-0 top-1 z-(--layer-floating) flex justify-center px-4">
      <div className="pointer-events-auto w-full max-w-[640px] empty:hidden overflow-hidden rounded-popover border border-border shadow-popover">
        <WorkbookMessageArea items={messageItems} displayLanguage={displayLanguage} returnFocus={focusGrid} onVisibleChange={setVisibleNotice} />
      </div>
    </div>
    <div ref={gridHost} className="min-h-0 flex-1 overflow-hidden" data-testid="workbook-grid-host">
      <WorkbookGrid position={position} editorFocus={!showFormulaBar || !formulaBarFocused} session={session} controller={controller} viewport={gridViewport} options={viewModel.options} view={view} displayLanguage={displayLanguage} onOutcome={outcome} onError={onError}
        onOpenDataValidation={openDataValidation} />
    </div>
    </div>
    {panel ? <InspectorRailView kind={panel.kind} collapsed={panel.collapsed} onCollapsedChange={collapsed => dispatchSurface({type: "setPanelCollapsed", collapsed})} displayLanguage={displayLanguage}>
      <CommitFieldScopeProvider value={panelScope}>
      <div className="relative h-full w-full" onKeyDown={handlePanelKeyDown}
        data-testid={panel.kind === "conditionalFormat" ? "workbook-conditional-format-panel" : panel.kind === "chart" ? "workbook-chart-editor-panel"
          : panel.kind === "dataValidation" ? "workbook-data-validation-panel" : panel.kind === "namedRanges" ? "workbook-named-range-panel" : undefined}>
      {panel.kind === "conditionalFormat" ? <LazySurfaceBoundary key={panel.kind} kind="panel" title={t("conditionalFormat.title")} onCollapse={collapseInspector}
        onClose={() => {dispatchSurface({type: "closePanel", kind: "conditionalFormat"}); focusGrid();}}>
        <WorkbookConditionalFormatPanel.Component session={session} capture={panel.capture} displayLanguage={displayLanguage}
        onClose={() => {dispatchSurface({type: "closePanel", kind: "conditionalFormat"}); focusGrid();}} onTargetLost={() => panelTargetLost("conditionalFormat")}
        onCollapse={collapseInspector} onError={onError} /></LazySurfaceBoundary>
      : panel.kind === "dataValidation" ? <LazySurfaceBoundary key={panel.targetId} kind="panel" title={t("dataValidation.title")} onCollapse={collapseInspector}
        onClose={() => {dispatchSurface({type: "closePanel", kind: "dataValidation", discard: true}); focusGrid();}}>
        <dataValidationPanel.Component session={session}
        capture={panel.targetId ? dataValidationCaptures.current.get(panel.targetId)?.tracker : undefined} displayLanguage={displayLanguage}
        onClose={() => {dispatchSurface({type: "closePanel", kind: "dataValidation"}); focusGrid();}}
        onCancel={() => {dispatchSurface({type: "closePanel", kind: "dataValidation", discard: true}); focusGrid();}}
        onCollapse={collapseInspector} returnFocusToGrid={focusGrid}
        onNotice={text => setPanelNotice({text, id: ++noticeIds.current})} /></LazySurfaceBoundary>
      : panel.kind === "namedRanges" ? <LazySurfaceBoundary key={panel.kind} kind="panel" title={t("namedRanges.title")} onCollapse={collapseInspector}
        onClose={() => {dispatchSurface({type: "closePanel", kind: "namedRanges", discard: true}); focusGrid();}}>
        <namedRangePanel.Component session={session} capture={namedRangeCapture}
        displayLanguage={displayLanguage} onClose={() => {dispatchSurface({type: "closePanel", kind: "namedRanges"}); focusGrid();}}
        onCancel={() => {dispatchSurface({type: "closePanel", kind: "namedRanges", discard: true}); focusGrid();}}
        onCollapse={collapseInspector} returnFocusToGrid={focusGrid}
        onNotice={text => setPanelNotice({text, id: ++noticeIds.current})} /></LazySurfaceBoundary>
      : panel.kind === "slicer" && panel.targetId ? <LazySurfaceBoundary key={panel.kind} resetKey={panel.targetId} kind="panel" title={t("slicer.reportConnections")}
        onCollapse={collapseInspector} onClose={() => {dispatchSurface({type: "closePanel", kind: "slicer"}); focusGrid();}}>
        <WorkbookSlicerEditorPanel.Component session={session} objectId={panel.targetId} displayLanguage={displayLanguage}
        onClose={() => {dispatchSurface({type: "closePanel", kind: "slicer"}); focusGrid();}} onTargetLost={() => panelTargetLost("slicer")}
        onCollapse={collapseInspector} /></LazySurfaceBoundary>
      : panel.kind === "pivotTable" && panel.targetId ? <LazySurfaceBoundary key={panel.kind} resetKey={panel.targetId} kind="panel" title={t("pivotTable.fieldListTitle")}
        onCollapse={collapseInspector} onClose={() => {dispatchSurface({type: "closePanel", kind: "pivotTable"}); focusGrid();}}>
        <WorkbookPivotTablePanel.Component session={session} pivotId={panel.targetId} displayLanguage={displayLanguage}
        onClose={() => {dispatchSurface({type: "closePanel", kind: "pivotTable"}); focusGrid();}} onTargetLost={() => panelTargetLost("pivotTable")}
        onCollapse={collapseInspector} onNotice={text => setPanelNotice({text, id: ++noticeIds.current})} /></LazySurfaceBoundary>
      : panel.kind === "chart" && panel.targetId ? <LazySurfaceBoundary key={panel.kind} resetKey={panel.targetId} kind="panel" title={t("chartEditor.title")}
        onCollapse={collapseInspector} onClose={() => dispatchSurface({type: "closePanel", kind: "chart"})}>
        <WorkbookChartEditorPanel.Component session={session} objectId={panel.targetId} displayLanguage={displayLanguage}
        onClose={() => dispatchSurface({type: "closePanel", kind: "chart"})} onTargetLost={() => panelTargetLost("chart")}
        onCollapse={collapseInspector} returnFocusToGrid={focusGrid} /></LazySurfaceBoundary>
      : panel.kind === "table" && panel.targetId ? <LazySurfaceBoundary key={panel.kind} resetKey={panel.targetId} kind="panel" title={t("tableDesign.title")}
        onCollapse={collapseInspector} onClose={() => {dispatchSurface({type: "closePanel", kind: "table"}); focusGrid();}}>
        <WorkbookTableDesignPanel.Component session={session} tableId={panel.targetId} displayLanguage={displayLanguage}
        onClose={() => {dispatchSurface({type: "closePanel", kind: "table"}); focusGrid();}} onTargetLost={() => panelTargetLost("table")}
        onCollapse={collapseInspector} onOutcome={outcome} onError={onError} returnFocusToGrid={focusGrid} /></LazySurfaceBoundary> : null}
      </div>
      </CommitFieldScopeProvider>
    </InspectorRailView> : null}
    </div>
    <WorkbookSheetTabs session={session} displayLanguage={displayLanguage} onOutcome={outcome} onError={onError} />
    <WorkbookStatusBar session={session} execute={(command, returnFocus) => run(() => session.execute(command), returnFocus)} displayLanguage={displayLanguage} />

    {modal?.id === "reopenFile" ? <LazySurfaceBoundary kind="modal" title={t("fileReopen.title")} onClose={() => {closeModal("reopenFile"); modal.args.resolve("cancel");}} onReturnFocus={focusGrid}>
      <WorkbookReopenDialog.Component prompt={modal.args.prompt} displayLanguage={displayLanguage} returnFocusToGrid={focusGrid}
        onChoose={choice => {closeModal("reopenFile"); modal.args.resolve(choice);}} /></LazySurfaceBoundary> : null}
    {modal?.id === "fileChanged" ? <LazySurfaceBoundary kind="modal" title={t("fileChanged.title")} onClose={() => {closeModal("fileChanged"); modal.args.resolve("cancel");}} onReturnFocus={focusGrid}>
      <WorkbookFileChangedDialog.Component fileName={modal.args.fileName} displayLanguage={displayLanguage} returnFocusToGrid={focusGrid}
        onChoose={choice => {closeModal("fileChanged"); modal.args.resolve(choice);}} /></LazySurfaceBoundary> : null}
    {modal?.id === "saveAs" ? <LazySurfaceBoundary kind="modal" title={t("saveAs.title")} onClose={() => closeModal("saveAs")} onReturnFocus={focusGrid}>
      <WorkbookSaveAsDialog.Component defaultName={snapshot.workbook.settings.workbookName ?? workbookName ?? t("workbook.untitled")}
        defaultFormat={/\.xlsx$/i.test(workbookFileName ?? "") ? "xlsx" : "msheet"} formats={saveAsFormats} blocked={downloading} onDownload={downloadAs}
        saveToFile={!!saveToNewFile} onClose={() => closeModal("saveAs")} returnFocusToGrid={focusGrid} displayLanguage={displayLanguage} /></LazySurfaceBoundary> : null}
    {modal?.id === "cellShift" ? <WorkbookCellShiftDialog key={modal.args.mode} session={session} mode={modal.args.mode} displayLanguage={displayLanguage}
      onClose={() => closeModal("cellShift")} returnFocusToGrid={focusGrid} onOutcome={outcome} onError={onError} /> : null}
    {modal?.id === "createTable" ? <WorkbookCreateTableDialog session={session} displayLanguage={displayLanguage} onError={onError} returnFocusToGrid={focusGrid} onClose={() => closeModal("createTable")} /> : null}
    {modal?.id === "pasteSpecial" ? <LazySurfaceBoundary kind="modal" title={t("pasteSpecial.title")} onClose={() => closeModal("pasteSpecial")} onReturnFocus={focusGrid}>
      <WorkbookPasteSpecialDialog.Component session={session} displayLanguage={displayLanguage} onOutcome={outcome} onError={onError} returnFocusToGrid={focusGrid} onClose={() => closeModal("pasteSpecial")} /></LazySurfaceBoundary> : null}
    {modal?.id === "pivotCreation" ? <LazySurfaceBoundary kind="modal" title={t("pivotTable.title")} onClose={() => closeModal("pivotCreation")} onReturnFocus={focusGrid}>
      <WorkbookCreatePivotDialog.Component session={session} displayLanguage={displayLanguage} onClose={() => closeModal("pivotCreation")} returnFocusToGrid={focusGrid} /></LazySurfaceBoundary> : null}
    {modal?.id === "library" && library && onNewWorkbook ? <LazySurfaceBoundary kind="modal" title={t("library.title")} onClose={() => closeModal("library")} onReturnFocus={focusGrid}>
      <WorkbookLibraryDialog.Component library={library} displayLanguage={displayLanguage} onClose={() => closeModal("library")} onNewWorkbook={async () => {await onNewWorkbook(); closeModal("library"); requestAnimationFrame(focusGrid);}} onImport={openFile.run} onRetrySave={onRetrySave} /></LazySurfaceBoundary> : null}
    {modal?.id === "versionHistory" && versionHistory ? <LazySurfaceBoundary kind="modal" title={t("versionHistory.title")} onClose={() => closeModal("versionHistory")} onReturnFocus={focusGrid}>
      <WorkbookVersionHistoryDialog.Component history={versionHistory} displayLanguage={displayLanguage} onClose={() => closeModal("versionHistory")} /></LazySurfaceBoundary> : null}
    {modal?.id === "colorTheme" ? <LazySurfaceBoundary kind="modal" title={t("colorThemes.title")} onClose={() => closeModal("colorTheme")} onReturnFocus={focusSheet}>
      <WorkbookColorThemeDialog.Component session={session} onClose={() => closeModal("colorTheme")} returnFocusToGrid={focusSheet} displayLanguage={displayLanguage} /></LazySurfaceBoundary> : null}
    {modal?.id === "settings" && onDisplayLanguageChange ? <LazySurfaceBoundary kind="modal" title={t("settings.title")} onClose={() => closeModal("settings")} onReturnFocus={focusSheet}>
      <WorkbookSettingsDialog.Component session={session} displayLanguage={displayLanguage} onDisplayLanguageChange={onDisplayLanguageChange} onSaveDefaultWorkbookSettings={onSaveDefaultWorkbookSettings} onClose={() => closeModal("settings")} returnFocusToGrid={focusSheet} onError={onError} /></LazySurfaceBoundary> : null}
    {surface.fullscreen?.kind === "print" ? <LazySurfaceBoundary kind="fullscreen" title={t("print.preview")} onClose={() => dispatchSurface({type: "closeFullscreen"})} onReturnFocus={focusGrid}>
      <WorkbookPrintPreview.Component returnFocusToGrid={focusGrid} workbookName={snapshot.workbook.settings.workbookName ?? workbookName} session={session} displayLanguage={displayLanguage} onClose={() => dispatchSurface({type: "closeFullscreen"})} /></LazySurfaceBoundary> : null}
    {modal?.id === "protection" ? <LazySurfaceBoundary kind="modal" title={t(modal.args.mode === "cells" ? "protection.cells" : "protection.protect")} onClose={() => closeModal("protection")} onReturnFocus={focusGrid}>
      <WorkbookProtectionDialog.Component session={session} mode={modal.args.mode} displayLanguage={displayLanguage} onClose={()=>closeModal("protection")} returnFocusToGrid={focusGrid} /></LazySurfaceBoundary> : null}
    {modal?.id === "note" ? <LazySurfaceBoundary kind="modal" title={t(modal.args.mode === "view" ? "note.view" : getWorkbookNoteReadModel(snapshot).note ? "note.edit" : "note.add")} onClose={() => closeModal("note")} onReturnFocus={focusGrid}>
      <WorkbookNoteDialog.Component session={session} mode={modal.args.mode} displayLanguage={displayLanguage} onClose={()=>closeModal("note")} returnFocusToGrid={focusGrid} /></LazySurfaceBoundary> : null}
    {modal?.id === "hyperlink" ? <WorkbookHyperlinkDialog session={session} displayLanguage={displayLanguage} onClose={() => closeModal("hyperlink")} returnFocusToGrid={focusGrid} /> : null}
    {modal?.id === "removeDuplicates" ? <LazySurfaceBoundary kind="modal" title={t("toolbar.removeDuplicates.title")} onClose={() => closeModal("removeDuplicates")} onReturnFocus={focusGrid}>
      <WorkbookRemoveDuplicatesDialog.Component session={session} displayLanguage={displayLanguage} onClose={() => closeModal("removeDuplicates")} returnFocusToGrid={focusGrid} /></LazySurfaceBoundary> : null}
    {modal?.id === "textToColumns" ? <LazySurfaceBoundary kind="modal" title={t("textToColumns.title")} onClose={() => closeModal("textToColumns")} onReturnFocus={focusGrid}>
      <WorkbookTextToColumnsDialog.Component session={session} displayLanguage={displayLanguage} onClose={() => closeModal("textToColumns")} returnFocusToGrid={focusGrid} /></LazySurfaceBoundary> : null}
    {modal?.id === "goTo" ? <WorkbookGoToDialog session={session} displayLanguage={displayLanguage} onClose={() => closeModal("goTo")} returnFocusToGrid={focusGrid} /> : null}
    {card?.kind === "find" ? <WorkbookFindDialog session={session} initialMode={card.args.mode} displayLanguage={displayLanguage} onClose={() => dispatchSurface({type: "closeCard"})} returnFocusToGrid={focusGrid} /> : null}
    {modal?.id === "series" ? <LazySurfaceBoundary kind="modal" title={t("fill.seriesDialogLabel")} onClose={() => closeModal("series")} onReturnFocus={focusGrid}>
      <WorkbookFillSeriesDialog.Component session={session} displayLanguage={displayLanguage} onClose={() => closeModal("series")} returnFocusToGrid={focusGrid} onOutcome={outcome} onError={onError} /></LazySurfaceBoundary> : null}
  </div></ModalPickSurface.Provider></SurfaceModalHostProvider></UiLanguageProvider>;
}

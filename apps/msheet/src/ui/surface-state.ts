/**
 * What is open in the workspace chrome (docs/ui-shell.md, "Surface state"): at most one modal, one inspector
 * panel, one floating card, one full-screen view, plus the command finder above everything. Pure; the
 * workspace holds it in a reducer and changes it only through these actions.
 */
import type {WorkbookReopenChoice, WorkbookReopenPrompt} from "./WorkbookReopenDialog";
import type {WorkbookFileChangedChoice} from "../browser-persistence/workbook-library-host";
import type {DelimitedTextDelimiter, WorkbookConditionalFormatCapture, WorkbookConfirmedMergeCommand} from "./spreadsheet-ui-session";

/**
 * The open modal. Most are rendered by the workspace; `sheetDialog`, `mergeConfirmation` and `delimitedImport` are
 * rendered by the component that opened them (sheet tabs; the toolbar merge control or the command finder, named by
 * `origin`; the CSV/TSV import controls, whose parsed file and request number are the args).
 */
export type SurfaceModal =
  | {id: "reopenFile"; args: {prompt: WorkbookReopenPrompt; resolve(choice: WorkbookReopenChoice): void}}
  | {id: "fileChanged"; args: {fileName: string; resolve(choice: WorkbookFileChangedChoice): void}}
  | {id: "cellShift"; args: {mode: "insert" | "delete"}}
  | {id: "sheetDialog"; args: {kind: "moveCopy" | "delete" | "tabColor" | "unhide"; sheetId: string; name: string}}
  | {id: "mergeConfirmation"; args: {command: WorkbookConfirmedMergeCommand; origin: "toolbar" | "finder"}}
  | {id: "protection"; args: {mode: "sheet" | "cells"}}
  | {id: "note"; args: {mode: "view" | "edit"}}
  | {id: "delimitedImport"; args: {name: string; fileName: string; text: string; delimiter: DelimitedTextDelimiter; rows: string[][]; request: number}}
  | {id: "createTable" | "pasteSpecial" | "removeDuplicates" | "textToColumns" | "pivotCreation" | "settings"
    | "library" | "versionHistory" | "hyperlink" | "goTo" | "series" | "colorTheme" | "saveAs"};
export type SurfaceModalId = SurfaceModal["id"];
export type SurfacePanelKind = "conditionalFormat" | "dataValidation" | "namedRanges" | "chart" | "pivotTable" | "slicer" | "table";
export interface SurfacePanel {
  kind: SurfacePanelKind;
  targetId?: string;
  collapsed: boolean;
  /** Pivot report whose panel replaces this slicer panel when it closes ("PivotTable fields" used over a slicer). */
  thenPivotId?: string;
  /**
   * Conditional formatting: the worksheet and selection when the opening command ran. The panel works on them even
   * when it mounts later (its code loads lazily, or the opening waited behind another panel's dirty draft). Not part
   * of the panel's identity: opening it again while it is open keeps it as it is.
   */
  capture?: WorkbookConditionalFormatCapture;
  /** A field in the panel holds an uncommitted draft (docs/ui-shell.md, "Apply semantics"); absent when clean. */
  dirty?: true;
  /**
   * A switch or close requested while dirty: it waits until the panel reports clean (its draft committed or reverted).
   * `next` is the panel that replaces this one; absent closes the rail.
   */
  pendingExit?: {next?: SurfacePanelTarget};
}
/** What a panel edits: its kind and captured target. */
export type SurfacePanelTarget = Pick<SurfacePanel, "kind" | "targetId" | "thenPivotId" | "capture">;
export type SurfaceCard = {kind: "find"; args: {mode: "find" | "replace"}};
export type SurfaceFullscreen = {kind: "print"};
/** Object selection last reported by the workspace; inspector panels open when it changes. */
export interface InspectorSelection {chartId: string | null; pivotId: string | null; slicerId: string | null}
export interface SurfaceState {
  finder: boolean;
  modal?: SurfaceModal;
  /**
   * The open modal is collapsed to its picking strip while one of its range fields picks from the grid
   * (docs/ui-shell.md, "Which surface a task gets"): no backdrop, no Tab trap, the grid usable. Absent when expanded.
   */
  modalCollapsed?: true;
  panel?: SurfacePanel;
  card?: SurfaceCard;
  fullscreen?: SurfaceFullscreen;
  selection: InspectorSelection;
}

export type SurfaceAction =
  /** Rejected while another modal is open unless that modal's id is in `replace`. */
  | {type: "openModal"; modal: SurfaceModal; replace?: readonly SurfaceModalId[]; closeCard?: boolean}
  /** With `id`, closes only that modal (a stale close from a replaced modal is ignored). */
  | {type: "closeModal"; id?: SurfaceModalId}
  /** Collapses or expands the open modal while a field picks; ignored unless `id` is the open modal. */
  | {type: "setModalCollapsed"; id: SurfaceModalId; collapsed: boolean}
  /** Never rejected; closes the open modal first when its id is in `closeModals`. */
  | {type: "openCard"; card: SurfaceCard; closeModals?: readonly SurfaceModalId[]}
  | {type: "closeCard"}
  /** `capture`: the worksheet and selection now (session `captureWorkbookConditionalFormatTarget`). */
  | {type: "openConditionalFormat"; capture: WorkbookConditionalFormatCapture}
  /** Data validation for the selection captured now: each open is a new target (`targetId`), so it replaces a clean data
   * validation panel and waits behind a dirty one like any other switch. */
  | {type: "openDataValidation"; targetId: string}
  /** The named-range manager; already open, it stays as it is. */
  | {type: "openNamedRanges"}
  | {type: "toggleConditionalFormat"; capture: WorkbookConditionalFormatCapture}
  /** The table design panel for one table (Data > Table > Table options); never opened from the selection. */
  | {type: "openTableDesign"; tableId: string}
  /** The "PivotTable fields" command. */
  | {type: "openPivotFields"; pivotId: string}
  /**
   * With `kind`, closes only a panel of that kind. A dirty panel closes once it reports clean; `discard` (its target
   * is gone) closes it at once, dropping the draft.
   */
  | {type: "closePanel"; kind?: SurfacePanelKind; discard?: boolean}
  /** The open panel's draft state, reported for the target it edits; clean applies a pending exit. */
  | {type: "setPanelDirty"; kind: SurfacePanelKind; targetId?: string; dirty: boolean}
  | {type: "setPanelCollapsed"; collapsed: boolean}
  /**
   * With `referencePicking` (a field is picking from the grid) the change is ignored, not recorded: the inspector never
   * switches away from the panel whose field picks, and the pick restores the selection it began from.
   */
  | {type: "selectionChanged"; selection: InspectorSelection; referencePicking?: boolean}
  | {type: "openFinder"}
  | {type: "closeFinder"}
  | {type: "openFullscreen"; fullscreen: SurfaceFullscreen}
  | {type: "closeFullscreen"}
  /** Closes the topmost surface: finder, full-screen view, modal, card, then panel. */
  | {type: "closeTop"}
  /** Clears every slot (session change). */
  | {type: "reset"};

export interface SurfaceResult {state: SurfaceState; rejected?: "modalOpen"}

export const initialSurfaceState: SurfaceState = {finder: false, selection: {chartId: null, pivotId: null, slicerId: null}};

/** Explicit replacement opens the workspace performs today (Find/Replace, Go To, Fill Series). */
export const surfaceOpens = {
  /** Ctrl+F / Ctrl+H. */
  findShortcut: (mode: "find" | "replace"): SurfaceAction => ({type: "openCard", card: {kind: "find", args: {mode}}, closeModals: ["goTo", "series"]}),
  /** Toolbar Find / Replace buttons. */
  findButton: (mode: "find" | "replace"): SurfaceAction => ({type: "openCard", card: {kind: "find", args: {mode}}, closeModals: ["goTo"]}),
  /** Ctrl+G / F5. */
  goToShortcut: (): SurfaceAction => ({type: "openModal", modal: {id: "goTo"}, replace: ["goTo", "series"], closeCard: true}),
  /** Toolbar Go To button. */
  goToButton: (): SurfaceAction => ({type: "openModal", modal: {id: "goTo"}, closeCard: true}),
};

const shortcutBlockingModals: ReadonlySet<SurfaceModalId> = new Set(["reopenFile", "fileChanged", "protection", "note", "hyperlink", "settings", "colorTheme"]);
/** The workspace's Find/Go To/link/table shortcuts stand down while one of these surfaces is open. */
export function blocksWorkspaceShortcuts(state: SurfaceState): boolean {
  return state.fullscreen?.kind === "print" || (state.modal !== undefined && shortcutBlockingModals.has(state.modal.id));
}

const samePanel = (current: SurfacePanel, next: SurfacePanelTarget) =>
  current.kind === next.kind && current.targetId === next.targetId && current.thenPivotId === next.thenPivotId;

/** Shows `next` (none closes the rail). A dirty panel is never replaced: the change waits as its pending exit. */
function withPanel(state: SurfaceState, next: SurfacePanelTarget | undefined): SurfaceState {
  const current = state.panel;
  if (current && next && samePanel(current, next)) {
    if (!current.pendingExit) return state;
    const {pendingExit: _pending, ...kept} = current;
    return {...state, panel: kept};
  }
  if (current?.dirty) return {...state, panel: {...current, pendingExit: next ? {next} : {}}};
  if (!next) return current ? {...state, panel: undefined} : state;
  return {...state, panel: {...next, collapsed: false}};
}

function setPanelDirty(state: SurfaceState, {kind, targetId, dirty}: {kind: SurfacePanelKind; targetId?: string; dirty: boolean}): SurfaceState {
  const panel = state.panel;
  if (!panel || panel.kind !== kind || panel.targetId !== targetId) return state;
  if (dirty) return panel.dirty ? state : {...state, panel: {...panel, dirty: true}};
  if (!panel.dirty) return state;
  const {dirty: _dirty, pendingExit, ...clean} = panel;
  const cleaned = {...state, panel: clean};
  return pendingExit ? withPanel(cleaned, pendingExit.next) : cleaned;
}

function discardDraft(state: SurfaceState): SurfaceState {
  if (!state.panel) return state;
  const {dirty: _dirty, pendingExit: _pending, ...clean} = state.panel;
  return {...state, panel: clean};
}

/** The panel the current object selection asks for, applied as if every selected object had just changed. */
function panelForSelection({chartId, pivotId, slicerId}: InspectorSelection): SurfacePanelTarget | undefined {
  if (slicerId) return {kind: "slicer", targetId: slicerId};
  if (chartId) return {kind: "chart", targetId: chartId};
  if (pivotId) return {kind: "pivotTable", targetId: pivotId};
  return undefined;
}

/** Panels not opened from an object selection (ranges and names). */
const workbookPanel = (panel: SurfacePanel | undefined) =>
  panel?.kind === "conditionalFormat" || panel?.kind === "dataValidation" || panel?.kind === "namedRanges";

function closePanel(state: SurfaceState): SurfaceState {
  const panel = state.panel;
  if (!panel) return state;
  // They hand the rail back to the selected object's panel.
  if (workbookPanel(panel)) return withPanel(state, panelForSelection(state.selection));
  if (panel.kind === "slicer" && panel.thenPivotId) return withPanel(state, {kind: "pivotTable", targetId: panel.thenPivotId});
  return withPanel(state, undefined);
}

function selectionChanged(state: SurfaceState, next: InspectorSelection): SurfaceState {
  const previous = state.selection;
  if (previous.chartId === next.chartId && previous.pivotId === next.pivotId && previous.slicerId === next.slicerId) return state;
  // Same order and conditions as the three selection effects the workspace had: the last applicable one wins.
  let panel: SurfacePanelTarget | undefined | null = null;
  if (next.chartId && next.chartId !== previous.chartId) panel = {kind: "chart", targetId: next.chartId};
  if (next.pivotId && !next.chartId && !next.slicerId) panel = {kind: "pivotTable", targetId: next.pivotId};
  if (next.slicerId && next.slicerId !== previous.slicerId) panel = {kind: "slicer", targetId: next.slicerId};
  const recorded = {...state, selection: next};
  return panel ? withPanel(recorded, panel) : recorded;
}

const modalRejected = (state: SurfaceState, {replace}: {replace?: readonly SurfaceModalId[]}) =>
  state.modal !== undefined && !replace?.includes(state.modal.id);

/** Replaces the modal slot; a new or closed modal is never collapsed. */
function withModal(state: SurfaceState, modal: SurfaceModal | undefined): SurfaceState {
  const {modalCollapsed: _collapsed, ...rest} = state;
  return modal ? {...rest, modal} : {...rest, modal: undefined};
}

function setModalCollapsed(state: SurfaceState, {id, collapsed}: {id: SurfaceModalId; collapsed: boolean}): SurfaceState {
  if (state.modal?.id !== id || (state.modalCollapsed === true) === collapsed) return state;
  if (collapsed) return {...state, modalCollapsed: true};
  const {modalCollapsed: _collapsed, ...expanded} = state;
  return expanded;
}

export function surfaceReducer(state: SurfaceState, action: SurfaceAction): SurfaceState {
  switch (action.type) {
    case "openModal":
      return modalRejected(state, action) ? state : {...withModal(state, action.modal), card: action.closeCard ? undefined : state.card};
    case "closeModal":
      return state.modal && (!action.id || state.modal.id === action.id) ? withModal(state, undefined) : state;
    case "setModalCollapsed":
      return setModalCollapsed(state, action);
    case "openCard":
      return {...(state.modal && action.closeModals?.includes(state.modal.id) ? withModal(state, undefined) : state), card: action.card};
    case "closeCard":
      return state.card ? {...state, card: undefined} : state;
    case "openConditionalFormat":
      return withPanel(state, {kind: "conditionalFormat", capture: action.capture});
    case "openDataValidation":
      return withPanel(state, {kind: "dataValidation", targetId: action.targetId});
    case "openNamedRanges":
      return withPanel(state, {kind: "namedRanges"});
    case "toggleConditionalFormat":
      return state.panel?.kind === "conditionalFormat" ? closePanel(state) : withPanel(state, {kind: "conditionalFormat", capture: action.capture});
    case "openTableDesign":
      return withPanel(state, {kind: "table", targetId: action.tableId});
    case "openPivotFields": {
      const base = workbookPanel(state.panel) ? closePanel(state) : state;
      return withPanel(base, base.panel?.kind === "slicer" ? {kind: "slicer", targetId: base.panel.targetId, thenPivotId: action.pivotId}
        : {kind: "pivotTable", targetId: action.pivotId});
    }
    case "closePanel":
      if (action.kind && state.panel?.kind !== action.kind) return state;
      return closePanel(action.discard ? discardDraft(state) : state);
    case "setPanelDirty":
      return setPanelDirty(state, action);
    case "setPanelCollapsed":
      return state.panel && state.panel.collapsed !== action.collapsed ? {...state, panel: {...state.panel, collapsed: action.collapsed}} : state;
    case "selectionChanged":
      // A pick with no panel open belongs to a modal (or to nothing): only a panel's field is protected from switching.
      return action.referencePicking && state.panel ? state : selectionChanged(state, action.selection);
    case "openFinder":
    case "closeFinder":
      return state.finder === (action.type === "openFinder") ? state : {...state, finder: !state.finder};
    case "openFullscreen":
      return state.fullscreen?.kind === action.fullscreen.kind ? state : {...state, fullscreen: action.fullscreen};
    case "closeFullscreen":
      return state.fullscreen ? {...state, fullscreen: undefined} : state;
    case "closeTop":
      return state.finder ? {...state, finder: false} : state.fullscreen ? {...state, fullscreen: undefined}
        : state.modal ? withModal(state, undefined) : state.card ? {...state, card: undefined} : closePanel(state);
    case "reset":
      return initialSurfaceState;
  }
}

/** The reducer plus the reason an action was refused, for hosts that want it. */
export function applySurfaceAction(state: SurfaceState, action: SurfaceAction): SurfaceResult {
  return action.type === "openModal" && modalRejected(state, action) ? {state, rejected: "modalOpen"} : {state: surfaceReducer(state, action)};
}

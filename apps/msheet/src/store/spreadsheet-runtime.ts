import {
  SpreadsheetInteractionController,
  type KeyboardTarget,
  type PointerMode,
} from "@msheet/interaction";
import {
  SpreadsheetSession,
  type CellCoord,
  type NamedRange,
  type SelectionState,
  type SessionState,
  type SpreadsheetTable,
  type Worksheet,
} from "@msheet/session";
import {
  SpreadsheetEngine,
  type EngineOptions,
  type PersistenceAdapter,
  type SpreadsheetSettings,
} from "@msheet/workbook";
import { loadState, debouncedSave } from "./persistence";

export type {
  EditorSurface,
  KeyboardTarget,
  KeyInput,
  PointerMode,
} from "@msheet/interaction";
export type {
  PersistenceAdapter,
  SpreadsheetSettings,
} from "@msheet/workbook";

export interface SpreadsheetRuntimeOptions {
  persistence: PersistenceAdapter | null;
  rows?: number;
  cols?: number;
  locale?: string;
  functionLanguage?: SpreadsheetSettings["functionLanguage"];
  dateOrderPreference?: SpreadsheetSettings["dateOrderPreference"];
  decimalSeparator?: string;
  thousandsSeparator?: string;
  currencySymbol?: string;
  formulaFunctionPacks?: EngineOptions["formulaFunctionPacks"];
}

export type SpreadsheetRuntimeInvalidationListener = () => void;

export interface SpreadsheetRuntime {
  id: number;
  engine: SpreadsheetEngine;
  session: SpreadsheetSession;
  interaction: SpreadsheetInteractionController;
  subscribeInvalidation: (
    listener: SpreadsheetRuntimeInvalidationListener,
  ) => () => void;
}

export interface SpreadsheetRuntimeSnapshot {
  runtimeId: number;
  sheets: Record<string, Worksheet>;
  sheetOrder: string[];
  namedRanges: Record<string, NamedRange>;
  tables: Record<string, SpreadsheetTable>;
  config: { rows: number; cols: number };
  locale: string;
  functionLanguage: SpreadsheetSettings["functionLanguage"];
  dateOrderPreference: SpreadsheetSettings["dateOrderPreference"];
  decimalSeparator: string;
  thousandsSeparator: string;
  currencySymbol: string;
  customColors: string[];
  activeSheetId: string;
  selection: SelectionState;
  editingCell: CellCoord | null;
  editingSheetId: string | null;
  editValue: string;
  editCursorPos: number;
  formulaRefAnchor: CellCoord | null;
  formulaRefCurrent: CellCoord | null;
  formulaRefSheetId: string | null;
  formulaRefInsertPos: number;
  formulaRefLength: number;
  undoStack: SessionState["undoStack"];
  redoStack: SessionState["redoStack"];
  clipboard: SessionState["clipboard"];
  clipboardMode: SessionState["clipboardMode"];
  clipboardOverlayVisible: SessionState["clipboardOverlayVisible"];
  nextBorderColor: string;
  nextBorderWidth: number;
  nextBorderLineStyle: SessionState["nextBorderLineStyle"];
  keyboardTarget: KeyboardTarget;
  pointerMode: PointerMode;
  editorSelectionStart: number;
  editorSelectionEnd: number;
  recentGoToTargets: string[];
  formulaReady: boolean;
}

const localStorageAdapter: PersistenceAdapter = {
  load: loadState,
  save: debouncedSave,
};

let formulaFunctionPacks: NonNullable<EngineOptions["formulaFunctionPacks"]> = [];
let formulaReady = formulaFunctionPacks.length > 0;
let fullPresetFormulaFunctionPacksPromise: Promise<NonNullable<EngineOptions["formulaFunctionPacks"]>> | null = null;
let formulaHydrationPromise: Promise<void> | null = null;
let nextRuntimeId = 1;

function setSpreadsheetRuntimeFormulaFunctionPacks(
  packs: NonNullable<EngineOptions["formulaFunctionPacks"]>,
): void {
  formulaFunctionPacks = packs;
}

export function loadFullPresetFormulaFunctionPacks(): Promise<NonNullable<EngineOptions["formulaFunctionPacks"]>> {
  fullPresetFormulaFunctionPacksPromise ??= import("@msheet/formula-packs-full-preset").then((module) => {
    setSpreadsheetRuntimeFormulaFunctionPacks(module.FORMULA_FUNCTION_PACKS);
    return module.FORMULA_FUNCTION_PACKS;
  });
  return fullPresetFormulaFunctionPacksPromise;
}

export function hydrateSpreadsheetRuntimeFormulaFunctionPacks(): Promise<void> {
  if (formulaReady) return Promise.resolve();
  formulaHydrationPromise ??= loadFullPresetFormulaFunctionPacks()
    .then((packs) => {
      formulaReady = true;
      engine.setFormulaFunctionPacks(packs);
    })
    .finally(() => {
      formulaHydrationPromise = null;
    });
  return formulaHydrationPromise;
}

function resolveInitializationPersistence(
  options: Partial<SpreadsheetRuntimeOptions>,
): PersistenceAdapter | null {
  return options.persistence === undefined ? localStorageAdapter : options.persistence;
}

export function createSpreadsheetRuntime(options: SpreadsheetRuntimeOptions): SpreadsheetRuntime {
  const id = nextRuntimeId;
  nextRuntimeId += 1;
  const resolvedFormulaFunctionPacks = options.formulaFunctionPacks ?? formulaFunctionPacks;
  const engine = new SpreadsheetEngine({
    persistence: options.persistence,
    rows: options.rows,
    cols: options.cols,
    locale: options.locale,
    functionLanguage: options.functionLanguage,
    dateOrderPreference: options.dateOrderPreference,
    decimalSeparator: options.decimalSeparator,
    thousandsSeparator: options.thousandsSeparator,
    currencySymbol: options.currencySymbol,
    includeDefaultFormulaFunctionPacks: false,
    formulaFunctionPacks: resolvedFormulaFunctionPacks,
  });
  formulaReady = resolvedFormulaFunctionPacks.length > 0;
  const session = new SpreadsheetSession(engine);
  const interaction = new SpreadsheetInteractionController(session);
  return {
    id,
    engine,
    session,
    interaction,
    subscribeInvalidation: (listener) =>
      subscribeSpreadsheetRuntimeInvalidation(
        engine,
        session,
        interaction,
        listener,
      ),
  };
}

const initialRuntime = createSpreadsheetRuntime({
  persistence: null,
  formulaFunctionPacks: [],
});

export let engine = initialRuntime.engine;
export let session = initialRuntime.session;
export let interaction = initialRuntime.interaction;

let spreadsheetRuntime = initialRuntime;
let detachRuntimeListeners = () => {};
const runtimeReplacementListeners = new Set<SpreadsheetRuntimeInvalidationListener>();

export function composeSpreadsheetRuntimeSnapshot(): SpreadsheetRuntimeSnapshot {
  const document = engine.getState();
  const runtime = session.getState();
  const interactionState = interaction.getState();
  const settings = engine.getSettings();
  return {
    runtimeId: spreadsheetRuntime.id,
    sheets: document.sheets,
    sheetOrder: document.sheetOrder,
    namedRanges: document.namedRanges,
    tables: document.tables,
    config: document.config,
    locale: engine.getLocale() ?? new Intl.DateTimeFormat().resolvedOptions().locale,
    functionLanguage: settings.functionLanguage,
    dateOrderPreference: settings.dateOrderPreference,
    decimalSeparator: settings.decimalSeparator,
    thousandsSeparator: settings.thousandsSeparator,
    currencySymbol: settings.currencySymbol,
    customColors: engine.getCustomColors(),
    activeSheetId: runtime.activeSheetId,
    selection: runtime.selection,
    editingCell: runtime.editingCell,
    editingSheetId: runtime.editingSheetId,
    editValue: runtime.editValue,
    editCursorPos: runtime.editCursorPos,
    formulaRefAnchor: runtime.formulaRefAnchor,
    formulaRefCurrent: runtime.formulaRefCurrent,
    formulaRefSheetId: runtime.formulaRefSheetId,
    formulaRefInsertPos: runtime.formulaRefInsertPos,
    formulaRefLength: runtime.formulaRefLength,
    undoStack: runtime.undoStack,
    redoStack: runtime.redoStack,
    clipboard: runtime.clipboard,
    clipboardMode: runtime.clipboardMode,
    clipboardOverlayVisible: runtime.clipboardOverlayVisible,
    nextBorderColor: runtime.nextBorderColor,
    nextBorderWidth: runtime.nextBorderWidth,
    nextBorderLineStyle: runtime.nextBorderLineStyle,
    keyboardTarget: interactionState.keyboardTarget,
    pointerMode: interactionState.pointerMode,
    editorSelectionStart: runtime.editorSelectionStart,
    editorSelectionEnd: runtime.editorSelectionEnd,
    recentGoToTargets: runtime.recentGoToTargets,
    formulaReady,
  };
}

export function getSpreadsheetRuntime(): SpreadsheetRuntime {
  return spreadsheetRuntime;
}

export function detachSpreadsheetRuntimeListeners(): void {
  detachRuntimeListeners();
  detachRuntimeListeners = () => {};
}

function notifySpreadsheetRuntimeReplacement(): void {
  for (const listener of runtimeReplacementListeners) listener();
}

export function subscribeCurrentSpreadsheetRuntimeInvalidation(
  listener: SpreadsheetRuntimeInvalidationListener,
): () => void {
  let detachCurrentRuntime = spreadsheetRuntime.subscribeInvalidation(listener);
  const handleRuntimeReplacement = () => {
    detachCurrentRuntime();
    detachCurrentRuntime = spreadsheetRuntime.subscribeInvalidation(listener);
    listener();
  };

  runtimeReplacementListeners.add(handleRuntimeReplacement);
  return () => {
    detachCurrentRuntime();
    runtimeReplacementListeners.delete(handleRuntimeReplacement);
  };
}

function subscribeSpreadsheetRuntimeInvalidation(
  runtimeEngine: SpreadsheetEngine,
  runtimeSession: SpreadsheetSession,
  runtimeInteraction: SpreadsheetInteractionController,
  listener: SpreadsheetRuntimeInvalidationListener,
): () => void {
  const unsubscribers = [
    runtimeEngine.subscribe(listener),
    runtimeSession.subscribe(listener),
    runtimeInteraction.subscribe(listener),
  ];

  return () => {
    for (const unsubscribe of unsubscribers) unsubscribe();
  };
}

export function attachSpreadsheetRuntimeListeners(
  syncSnapshot: (snapshot: SpreadsheetRuntimeSnapshot) => void,
): void {
  detachSpreadsheetRuntimeListeners();
  const sync = () => syncSnapshot(composeSpreadsheetRuntimeSnapshot());
  detachRuntimeListeners = spreadsheetRuntime.subscribeInvalidation(sync);
}

export function resetSpreadsheetRuntime(options: Partial<SpreadsheetRuntimeOptions> = {}): void {
  detachSpreadsheetRuntimeListeners();
  const runtime = createSpreadsheetRuntime({
    persistence: options.persistence ?? null,
    rows: options.rows,
    cols: options.cols,
    locale: options.locale,
    functionLanguage: options.functionLanguage,
    dateOrderPreference: options.dateOrderPreference,
    decimalSeparator: options.decimalSeparator,
    thousandsSeparator: options.thousandsSeparator,
    currencySymbol: options.currencySymbol,
    formulaFunctionPacks: options.formulaFunctionPacks,
  });
  spreadsheetRuntime = runtime;
  engine = runtime.engine;
  session = runtime.session;
  interaction = runtime.interaction;
  notifySpreadsheetRuntimeReplacement();
}

export async function initializeSpreadsheetRuntime(
  options: Partial<SpreadsheetRuntimeOptions> = {},
): Promise<void> {
  const packs = options.formulaFunctionPacks ?? (formulaReady ? formulaFunctionPacks : []);
  resetSpreadsheetRuntime({
    persistence: resolveInitializationPersistence(options),
    rows: options.rows,
    cols: options.cols,
    locale: options.locale,
    functionLanguage: options.functionLanguage,
    dateOrderPreference: options.dateOrderPreference,
    decimalSeparator: options.decimalSeparator,
    thousandsSeparator: options.thousandsSeparator,
    currencySymbol: options.currencySymbol,
    formulaFunctionPacks: packs,
  });
  if (options.formulaFunctionPacks || formulaReady) return;
  await hydrateSpreadsheetRuntimeFormulaFunctionPacks();
}

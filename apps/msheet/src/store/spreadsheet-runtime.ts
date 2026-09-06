import { SpreadsheetInteractionController } from "@msheet/interaction";
import { SpreadsheetSession } from "@msheet/session";
import {
  SpreadsheetEngine,
  synchronousPivotComputationExecutor,
  type EngineOptions,
  type PivotComputationExecutor,
  type PersistenceAdapter,
  type PersistedState,
  type SpreadsheetSettings,
} from "@msheet/workbook";
import {
  loadBrowserState,
  debouncedSave,
  replaceRecoveryState,
  scheduleDebouncedSave,
} from "./persistence";
import {
  pivotComputationWorkerExecutor,
} from "../workers/pivot-computation-worker-executor";
import {
  textPasteWorkerExecutor,
} from "../workers/text-paste-worker-executor";
import { unstable_batchedUpdates } from "react-dom";

export type {
  EditorSurface,
  KeyboardTarget,
  KeyInput,
  PointerMode,
} from "@msheet/interaction";
export type {
  PersistenceAdapter,
  PersistedState,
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
  subscribeRendererInvalidation: (
    listener: SpreadsheetRuntimeInvalidationListener,
  ) => () => void;
}

let formulaFunctionPacks: NonNullable<EngineOptions["formulaFunctionPacks"]> = [];
let formulaReady = formulaFunctionPacks.length > 0;
let fullPresetFormulaFunctionPacksPromise: Promise<NonNullable<EngineOptions["formulaFunctionPacks"]>> | null = null;
let formulaHydrationPromise: Promise<void> | null = null;
let nextRuntimeId = 1;

const TEXT_PASTE_COMMIT_CHUNK_SIZE = 15_000;

function yieldAfterBrowserPaint(): Promise<void> {
  return new Promise((resolve) => {
    if (typeof globalThis.requestAnimationFrame !== "function") {
      globalThis.setTimeout(resolve, 0);
      return;
    }
    globalThis.requestAnimationFrame(() => {
      globalThis.setTimeout(resolve, 0);
    });
  });
}

const textPasteCommitScheduler = {
  chunkSize: TEXT_PASTE_COMMIT_CHUNK_SIZE,
  yieldToHost: yieldAfterBrowserPaint,
};

function getPivotComputationExecutor(): PivotComputationExecutor {
  if (typeof Worker !== "function") {
    return synchronousPivotComputationExecutor;
  }
  try {
    pivotComputationWorkerExecutor.prewarm();
    return pivotComputationWorkerExecutor;
  } catch {
    return synchronousPivotComputationExecutor;
  }
}

function getTextPastePreparationExecutor() {
  if (typeof Worker !== "function") return undefined;
  try {
    textPasteWorkerExecutor.prewarm();
    return textPasteWorkerExecutor;
  } catch {
    return undefined;
  }
}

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

export function isSpreadsheetRuntimeFormulaReady(): boolean {
  return formulaReady;
}

export function createSpreadsheetRuntime(options: SpreadsheetRuntimeOptions): SpreadsheetRuntime {
  const id = nextRuntimeId;
  nextRuntimeId += 1;
  const resolvedFormulaFunctionPacks = options.formulaFunctionPacks ?? formulaFunctionPacks;
  const engine = new SpreadsheetEngine({
    onListenerError: error => console.error("Workbook subscriber failed.", error),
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
    pivotComputationExecutor: getPivotComputationExecutor(),
  });
  formulaReady = resolvedFormulaFunctionPacks.length > 0;
  const textPastePreparationExecutor = getTextPastePreparationExecutor();
  const session = new SpreadsheetSession(engine, {
    onListenerError: error => console.error("Spreadsheet session subscriber failed.", error),
    textPasteCommitScheduler,
    ...(textPastePreparationExecutor ? { textPastePreparationExecutor } : {}),
  });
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
    subscribeRendererInvalidation: (listener) =>
      subscribeSpreadsheetRendererInvalidation(
        engine,
        session,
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
const runtimeReplacementListeners = new Set<SpreadsheetRuntimeInvalidationListener>();
const currentRuntimeInvalidationListeners = new Set<SpreadsheetRuntimeInvalidationListener>();
let detachCurrentRuntimeInvalidationHub: (() => void) | null = null;
let cancelScheduledCurrentRuntimeInvalidation: (() => void) | null = null;
let currentRuntimeSessionState = spreadsheetRuntime.session.getState();
let currentRuntimeKeyboardNavigationDepth = 0;
let currentSelectionNavigationRun: {
  count: number;
  direction: string;
  timestamp: number;
} | null = null;

export function getSpreadsheetRuntime(): SpreadsheetRuntime {
  return spreadsheetRuntime;
}

export function runWithCurrentSpreadsheetKeyboardNavigation<T>(
  action: () => T,
): T {
  currentRuntimeKeyboardNavigationDepth += 1;
  try {
    return action();
  } finally {
    currentRuntimeKeyboardNavigationDepth -= 1;
  }
}

function notifySpreadsheetRuntimeReplacement(): void {
  for (const listener of runtimeReplacementListeners) listener();
}

function installSpreadsheetRuntime(runtime: SpreadsheetRuntime): void {
  spreadsheetRuntime = runtime;
  engine = runtime.engine;
  session = runtime.session;
  interaction = runtime.interaction;
  notifySpreadsheetRuntimeReplacement();
}

function createAutosavedPersistence(
  initialState: PersistedState | null,
): PersistenceAdapter {
  let pendingInitialState = initialState;
  return {
    load: () => {
      const state = pendingInitialState;
      pendingInitialState = null;
      return state;
    },
    save: debouncedSave,
    scheduleSave: scheduleDebouncedSave,
  };
}

export function subscribeCurrentSpreadsheetRuntimeInvalidation(
  listener: SpreadsheetRuntimeInvalidationListener,
): () => void {
  currentRuntimeInvalidationListeners.add(listener);
  ensureCurrentRuntimeInvalidationHub();
  return () => {
    currentRuntimeInvalidationListeners.delete(listener);
    if (currentRuntimeInvalidationListeners.size === 0) {
      detachCurrentRuntimeInvalidationHub?.();
      detachCurrentRuntimeInvalidationHub = null;
      cancelScheduledCurrentRuntimeInvalidation?.();
      cancelScheduledCurrentRuntimeInvalidation = null;
      runtimeReplacementListeners.delete(handleCurrentRuntimeReplacement);
    }
  };
}

function ensureCurrentRuntimeInvalidationHub(): void {
  if (detachCurrentRuntimeInvalidationHub) return;
  detachCurrentRuntimeInvalidationHub = subscribeCurrentRuntimeInvalidationHub(
    spreadsheetRuntime,
  );
  runtimeReplacementListeners.add(handleCurrentRuntimeReplacement);
}

function handleCurrentRuntimeReplacement(): void {
  detachCurrentRuntimeInvalidationHub?.();
  detachCurrentRuntimeInvalidationHub = subscribeCurrentRuntimeInvalidationHub(
    spreadsheetRuntime,
  );
  notifyCurrentRuntimeInvalidationListenersImmediately();
}

function subscribeCurrentRuntimeInvalidationHub(
  runtime: SpreadsheetRuntime,
): () => void {
  currentSelectionNavigationRun = null;
  currentRuntimeSessionState = runtime.session.getState();
  const unsubscribers = [
    runtime.engine.subscribe(() => {
      currentSelectionNavigationRun = null;
      notifyCurrentRuntimeInvalidationListenersImmediately();
    }),
    runtime.session.subscribe(() => {
      const nextState = runtime.session.getState();
      const selectionOnly = isSelectionOnlySessionStateChange(
        currentRuntimeSessionState,
        nextState,
      );
      let coalesceNavigation = false;
      if (selectionOnly && currentRuntimeKeyboardNavigationDepth > 0) {
        currentSelectionNavigationRun = null;
        coalesceNavigation = true;
      } else if (selectionOnly) {
        coalesceNavigation = shouldCoalesceSelectionNavigation(
          currentRuntimeSessionState,
          nextState,
        );
      }
      currentRuntimeSessionState = nextState;
      if (coalesceNavigation) {
        scheduleCurrentRuntimeInvalidationListeners();
      } else {
        if (!selectionOnly) currentSelectionNavigationRun = null;
        notifyCurrentRuntimeInvalidationListenersImmediately();
      }
    }),
    runtime.interaction.subscribe(() => {
      currentSelectionNavigationRun = null;
      notifyCurrentRuntimeInvalidationListenersImmediately();
    }),
  ];
  return () => {
    for (const unsubscribe of unsubscribers) unsubscribe();
  };
}

function isSelectionOnlySessionStateChange(
  previous: ReturnType<SpreadsheetSession["getState"]>,
  next: ReturnType<SpreadsheetSession["getState"]>,
): boolean {
  if (previous === next || Object.is(previous.selection, next.selection)) {
    return false;
  }
  for (const key of Object.keys(next) as Array<keyof typeof next>) {
    if (key !== "selection" && !Object.is(previous[key], next[key])) {
      return false;
    }
  }
  return true;
}

function shouldCoalesceSelectionNavigation(
  previous: ReturnType<SpreadsheetSession["getState"]>,
  next: ReturnType<SpreadsheetSession["getState"]>,
): boolean {
  const rowDelta = next.selection.activeCell.row - previous.selection.activeCell.row;
  const colDelta = next.selection.activeCell.col - previous.selection.activeCell.col;
  if (Math.abs(rowDelta) + Math.abs(colDelta) !== 1) {
    currentSelectionNavigationRun = null;
    return false;
  }

  const direction = `${rowDelta}:${colDelta}`;
  const timestamp = Date.now();
  const previousRun = currentSelectionNavigationRun;
  const continuesRun = previousRun?.direction === direction
    && timestamp - previousRun.timestamp <= 150;
  currentSelectionNavigationRun = {
    count: continuesRun ? previousRun.count + 1 : 1,
    direction,
    timestamp,
  };
  return currentSelectionNavigationRun.count >= 3;
}

function scheduleCurrentRuntimeInvalidationListeners(): void {
  if (cancelScheduledCurrentRuntimeInvalidation) return;

  let completedSynchronously = false;
  const publish = () => {
    completedSynchronously = true;
    cancelScheduledCurrentRuntimeInvalidation = null;
    notifyCurrentRuntimeInvalidationListeners();
  };
  if (typeof globalThis.requestAnimationFrame === "function") {
    const frameId = globalThis.requestAnimationFrame(publish);
    cancelScheduledCurrentRuntimeInvalidation = completedSynchronously
      ? null
      : () => globalThis.cancelAnimationFrame?.(frameId);
    return;
  }

  const timer = globalThis.setTimeout(publish, 16);
  cancelScheduledCurrentRuntimeInvalidation = completedSynchronously
    ? null
    : () => globalThis.clearTimeout(timer);
}

function notifyCurrentRuntimeInvalidationListeners(): void {
  unstable_batchedUpdates(() => {
    for (const listener of Array.from(currentRuntimeInvalidationListeners)) {
      listener();
    }
  });
}

function notifyCurrentRuntimeInvalidationListenersImmediately(): void {
  cancelScheduledCurrentRuntimeInvalidation?.();
  cancelScheduledCurrentRuntimeInvalidation = null;
  notifyCurrentRuntimeInvalidationListeners();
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

function subscribeSpreadsheetRendererInvalidation(
  runtimeEngine: SpreadsheetEngine,
  runtimeSession: SpreadsheetSession,
  listener: SpreadsheetRuntimeInvalidationListener,
): () => void {
  const unsubscribers = [
    runtimeEngine.subscribe(listener),
    runtimeSession.subscribe(listener),
  ];

  return () => {
    for (const unsubscribe of unsubscribers) unsubscribe();
  };
}

export function resetSpreadsheetRuntime(options: Partial<SpreadsheetRuntimeOptions> = {}): void {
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
  installSpreadsheetRuntime(runtime);
}

export function replaceSpreadsheetRuntimeDocument(state: PersistedState): void {
  const runtime = createSpreadsheetRuntime({
    persistence: createAutosavedPersistence(state),
    formulaFunctionPacks,
  });
  installSpreadsheetRuntime(runtime);
  replaceRecoveryState(runtime.engine.createPersistedState());
}

export function createNewSpreadsheetRuntimeDocument(): void {
  const runtime = createSpreadsheetRuntime({
    persistence: createAutosavedPersistence(null),
    formulaFunctionPacks,
  });
  installSpreadsheetRuntime(runtime);
  replaceRecoveryState(runtime.engine.createPersistedState());
}

export async function initializeSpreadsheetRuntime(
  options: Partial<SpreadsheetRuntimeOptions> = {},
): Promise<void> {
  const packs = options.formulaFunctionPacks ?? (formulaReady ? formulaFunctionPacks : []);
  const persistence = options.persistence === undefined
    ? createAutosavedPersistence(await loadBrowserState())
    : options.persistence;
  resetSpreadsheetRuntime({
    persistence,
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

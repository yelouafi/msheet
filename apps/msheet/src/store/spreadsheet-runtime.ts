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
  loadState,
  debouncedSave,
  replaceRecoveryState,
  scheduleDebouncedSave,
} from "./persistence";
import {
  pivotComputationWorkerExecutor,
} from "../workers/pivot-computation-worker-executor";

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
}

const localStorageAdapter: PersistenceAdapter = {
  load: loadState,
  save: debouncedSave,
  scheduleSave: scheduleDebouncedSave,
};

let formulaFunctionPacks: NonNullable<EngineOptions["formulaFunctionPacks"]> = [];
let formulaReady = formulaFunctionPacks.length > 0;
let fullPresetFormulaFunctionPacksPromise: Promise<NonNullable<EngineOptions["formulaFunctionPacks"]>> | null = null;
let formulaHydrationPromise: Promise<void> | null = null;
let nextRuntimeId = 1;

function getPivotComputationExecutor(): PivotComputationExecutor {
  return typeof Worker === "function"
    ? pivotComputationWorkerExecutor
    : synchronousPivotComputationExecutor;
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
    pivotComputationExecutor: getPivotComputationExecutor(),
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
const runtimeReplacementListeners = new Set<SpreadsheetRuntimeInvalidationListener>();

export function getSpreadsheetRuntime(): SpreadsheetRuntime {
  return spreadsheetRuntime;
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

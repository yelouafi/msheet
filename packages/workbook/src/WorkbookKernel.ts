import { DEFAULT_COLS, DEFAULT_ROWS, type DateOrderPreference, type EngineOptions, type FormulaFunctionPack, FormulaFunctionRegistry, type FormulaLanguageSetting, type FormulaRecalcPlan, type Listener, type NumericBackend, type PersistenceAdapter, type PivotComputationExecutor, type PivotComputationTaskHandle, type PivotTableId, PivotTableOrchestrator, type SpreadsheetDocumentState, type WorkbookRuntimeIdentity, createEmptyFormulaRecalcPlan, hasWorksheetQualifierName, normalizeCurrencySetting, normalizeFunctionLanguageSetting, normalizeGridDimension, normalizeSeparatorSetting, numberBackend, synchronousPivotComputationExecutor } from "./workbook-kernel-shared";
import { runtimeMethods, type RuntimeMethods } from "./kernel-runtime-feature";
import { cellsMethods, type CellsMethods } from "./kernel-cells-feature";
import { objectsMethods, type ObjectsMethods } from "./kernel-objects-feature";
import { sheetsMethods, type SheetsMethods } from "./kernel-sheets-feature";
import { tablesMethods, type TablesMethods } from "./kernel-tables-feature";
import { pivotsMethods, type PivotsMethods } from "./kernel-pivots-feature";
import { structureMethods, type StructureMethods } from "./kernel-structure-feature";
import { rangeMoveMethods, type RangeMoveMethods } from "./kernel-range-move-feature";
import type { StructuredReferenceOwnerIndex } from "./projected-structured-reference-mutation";
import { createOwnedNumericBackend } from "./owned-numeric-backend";
import { cloneOwnedFormulaFunctionPacks } from "./owned-formula-function-packs";
export type * from "./workbook-kernel-shared";

export interface WorkbookKernel extends RuntimeMethods, CellsMethods, ObjectsMethods, SheetsMethods, TablesMethods, PivotsMethods, StructureMethods, RangeMoveMethods {}

export class WorkbookKernel {
  readonly runtimeIdentity = Object.freeze({}) as WorkbookRuntimeIdentity;
  state: SpreadsheetDocumentState;
  persistence: PersistenceAdapter | null;
  readonly onListenerError: (error: unknown) => void;
  listeners: Set<Listener> = new Set();
  sheetCounter = 0;
  tableCounter = 0;
  readonly pivotOrchestrator: PivotTableOrchestrator;
  readonly numericBackend: NumericBackend;
  locale: string | undefined;
  functionLanguage: FormulaLanguageSetting;
  dateOrderPreference: DateOrderPreference;
  decimalSeparator: string;
  thousandsSeparator: string;
  currencySymbol: string;
  workbookName: string | undefined;
  customColors: string[] = [];
  readonly hasConfiguredLocale: boolean;
  readonly hasConfiguredFunctionLanguage: boolean;
  readonly hasConfiguredDateOrderPreference: boolean;
  readonly hasConfiguredDecimalSeparator: boolean;
  readonly hasConfiguredThousandsSeparator: boolean;
  readonly hasConfiguredCurrencySymbol: boolean;
  readonly includeDefaultFormulaFunctionPacks: boolean;
  formulaFunctionPacks: readonly FormulaFunctionPack[];
  formulaFunctionRegistry: FormulaFunctionRegistry;
  formulaRecalcPlan: FormulaRecalcPlan = createEmptyFormulaRecalcPlan();
  nextBorderWriteOrder = 1;
  conditionalFormatCounter = 0;
  dataValidationCounter = 0;
  sheetObjectCounter = 0;
  runtimeRevision = 0;
  structuredReferenceOwnerIndexCache: {
    document: SpreadsheetDocumentState;
    functionRegistry: FormulaFunctionRegistry;
    revision: number;
    value: StructuredReferenceOwnerIndex;
  } | null = null;
  readonly deleteCellsAvailabilityCache = new Map<string, boolean>();
  deleteCellsAvailabilityCacheDocument: SpreadsheetDocumentState | null = null;
  deleteCellsAvailabilityCacheRevision = -1;
  defaultGridRows = DEFAULT_ROWS;
  defaultGridCols = DEFAULT_COLS;
  readonly pivotComputationExecutor: PivotComputationExecutor;
  readonly pivotComputationTasks = new Map<
    PivotTableId,
    Set<PivotComputationTaskHandle>
  >();

  constructor(options: EngineOptions = {}) {
      this.persistence = options.persistence ?? null;
      this.onListenerError = options.onListenerError ?? ((error) => {
        console.error("Workbook subscriber failed.", error);
      });
      this.numericBackend = createOwnedNumericBackend(options.numericBackend ?? numberBackend);
      this.pivotComputationExecutor =
        options.pivotComputationExecutor
        ?? synchronousPivotComputationExecutor;
      this.locale = options.locale;
      this.functionLanguage = normalizeFunctionLanguageSetting(options.functionLanguage);
      this.hasConfiguredLocale = options.locale !== undefined;
      this.hasConfiguredFunctionLanguage = options.functionLanguage !== undefined;
      this.dateOrderPreference = options.dateOrderPreference ?? "browser";
      this.decimalSeparator = normalizeSeparatorSetting(options.decimalSeparator);
      this.thousandsSeparator = normalizeSeparatorSetting(options.thousandsSeparator);
      this.currencySymbol = normalizeCurrencySetting(options.currencySymbol);
      this.workbookName = options.workbookName?.trim() || undefined;
      this.includeDefaultFormulaFunctionPacks =
        options.includeDefaultFormulaFunctionPacks
        ?? options.includeBuiltinFormulaFunctionPacks
        ?? true;
      this.formulaFunctionPacks = cloneOwnedFormulaFunctionPacks(
        options.formulaFunctionPacks ?? [],
      );
      this.formulaFunctionRegistry = this.createFormulaFunctionRegistry(this.formulaFunctionPacks);
      this.hasConfiguredDateOrderPreference = options.dateOrderPreference !== undefined;
      this.hasConfiguredDecimalSeparator = options.decimalSeparator !== undefined;
      this.hasConfiguredThousandsSeparator = options.thousandsSeparator !== undefined;
      this.hasConfiguredCurrencySymbol = options.currencySymbol !== undefined;
      this.defaultGridRows = normalizeGridDimension(options.rows, DEFAULT_ROWS);
      this.defaultGridCols = normalizeGridDimension(options.cols, DEFAULT_COLS);
      const initial = this.initState(options.initialDocument);
      if (
        this.workbookName
        && hasWorksheetQualifierName(initial.sheets, this.workbookName)
      ) {
        this.workbookName = undefined;
      }
      const rows = normalizeGridDimension(
        initial.config?.rows ?? options.rows,
        DEFAULT_ROWS,
      );
      const cols = normalizeGridDimension(
        initial.config?.cols ?? options.cols,
        DEFAULT_COLS,
      );
      this.state = {
        ...initial,
        sheets: Object.fromEntries(
          Object.entries(initial.sheets).map(([sheetId, sheet]) => [
            sheetId,
            {
              ...sheet,
              gridRows: normalizeGridDimension(sheet.gridRows, rows),
              gridCols: normalizeGridDimension(sheet.gridCols, cols),
            },
          ]),
        ),
        config: { rows, cols },
      };
      this.pivotOrchestrator = new PivotTableOrchestrator({
        getDocument: () => this.state,
        getDocumentRevision: () => this.runtimeRevision,
        updateDocument: (mutation, mutationOptions) => {
          this.updateDocument(mutation, {
            ...mutationOptions,
            refreshAutomaticPivotSources: false,
          });
        },
        resolveSource: (source) => this.resolvePivotSource(source),
        getFormulaGraph: () => this.formulaRecalcPlan.graph,
        getLocale: () => this.locale,
        planConditionalFormatRuleIds: (count) => (
          this.planConditionalFormatRuleIds(count)
        ),
        commitConditionalFormatRuleIds: (reservation) => {
          this.commitConditionalFormatRuleIds(reservation);
        },
        notifyRuntimeChange: () => this.notify(),
        registerComputationTask: (pivotTableIds, task) => {
          this.registerPivotComputationTask(pivotTableIds, task);
        },
        rebuildFormulaPlan: (document) => this.rebuildFormulaPlan(document),
        numericBackend: this.numericBackend,
      });
      this.syncNextBorderWriteOrder();
      this.syncConditionalFormatCounter();
      this.syncDataValidationCounter();
      this.syncTableCounter();
      this.pivotOrchestrator.syncCounter();
      this.syncSheetObjectCounter();
      this.pivotOrchestrator.rebuildResultStates();
      this.doRecalc();
    }
}

Object.assign(WorkbookKernel.prototype,
  runtimeMethods,
  cellsMethods,
  objectsMethods,
  sheetsMethods,
  tablesMethods,
  pivotsMethods,
  structureMethods,
  rangeMoveMethods,
);

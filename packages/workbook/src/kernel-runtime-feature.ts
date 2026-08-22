import { type CellCoord, type CellData, type CellRangeSnapshot, type CellValue, DEFAULT_COLS, DEFAULT_ROWS, DEFAULT_WORKSHEET_PRINT_SETTINGS, type DateOrderPreference, type DocumentMutationOptions, type DocumentSnapshot, ErrorType, type FormulaFunctionPack, FormulaFunctionRegistry, type FormulaLanguageSetting, type FormulaPivotDataRequest, type Listener, type NamedRange, type NumericBackend, type PersistedState, type PivotSourceDirtiness, type SelectionRange, type SpreadsheetDocumentState, SpreadsheetError, type SpreadsheetSettings, type WorkbookDocument, type Worksheet, boundsContainCoord, boundsToRegion, cellKey, cloneDocument, cloneDocumentCell, clonePivotSources, cloneSheetObjects, cloneSpreadsheetTables, cloneWorksheetPrintSettings, createEmptyFormulaRecalcPlan, createFormulaFunctionRegistry, createPersistedSpreadsheetPivotTables, doBoundsIntersect, getNamedRangeScope, getNamedRangeStorageKey, hasWorksheetQualifierName, isFormulaInput, isValidNamedRangeName, nextDefaultSheetName, normalizeBorderEdge, normalizeBounds, normalizeCurrencySetting, normalizeDataValidationRules, normalizeDocumentCustomColors, normalizeFunctionLanguageSetting, normalizeGridDimension, normalizeLocaleSetting, normalizeNamedRangeKey, normalizeSeparatorSetting, normalizeSheetCellFormats, normalizeSheetConditionalFormats, normalizeWorkbookSheetMetadata, normalizeWorksheetPrintSettings, normalizeWorksheetProtection, parseCellCoordKey, parseInput, rebuildFormulaRecalcPlan, recalculate, refreshCommittedCellInput, rememberDocumentCustomColor, renameNamedRangeQualifierRefsInFormula, resolveFormulaLocale, resolveMergeAnchor, restorePersistedSpreadsheetPivotTables, rewriteConditionalFormatConditionFormulas, rewriteFormulaOperand, syncFormulaRecalcPlanCell } from "./workbook-kernel-shared";
import type { WorkbookKernelContext } from "./workbook-kernel-context";
import type { WorkbookRuntimeIdentity } from "./workbook-kernel-shared";
export const runtimeMethods = {
  subscribe(this: WorkbookKernelContext, listener: Listener): () => void {
    this.listeners.add(listener);
    return () => this.listeners.delete(listener);
  },

  getState(this: WorkbookKernelContext): SpreadsheetDocumentState {
    return this.state;
  },

  getRuntimeRevision(this: WorkbookKernelContext): number {
    return this.runtimeRevision;
  },

  getRuntimeIdentity(this: WorkbookKernelContext): WorkbookRuntimeIdentity {
    return this.runtimeIdentity;
  },

  createDocumentSnapshot(this: WorkbookKernelContext): DocumentSnapshot {
    return cloneDocument(this.state);
  },

  createCellSnapshot(this: WorkbookKernelContext, sheetId: string, row: number, col: number): CellData | undefined {
    const cell = this.state.sheets[sheetId]?.cells[cellKey(row, col)];
    return cell ? cloneDocumentCell(cell) : undefined;
  },

  createCellRangeSnapshot(this: WorkbookKernelContext, sheetId: string, range: SelectionRange): CellRangeSnapshot {
    const sheet = this.state.sheets[sheetId];
    const requestedBounds = normalizeBounds(range);
    let bounds = requestedBounds;
    for (const merge of Object.values(sheet?.merges ?? {})) {
      const mergeBounds = normalizeBounds(merge);
      if (!doBoundsIntersect(requestedBounds, mergeBounds)) continue;
      bounds = {
        topLeft: {
          row: Math.min(bounds.topLeft.row, mergeBounds.topLeft.row),
          col: Math.min(bounds.topLeft.col, mergeBounds.topLeft.col),
        },
        bottomRight: {
          row: Math.max(bounds.bottomRight.row, mergeBounds.bottomRight.row),
          col: Math.max(bounds.bottomRight.col, mergeBounds.bottomRight.col),
        },
      };
    }
    const cells: Record<string, CellData> = {};
    for (const [key, cell] of Object.entries(sheet?.cells ?? {})) {
      const coord = parseCellCoordKey(key);
      if (!coord || !boundsContainCoord(bounds, coord)) continue;
      cells[key] = cloneDocumentCell(cell);
    }
    return {
      cells,
      config: { ...this.state.config },
      range: boundsToRegion(bounds),
      sheetGridSizes: Object.fromEntries(
        Object.entries(this.state.sheets).map(([id, sheet]) => [
          id,
          {
            ...(sheet.gridCols !== undefined ? { gridCols: sheet.gridCols } : {}),
            ...(sheet.gridRows !== undefined ? { gridRows: sheet.gridRows } : {}),
          },
        ]),
      ),
      sheetId,
    };
  },

  canUseCellSnapshotHistory(this: WorkbookKernelContext, sheetId: string): boolean {
    return Boolean(this.state.sheets[sheetId])
      && !Object.values(this.state.tables).some((table) => table.sheetId === sheetId);
  },

  canUseCellRangeSnapshotHistory(this: WorkbookKernelContext, sheetId: string): boolean {
    return this.canUseCellSnapshotHistory(sheetId);
  },

  restoreCellSnapshot(this: WorkbookKernelContext, sheetId: string, row: number, col: number, snapshot: CellData | undefined): boolean {
    if (!this.state.sheets[sheetId]) return false;
    const key = cellKey(row, col);
    const qualifiedKey = `${sheetId}!${key}`;
    this.updateDocument((document) => {
      const sheet = document.sheets[sheetId];
      if (!sheet) return;
      if (snapshot) {
        sheet.cells[key] = cloneDocumentCell(snapshot);
      } else {
        delete sheet.cells[key];
      }
      this.syncFormulaPlanCell(document, sheetId, key);
    }, {
      dirtyFormulaRoots: [qualifiedKey],
      dirtyPivotSourceCells: [qualifiedKey],
    });
    return true;
  },

  restoreCellRangeSnapshot(this: WorkbookKernelContext, snapshot: CellRangeSnapshot): boolean {
    if (!this.state.sheets[snapshot.sheetId]) return false;
    const bounds = normalizeBounds(snapshot.range);
    this.updateDocument((document) => {
      const sheet = document.sheets[snapshot.sheetId];
      if (!sheet) return;
      for (const key of Object.keys(sheet.cells)) {
        const coord = parseCellCoordKey(key);
        if (coord && boundsContainCoord(bounds, coord)) {
          delete sheet.cells[key];
        }
      }
      for (const [key, cell] of Object.entries(snapshot.cells)) {
        sheet.cells[key] = cloneDocumentCell(cell);
      }
      document.config = { ...snapshot.config };
      for (const [id, gridSize] of Object.entries(snapshot.sheetGridSizes)) {
        const target = document.sheets[id];
        if (!target) continue;
        if (gridSize.gridRows === undefined) {
          delete target.gridRows;
        } else {
          target.gridRows = gridSize.gridRows;
        }
        if (gridSize.gridCols === undefined) {
          delete target.gridCols;
        } else {
          target.gridCols = gridSize.gridCols;
        }
      }
    }, {
      dirtyPivotSourceRanges: [{
        sheetId: snapshot.sheetId,
        range: snapshot.range,
      }],
      formulaPlan: "rebuild",
    });
    return true;
  },

  createWorkbookDocument(this: WorkbookKernelContext): WorkbookDocument {
    const snapshot = cloneDocument(this.state);
    return {
      sheets: snapshot.sheets,
      sheetOrder: snapshot.sheetOrder,
      config: { ...snapshot.config },
      namedRanges: snapshot.namedRanges,
      tables: snapshot.tables,
      pivotSources: snapshot.pivotSources ?? {},
      pivotTables: createPersistedSpreadsheetPivotTables(snapshot.pivotTables),
      sheetObjects: snapshot.sheetObjects ?? {},
      locale: this.locale,
      functionLanguage: this.functionLanguage,
      dateOrderPreference: this.dateOrderPreference,
      decimalSeparator: this.decimalSeparator,
      thousandsSeparator: this.thousandsSeparator,
      currencySymbol: this.currencySymbol,
      customColors: [...this.customColors],
    };
  },

  createPersistedState(this: WorkbookKernelContext): PersistedState {
    return this.createWorkbookDocument();
  },

  updateDocument(this: WorkbookKernelContext, action: (document: SpreadsheetDocumentState) => void, options: DocumentMutationOptions = {}): void {
    action(this.state);
    if (options.formulaPlan === "rebuild") {
      this.rebuildFormulaPlan(this.state);
    }
    const shouldRecalc = options.recalc ?? true;
    if (shouldRecalc) {
      this.doRecalc(options.dirtyFormulaRoots);
    }
    let filtersChanged = false;
    if (options.reapplyFilters ?? true) {
      filtersChanged = this.reapplyFiltersForDocument(this.state);
    }
    if (filtersChanged) {
      this.doRecalc();
    }
    const pivotSourceDirtiness = this.collectPivotSourceDirtiness(options);
    this.state = {
      ...this.state,
      sheets: { ...this.state.sheets },
      sheetOrder: [...this.state.sheetOrder],
      namedRanges: { ...this.state.namedRanges },
      tables: { ...this.state.tables },
      pivotSources: { ...this.state.pivotSources },
      pivotTables: { ...this.state.pivotTables },
      sheetObjects: { ...this.state.sheetObjects },
      config: { ...this.state.config },
    };
    this.notify();
    this.persistState();
    if (
      (options.refreshAutomaticPivotSources ?? true)
      && pivotSourceDirtiness
    ) {
      this.pivotOrchestrator.scheduleAutomaticSourcesRefresh(
        pivotSourceDirtiness,
        this.pivotComputationExecutor,
      );
    }
  },

  collectPivotSourceDirtiness(this: WorkbookKernelContext, options: DocumentMutationOptions): PivotSourceDirtiness | null {
    if (options.invalidateAllPivotSources) return { all: true };

    const cellKeys = new Set(options.dirtyPivotSourceCells ?? []);
    const pending = [...(options.dirtyFormulaRoots ?? [])];
    if (pending.length > 0 && (options.recalc ?? true)) {
      pending.push(...this.formulaRecalcPlan.volatileKeys);
    }
    const visitedFormulaKeys = new Set<string>();
    for (let index = 0; index < pending.length; index += 1) {
      const key = pending[index]!;
      if (visitedFormulaKeys.has(key)) continue;
      visitedFormulaKeys.add(key);
      cellKeys.add(key);
      for (const dependent of this.formulaRecalcPlan.dependents.get(key) ?? []) {
        if (!visitedFormulaKeys.has(dependent)) pending.push(dependent);
      }
    }

    const tableIds = new Set(options.dirtyPivotSourceTableIds ?? []);
    const ranges = options.dirtyPivotSourceRanges?.map((dirtyRange) => ({
      sheetId: dirtyRange.sheetId,
      range: {
        start: { ...dirtyRange.range.start },
        end: { ...dirtyRange.range.end },
      },
    })) ?? [];
    return cellKeys.size > 0 || tableIds.size > 0 || ranges.length > 0
      ? { cellKeys, tableIds, ranges }
      : null;
  },

  replaceDocument(this: WorkbookKernelContext, snapshot: DocumentSnapshot): void {
    const restoredDocument = cloneDocument(snapshot);
    normalizeWorkbookSheetMetadata(
      restoredDocument.sheets,
      restoredDocument.sheetOrder,
      restoredDocument.config,
    );
    this.state = {
      ...this.state,
      ...restoredDocument,
    };
    this.syncNextBorderWriteOrder();
    this.syncConditionalFormatCounter();
    this.syncTableCounter();
    this.pivotOrchestrator.syncCounter();
    this.syncSheetObjectCounter();
    this.rebuildFormulaPlan(this.state);
    this.doRecalc();
    this.reapplyFiltersForDocument(this.state);
    this.pivotOrchestrator.rebuildResultStates();
    this.doRecalc();
    this.notify();
    this.persistState();
  },

  ensureGridSize(this: WorkbookKernelContext, rows: number, cols: number): boolean {
    const nextRows = normalizeGridDimension(rows, this.state.config.rows);
    const nextCols = normalizeGridDimension(cols, this.state.config.cols);
    if (
      nextRows <= this.state.config.rows
      && nextCols <= this.state.config.cols
    ) {
      return false;
    }

    this.updateDocument((document) => {
      for (const sheet of Object.values(document.sheets)) {
        sheet.gridRows = Math.max(
          normalizeGridDimension(sheet.gridRows, document.config.rows),
          nextRows,
        );
        sheet.gridCols = Math.max(
          normalizeGridDimension(sheet.gridCols, document.config.cols),
          nextCols,
        );
      }
      document.config = {
        rows: Math.max(document.config.rows, nextRows),
        cols: Math.max(document.config.cols, nextCols),
      };
    }, { recalc: false, reapplyFilters: false });

    return true;
  },

  getSheetGridSize(this: WorkbookKernelContext, sheetId: string): { rows: number; cols: number } {
    const sheet = this.state.sheets[sheetId];
    return {
      rows: normalizeGridDimension(sheet?.gridRows, this.state.config.rows),
      cols: normalizeGridDimension(sheet?.gridCols, this.state.config.cols),
    };
  },

  ensureSheetGridSize(this: WorkbookKernelContext, sheetId: string, rows: number, cols: number): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return false;

    const current = this.getSheetGridSize(sheetId);
    const nextRows = normalizeGridDimension(rows, current.rows);
    const nextCols = normalizeGridDimension(cols, current.cols);
    if (nextRows <= current.rows && nextCols <= current.cols) return false;

    this.updateDocument((document) => {
      this.expandSheetGridSizeInDocument(document, sheetId, nextRows, nextCols);
    }, { recalc: false, reapplyFilters: false });

    return true;
  },

  expandSheetGridSizeInDocument(this: WorkbookKernelContext, document: SpreadsheetDocumentState, sheetId: string, rows: number, cols: number): boolean {
    const target = document.sheets[sheetId];
    if (!target) return false;
    const previousRows = document.config.rows;
    const previousCols = document.config.cols;
    const currentRows = normalizeGridDimension(target.gridRows, previousRows);
    const currentCols = normalizeGridDimension(target.gridCols, previousCols);
    const nextRows = normalizeGridDimension(rows, currentRows);
    const nextCols = normalizeGridDimension(cols, currentCols);
    if (nextRows <= currentRows && nextCols <= currentCols) return false;

    for (const candidate of Object.values(document.sheets)) {
      candidate.gridRows = normalizeGridDimension(candidate.gridRows, previousRows);
      candidate.gridCols = normalizeGridDimension(candidate.gridCols, previousCols);
    }
    target.gridRows = Math.max(target.gridRows ?? previousRows, nextRows);
    target.gridCols = Math.max(target.gridCols ?? previousCols, nextCols);
    document.config = {
      rows: Math.max(previousRows, target.gridRows),
      cols: Math.max(previousCols, target.gridCols),
    };
    return true;
  },

  notify(this: WorkbookKernelContext): void {
    this.runtimeRevision += 1;
    for (const fn of this.listeners) {
      try {
        fn();
      } catch (error) {
        try {
          this.onListenerError(error);
        } catch (reportingError) {
          // A host reporter is itself observational. It must not prevent later
          // subscribers from observing an already committed workbook state.
          console.error("Workbook listener-error reporter failed.", reportingError);
        }
      }
    }
  },

  resolveSheetCoord(this: WorkbookKernelContext, sheet: Worksheet | undefined, coord: CellCoord): CellCoord {
    return resolveMergeAnchor(sheet, coord);
  },

  createSheet(this: WorkbookKernelContext, id: string, name: string): Worksheet {
    return {
      id,
      name,
      visibility: "visible",
      showGridlines: true,
      gridRows: this.defaultGridRows,
      gridCols: this.defaultGridCols,
      cells: {},
      borderEdges: {},
      merges: {},
      columnWidths: {},
      rowHeights: {},
      hiddenColumns: {},
      hiddenRows: {},
      filteredRows: {},
      rowGroups: [],
      columnGroups: [],
      frozenRows: 0,
      frozenColumns: 0,
      printSettings: cloneWorksheetPrintSettings(DEFAULT_WORKSHEET_PRINT_SETTINGS),
    };
  },

  initState(this: WorkbookKernelContext): Pick<
    SpreadsheetDocumentState,
    | "sheets"
    | "sheetOrder"
    | "namedRanges"
    | "tables"
    | "pivotSources"
    | "pivotTables"
    | "sheetObjects"
  > & {
    config?: { rows?: number; cols?: number };
  } {
    const persisted = this.persistence?.load() ?? null;
    if (persisted) {
      if (!this.hasConfiguredLocale) {
        this.locale = persisted.locale ? normalizeLocaleSetting(persisted.locale) : undefined;
      }
      if (!this.hasConfiguredFunctionLanguage) {
        this.functionLanguage = normalizeFunctionLanguageSetting(persisted.functionLanguage);
      }
      if (!this.hasConfiguredDateOrderPreference) {
        this.dateOrderPreference = persisted.dateOrderPreference ?? "browser";
      }
      if (!this.hasConfiguredDecimalSeparator) {
        this.decimalSeparator = normalizeSeparatorSetting(persisted.decimalSeparator);
      }
      if (!this.hasConfiguredThousandsSeparator) {
        this.thousandsSeparator = normalizeSeparatorSetting(persisted.thousandsSeparator);
      }
      if (!this.hasConfiguredCurrencySymbol) {
        this.currencySymbol = normalizeCurrencySetting(persisted.currencySymbol);
      }
      this.customColors = normalizeDocumentCustomColors(persisted.customColors);
      const persistedPrintLimits = {
        rows: normalizeGridDimension(persisted.config?.rows, DEFAULT_ROWS),
        cols: normalizeGridDimension(persisted.config?.cols, DEFAULT_COLS),
      };
      normalizeWorkbookSheetMetadata(
        persisted.sheets as Record<string, Worksheet>,
        persisted.sheetOrder,
        persistedPrintLimits,
      );
      for (const sheet of Object.values(persisted.sheets)) {
        sheet.borderEdges ??= {};
        sheet.merges ??= {};
        sheet.hiddenColumns ??= {};
        sheet.hiddenRows ??= {};
        sheet.filteredRows ??= {};
        sheet.rowGroups ??= [];
        sheet.columnGroups ??= [];
        sheet.printSettings = normalizeWorksheetPrintSettings(
          sheet.printSettings,
          persistedPrintLimits,
        );
        sheet.protection = normalizeWorksheetProtection(
          sheet.protection,
          persistedPrintLimits,
        );
        normalizeSheetCellFormats(sheet as Worksheet);
        this.normalizeSheetConditionalFormats(sheet as Worksheet, {
          functionRegistry: this.formulaFunctionRegistry,
        });
        sheet.dataValidationRules = normalizeDataValidationRules(
          sheet.dataValidationRules,
        );
        for (const cell of Object.values(sheet.cells)) {
          const persistedCell = cell as CellData;
          if (persistedCell.source && persistedCell.source.kind !== "formula") {
            refreshCommittedCellInput(
              persistedCell,
              this.locale,
              this.dateOrderPreference,
              this.decimalSeparator,
              this.functionLanguage,
              this.formulaFunctionRegistry,
            );
            continue;
          }

          parseInput(
            persistedCell,
            this.numericBackend,
            this.locale,
            this.dateOrderPreference,
            this.decimalSeparator,
            this.thousandsSeparator,
            this.functionLanguage,
            "canonical",
            this.formulaFunctionRegistry,
          );
        }
      }
      const restoredSheets = persisted.sheets as Record<string, Worksheet>;
      if (
        this.workbookName
        && hasWorksheetQualifierName(restoredSheets, this.workbookName)
      ) {
        this.workbookName = undefined;
      }
      const restoredNamedRanges: Record<string, NamedRange> = {};
      for (const namedRange of Object.values(persisted.namedRanges ?? {})) {
        const scope = getNamedRangeScope(namedRange);
        if (
          !isValidNamedRangeName(namedRange.name)
          || (!namedRange.referenceError && !restoredSheets[namedRange.sheetId])
          || (scope.kind === "worksheet" && !restoredSheets[scope.sheetId])
        ) continue;
        restoredNamedRanges[getNamedRangeStorageKey(namedRange.name, scope)] = {
          ...namedRange,
          start: { ...namedRange.start },
          end: { ...namedRange.end },
          ...(namedRange.scope?.kind === "worksheet"
            ? { scope: { kind: "worksheet", sheetId: namedRange.scope.sheetId } }
            : namedRange.scope?.kind === "workbook"
              ? { scope: { kind: "workbook" } }
              : {}),
          ...(namedRange.source ? { source: { ...namedRange.source } } : {}),
          ...(namedRange.baseCell ? { baseCell: { ...namedRange.baseCell } } : {}),
        };
      }
      const restoredTables = cloneSpreadsheetTables(persisted.tables);
      const restoredPivotSources = clonePivotSources(persisted.pivotSources);
      const restoredPivotTables = restorePersistedSpreadsheetPivotTables(
        persisted.pivotTables,
      );
      const restoredSheetObjects = cloneSheetObjects(persisted.sheetObjects);
      this.rebuildFormulaPlan({
        sheets: restoredSheets,
        sheetOrder: persisted.sheetOrder,
        namedRanges: restoredNamedRanges,
        tables: restoredTables,
      });
      this.formulaRecalcPlan = recalculate(
        restoredSheets,
        persisted.sheetOrder,
        this.numericBackend,
        {
          locale: this.locale,
          dateOrderPreference: this.dateOrderPreference,
          decimalSeparator: this.decimalSeparator,
          thousandsSeparator: this.thousandsSeparator,
          namedRanges: restoredNamedRanges,
          tables: restoredTables,
          formulaPlan: this.formulaRecalcPlan,
          functionRegistry: this.formulaFunctionRegistry,
          workbookName: this.workbookName,
        },
      );
      this.reapplyFiltersForDocument({
        sheets: restoredSheets,
        tables: restoredTables,
      });
      this.sheetCounter = persisted.sheetOrder.length;
      return {
        sheets: persisted.sheets as Record<string, Worksheet>,
        sheetOrder: persisted.sheetOrder,
        namedRanges: restoredNamedRanges,
        tables: restoredTables,
        pivotSources: restoredPivotSources,
        pivotTables: restoredPivotTables,
        sheetObjects: restoredSheetObjects,
        config: persisted.config,
      };
    }

    this.customColors = [];
    const id = this.nextSheetId();
    const name = nextDefaultSheetName({}, 1, this.workbookName);
    this.formulaRecalcPlan = createEmptyFormulaRecalcPlan();
    return {
      sheets: { [id]: this.createSheet(id, name) },
      sheetOrder: [id],
      namedRanges: {},
      tables: {},
      pivotSources: {},
      pivotTables: {},
      sheetObjects: {},
    };
  },

  persistState(this: WorkbookKernelContext): void {
    if (!this.persistence) return;
    if (this.persistence.scheduleSave) {
      this.persistence.scheduleSave(() => this.createPersistedState());
      return;
    }
    this.persistence.save(this.createPersistedState());
  },

  doRecalc(this: WorkbookKernelContext, dirtyRoots?: Iterable<string>): void {
    this.formulaRecalcPlan = recalculate(this.state.sheets, this.state.sheetOrder, this.numericBackend, {
      locale: this.locale,
      dateOrderPreference: this.dateOrderPreference,
      decimalSeparator: this.decimalSeparator,
      thousandsSeparator: this.thousandsSeparator,
      namedRanges: this.state.namedRanges,
      tables: this.state.tables,
      formulaPlan: this.formulaRecalcPlan,
      dirtyRoots,
      functionRegistry: this.formulaFunctionRegistry,
      workbookName: this.workbookName,
      virtualCellProvider: {
        getCellData: (sheetId, row, col) => (
          this.getPivotGeneratedCellData(sheetId, row, col)
        ),
      },
      resolvePivotData: (request) => this.resolveFormulaPivotData(request),
    });
  },

  resolveFormulaPivotData(this: WorkbookKernelContext, request: FormulaPivotDataRequest): CellValue {
    const sheetId = this.state.sheets[request.pivotTable.sheet]
      ? request.pivotTable.sheet
      : Object.values(this.state.sheets).find(
          (sheet) => sheet.name === request.pivotTable.sheet,
        )?.id;
    if (!sheetId) return new SpreadsheetError(ErrorType.REF);

    const result = this.getPivotTableDataAtCell(
      sheetId,
      request.pivotTable.row,
      request.pivotTable.col,
      {
        dataField: request.dataField,
        items: request.items,
      },
    );
    if (result.ok) return result.value;

    const isFieldError = result.error.code === "unknownField"
      || result.error.code === "ambiguousField"
      || result.error.code === "duplicateField";
    return new SpreadsheetError(
      isFieldError ? ErrorType.VALUE : ErrorType.REF,
      result.error.message,
    );
  },

  getNumericBackend(this: WorkbookKernelContext): NumericBackend {
    return this.numericBackend;
  },

  getLocale(this: WorkbookKernelContext): string | undefined {
    return this.locale;
  },

  getWorkbookName(this: WorkbookKernelContext): string | undefined {
    return this.workbookName;
  },

  setWorkbookName(this: WorkbookKernelContext, name: string | null | undefined): boolean {
    const nextName = name?.trim() || undefined;
    if (nextName === this.workbookName) return false;
    if (nextName && hasWorksheetQualifierName(this.state.sheets, nextName)) {
      return false;
    }
    const previousName = this.workbookName;
    this.workbookName = nextName;

    if (previousName && nextName) {
      const previousKey = normalizeNamedRangeKey(previousName);
      const qualifierResolvesToWorksheet = Object.values(this.state.sheets).some(
        (sheet) => normalizeNamedRangeKey(sheet.name) === previousKey,
      );
      if (!qualifierResolvesToWorksheet) {
        this.updateDocument((document) => {
          const rewriteFormula = (formula: string): string => (
            renameNamedRangeQualifierRefsInFormula(
              formula,
              previousName,
              nextName,
              {
                locale: this.locale,
                decimalSeparator: this.decimalSeparator,
                functionRegistry: this.formulaFunctionRegistry,
                shouldRename: ({ name: referencedName }) => Boolean(
                  document.namedRanges[getNamedRangeStorageKey(referencedName)],
                ),
              },
            )
          );

          for (const definedName of Object.values(document.namedRanges)) {
            if (definedName.refersTo) {
              definedName.refersTo = rewriteFormula(definedName.refersTo);
            }
          }

          for (const sheet of Object.values(document.sheets)) {
            for (const cell of Object.values(sheet.cells)) {
              const nextInput = rewriteFormula(cell.input);
              if (nextInput === cell.input) continue;
              cell.input = nextInput;
              parseInput(
                cell,
                this.numericBackend,
                this.locale,
                this.dateOrderPreference,
                this.decimalSeparator,
                this.thousandsSeparator,
                this.functionLanguage,
                "canonical",
                this.formulaFunctionRegistry,
              );
            }

            for (const rule of sheet.dataValidationRules ?? []) {
              if (rule.condition.kind === "customFormula") {
                rule.condition.formula = rewriteFormula(rule.condition.formula);
              } else if (rule.condition.kind === "number") {
                rule.condition.operand = rewriteFormulaOperand(
                  rule.condition.operand,
                  rewriteFormula,
                );
                if (rule.condition.operand2) {
                  rule.condition.operand2 = rewriteFormulaOperand(
                    rule.condition.operand2,
                    rewriteFormula,
                  );
                }
              }
            }

            if (sheet.conditionalFormats) {
              sheet.conditionalFormats = sheet.conditionalFormats.map((rule) => ({
                ...rule,
                condition: rewriteConditionalFormatConditionFormulas(
                  rule.condition,
                  rewriteFormula,
                ),
              }));
            }
          }

          for (const table of Object.values(document.tables)) {
            for (const column of table.columns) {
              if (column.calculatedFormula) {
                column.calculatedFormula = rewriteFormula(column.calculatedFormula);
              }
              if (column.total?.customFormula) {
                column.total = {
                  ...column.total,
                  customFormula: rewriteFormula(column.total.customFormula),
                };
              }
            }
          }
        }, { formulaPlan: "rebuild", invalidateAllPivotSources: true });
        return true;
      }
    }

    this.rebuildFormulaPlan(this.state);
    this.doRecalc();
    this.notify();
    return true;
  },

  getFunctionLanguage(this: WorkbookKernelContext): FormulaLanguageSetting {
    return this.functionLanguage;
  },

  getResolvedFunctionLanguage(this: WorkbookKernelContext) {
    return resolveFormulaLocale({
      locale: this.locale,
      functionLanguage: this.functionLanguage,
    });
  },

  getDateOrderPreference(this: WorkbookKernelContext): DateOrderPreference {
    return this.dateOrderPreference;
  },

  getSettings(this: WorkbookKernelContext): SpreadsheetSettings {
    return {
      locale: this.locale ?? normalizeLocaleSetting(undefined),
      functionLanguage: this.functionLanguage,
      dateOrderPreference: this.dateOrderPreference,
      decimalSeparator: this.decimalSeparator,
      thousandsSeparator: this.thousandsSeparator,
      currencySymbol: this.currencySymbol,
    };
  },

  getCustomColors(this: WorkbookKernelContext): string[] {
    return [...this.customColors];
  },

  getFormulaFunctionRegistry(this: WorkbookKernelContext): FormulaFunctionRegistry {
    return this.formulaFunctionRegistry;
  },

  setFormulaFunctionPacks(this: WorkbookKernelContext, packs: readonly FormulaFunctionPack[]): void {
    if (
      packs.length === this.formulaFunctionPacks.length
      && packs.every((pack, index) => pack === this.formulaFunctionPacks[index])
    ) {
      return;
    }

    this.formulaFunctionPacks = [...packs];
    this.formulaFunctionRegistry = this.createFormulaFunctionRegistry(this.formulaFunctionPacks);
    this.updateDocument((document) => {
      this.refreshDocumentFormulaRegistry(document);
      this.rebuildFormulaPlan(document);
    }, { formulaPlan: "preserve", invalidateAllPivotSources: true });
  },

  rememberCustomColor(this: WorkbookKernelContext, color: string): void {
    const nextCustomColors = rememberDocumentCustomColor(this.customColors, color);
    if (
      nextCustomColors.length === this.customColors.length
      && nextCustomColors.every((value, index) => value === this.customColors[index])
    ) {
      return;
    }

    this.customColors = nextCustomColors;
    this.notify();
    this.persistState();
  },

  setSettings(this: WorkbookKernelContext, settings: Partial<SpreadsheetSettings>): void {
    const nextLocale = settings.locale === undefined
      ? this.locale
      : normalizeLocaleSetting(settings.locale);
    const nextFunctionLanguage = settings.functionLanguage === undefined
      ? this.functionLanguage
      : normalizeFunctionLanguageSetting(settings.functionLanguage);
    const nextDateOrderPreference = settings.dateOrderPreference ?? this.dateOrderPreference;
    const nextDecimalSeparator = settings.decimalSeparator === undefined
      ? this.decimalSeparator
      : normalizeSeparatorSetting(settings.decimalSeparator);
    const nextThousandsSeparator = settings.thousandsSeparator === undefined
      ? this.thousandsSeparator
      : normalizeSeparatorSetting(settings.thousandsSeparator);
    const nextCurrencySymbol = settings.currencySymbol === undefined
      ? this.currencySymbol
      : normalizeCurrencySetting(settings.currencySymbol);

    if (
      this.locale === nextLocale &&
      this.functionLanguage === nextFunctionLanguage &&
      this.dateOrderPreference === nextDateOrderPreference &&
      this.decimalSeparator === nextDecimalSeparator &&
      this.thousandsSeparator === nextThousandsSeparator &&
      this.currencySymbol === nextCurrencySymbol
    ) {
      return;
    }

    this.locale = nextLocale;
    this.functionLanguage = nextFunctionLanguage;
    this.dateOrderPreference = nextDateOrderPreference;
    this.decimalSeparator = nextDecimalSeparator;
    this.thousandsSeparator = nextThousandsSeparator;
    this.currencySymbol = nextCurrencySymbol;

    this.updateDocument((document) => {
      for (const sheet of Object.values(document.sheets)) {
        for (const cell of Object.values(sheet.cells)) {
          if (!cell.source || cell.source.kind === "text" || cell.source.kind === "formula") {
            continue;
          }

          refreshCommittedCellInput(
            cell,
            nextLocale,
            this.dateOrderPreference,
            this.decimalSeparator,
            this.functionLanguage,
            this.formulaFunctionRegistry,
          );
        }
      }
    }, { formulaPlan: "preserve", invalidateAllPivotSources: true });
  },

  setDateOrderPreference(this: WorkbookKernelContext, dateOrderPreference: DateOrderPreference): void {
    this.setSettings({ dateOrderPreference });
  },

  rebuildFormulaPlan(this: WorkbookKernelContext, document: Pick<SpreadsheetDocumentState, "sheets" | "sheetOrder" | "namedRanges" | "tables">): void {
    this.formulaRecalcPlan = rebuildFormulaRecalcPlan(
      document.sheets,
      document.sheetOrder,
      document.namedRanges,
      this.formulaFunctionRegistry,
      document.tables,
      this.workbookName,
    );
  },

  syncFormulaPlanCell(this: WorkbookKernelContext, document: Pick<SpreadsheetDocumentState, "sheets" | "sheetOrder" | "namedRanges" | "tables">, sheetId: string, coord: string): void {
    syncFormulaRecalcPlanCell(
      this.formulaRecalcPlan,
      document.sheets,
      document.sheetOrder,
      document.namedRanges,
      document.tables,
      sheetId,
      coord,
      this.formulaFunctionRegistry,
      this.workbookName,
    );
  },

  createFormulaFunctionRegistry(this: WorkbookKernelContext, packs: readonly FormulaFunctionPack[]): FormulaFunctionRegistry {
    return createFormulaFunctionRegistry(packs, {
      includeDefaultPacks: this.includeDefaultFormulaFunctionPacks,
    });
  },

  refreshDocumentFormulaRegistry(this: WorkbookKernelContext, document: SpreadsheetDocumentState): void {
    for (const sheet of Object.values(document.sheets)) {
      normalizeSheetConditionalFormats(sheet, {
        functionRegistry: this.formulaFunctionRegistry,
      });
      for (const cell of Object.values(sheet.cells)) {
        if (!isFormulaInput(cell.input)) continue;
        parseInput(
          cell,
          this.numericBackend,
          this.locale,
          this.dateOrderPreference,
          this.decimalSeparator,
          this.thousandsSeparator,
          this.functionLanguage,
          "canonical",
          this.formulaFunctionRegistry,
        );
      }
    }
  },

  syncNextBorderWriteOrder(this: WorkbookKernelContext): void {
    let maxOrder = 0;
    for (const sheet of Object.values(this.state.sheets)) {
      for (const edge of Object.values(sheet.borderEdges)) {
        const normalized = normalizeBorderEdge(edge);
        maxOrder = Math.max(
          maxOrder,
          normalized.start?.order ?? 0,
          normalized.end?.order ?? 0,
        );
      }
    }
    this.nextBorderWriteOrder = maxOrder + 1;
  },

  nextConditionalFormatRuleId(this: WorkbookKernelContext): string {
    this.conditionalFormatCounter += 1;
    return `cf-${this.conditionalFormatCounter}`;
  },

  syncConditionalFormatCounter(this: WorkbookKernelContext): void {
    let maxId = 0;
    for (const sheet of Object.values(this.state.sheets)) {
      for (const rule of sheet.conditionalFormats ?? []) {
        const match = rule.id.match(/^cf-(\d+)$/);
        if (!match) continue;
        maxId = Math.max(maxId, Number.parseInt(match[1], 10));
      }
    }
    this.conditionalFormatCounter = Math.max(this.conditionalFormatCounter, maxId);
  },

  nextDataValidationId(this: WorkbookKernelContext): string {
    this.dataValidationCounter += 1;
    return `dv-${this.dataValidationCounter}`;
  },

  syncDataValidationCounter(this: WorkbookKernelContext): void {
    let maxId = 0;
    for (const sheet of Object.values(this.state.sheets)) {
      for (const rule of sheet.dataValidationRules ?? []) {
        const match = rule.id.match(/^dv-(\d+)$/);
        if (!match) continue;
        maxId = Math.max(maxId, Number.parseInt(match[1]!, 10));
      }
    }
    this.dataValidationCounter = Math.max(this.dataValidationCounter, maxId);
  },

  syncTableCounter(this: WorkbookKernelContext): void {
    let maxId = 0;
    for (const table of Object.values(this.state.tables)) {
      const match = table.id.match(/^table_(\d+)$/);
      if (!match) continue;
      maxId = Math.max(maxId, Number.parseInt(match[1], 10));
    }
    this.tableCounter = Math.max(this.tableCounter, maxId);
  },

  nextSheetObjectId(this: WorkbookKernelContext): string {
    this.sheetObjectCounter += 1;
    return `sheet-object-${this.sheetObjectCounter}`;
  },

  syncSheetObjectCounter(this: WorkbookKernelContext): void {
    let maxId = 0;
    for (const object of Object.values(this.state.sheetObjects)) {
      const match = object.id.match(/^sheet-object-(\d+)$/);
      if (!match) continue;
      maxId = Math.max(maxId, Number.parseInt(match[1], 10));
    }
    this.sheetObjectCounter = Math.max(this.sheetObjectCounter, maxId);
  },

  getNextSheetObjectZIndex(this: WorkbookKernelContext, sheetId: string): number {
    let maxZIndex = 0;
    for (const object of Object.values(this.state.sheetObjects)) {
      if (object.sheetId !== sheetId) continue;
      maxZIndex = Math.max(maxZIndex, object.zIndex);
    }
    return maxZIndex + 1;
  },
};
export type RuntimeMethods = typeof runtimeMethods;

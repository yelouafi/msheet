import { type CellCoord, type CellData, type CellRange, type CellValue, type CellWriteResult, type ChartSheetObjectSpec, type ConditionalFormatRule, type DataValidationOperand, type DataValidationRule, type DefinedNameFormulaInput, ErrorType, type MergeInfo, type NamedRange, type NamedRangeInput, type NamedRangeScope, type PivotDefinition, type PivotSource, type RectBounds, type SelectionRange, type SheetObject, SpreadsheetError, type SpreadsheetFindMatch, type SpreadsheetFindNextResult, type SpreadsheetFindOptions, type SpreadsheetGoToResult, type SpreadsheetPivotTable, type SpreadsheetSpecialCellKind, type SpreadsheetSpecialCellOptions, type SpreadsheetTable, type Worksheet, type WorksheetCurrentRegionWithinCellLimitResult, type WorksheetPrintSettings, type WorksheetProtection, type WorksheetVisibility, canonicalizeFormulaInput, cellKey, cloneDocument, clonePivotDefinition, clonePivotSource, cloneSheetObject, cloneSpreadsheetPivotTable, cloneSpreadsheetTables, cloneWorksheet, cloneWorksheetPrintSettings, cloneWorksheetProtection, createNamedRange, expandBoundsToMergedRegions, findNextSpreadsheetCell, findSpreadsheetCells, findWorksheetCellsByKind, findWorksheetVisibleCells, getFormulaExpression, getNamedRangeScope, getNamedRangeStorageKey, getWorksheetCurrentRegion, getWorksheetCurrentRegionWithinCellLimit, getWorksheetLastUsedCell, getWorksheetUsedRange, invalidateSheetRefsInFormula, isValidNamedRangeName, lookupMergeInfo, nextCopyName, nextDefaultSheetName, normalizeBounds, normalizeDocumentColor, normalizeNamedRangeKey, normalizeWorksheetPrintSettings, normalizeWorksheetProtection, parseFormula, parseInput, rebuildFormulaRecalcPlan, recalculate, remapCopiedChartSpec, renameNamedRangeFormulaOperand, renameNamedRangeInConditionalFormatCondition, renameNamedRangeRefsInFormula, renameSheetRefsInFormula, renameTableRefsInFormula, resolveNamedRange, resolveSpreadsheetGoToTarget, rewriteConditionalFormatConditionFormulas, rewriteFormulaOperand, tokenizeFormula } from "./workbook-kernel-shared";
import type { WorkbookKernelContext } from "./workbook-kernel-context";
import { nextGeneratedIdOrdinal } from "./generated-id";
import { areRangesContainedByGrid } from "./workbook-document-validation";
export const sheetsMethods = {
  addSheet(this: WorkbookKernelContext): string {
    const id = this.nextSheetId();
    const name = nextDefaultSheetName(
      this.state.sheets,
      this.state.sheetOrder.length + 1,
      this.workbookName,
    );
    const sheet = this.createSheet(id, name);

    this.updateDocument((document) => {
      document.sheets[id] = sheet;
      document.sheetOrder.push(id);
      this.rebuildFormulaPlan(document);
    });

    return id;
  },

  duplicateSheet(this: WorkbookKernelContext, sheetId: string, targetIndex?: number): string | null {
    const sourceSheet = this.state.sheets[sheetId];
    const sourceIndex = this.state.sheetOrder.indexOf(sheetId);
    if (!sourceSheet || sourceIndex < 0) return null;

    const insertionIndex = targetIndex ?? sourceIndex + 1;
    if (
      !Number.isInteger(insertionIndex)
      || insertionIndex < 0
      || insertionIndex > this.state.sheetOrder.length
    ) {
      return null;
    }

    let plannedSheetCounter = this.sheetCounter;
    let plannedTableCounter = this.tableCounter;
    let plannedConditionalFormatCounter = this.conditionalFormatCounter;
    let plannedDataValidationCounter = this.dataValidationCounter;
    let plannedSheetObjectCounter = this.sheetObjectCounter;
    plannedSheetCounter = nextGeneratedIdOrdinal(plannedSheetCounter, "Worksheet");
    const copiedSheetId = `sheet_${plannedSheetCounter}`;
    const usedSheetNames = new Set(
      Object.values(this.state.sheets).map((sheet) => sheet.name.toUpperCase()),
    );
    if (this.workbookName) {
      usedSheetNames.add(normalizeNamedRangeKey(this.workbookName));
    }
    const copiedSheetName = nextCopyName(sourceSheet.name, usedSheetNames, " (");
    const copiedSheet = cloneWorksheet(sourceSheet);
    copiedSheet.id = copiedSheetId;
    copiedSheet.name = copiedSheetName;
    copiedSheet.visibility = "visible";

    const rewriteRangeSheetName = (range: CellRange): void => {
      if (range.sheet === sourceSheet.name) range.sheet = copiedSheetName;
    };
    if (copiedSheet.filters?.range) {
      rewriteRangeSheetName(copiedSheet.filters.range);
    }
    for (const range of copiedSheet.printSettings?.printArea ?? []) {
      rewriteRangeSheetName(range);
    }

    const copiedTableIds = new Map<string, string>();
    const copiedTableNames = new Map<string, string>();
    const copiedTables: Record<string, SpreadsheetTable> = {};
    const usedTableNames = new Set(
      [
        ...Object.values(this.state.tables).map((table) => table.name.toUpperCase()),
        ...Object.values(this.state.namedRanges).map((range) => range.name.toUpperCase()),
      ],
    );
    for (const sourceTable of Object.values(this.state.tables)) {
      if (sourceTable.sheetId !== sheetId) continue;
      plannedTableCounter = nextGeneratedIdOrdinal(plannedTableCounter, "Table");
      const copiedTableId = `table_${plannedTableCounter}`;
      const copiedTableName = nextCopyName(sourceTable.name, usedTableNames, "_");
      copiedTableIds.set(sourceTable.id, copiedTableId);
      copiedTableNames.set(sourceTable.name, copiedTableName);
      usedTableNames.add(copiedTableName.toUpperCase());
      const copiedTable = cloneSpreadsheetTables({
        [sourceTable.id]: sourceTable,
      })[sourceTable.id]!;
      copiedTable.id = copiedTableId;
      copiedTable.name = copiedTableName;
      copiedTable.sheetId = copiedSheetId;
      rewriteRangeSheetName(copiedTable.range);
      copiedTables[copiedTableId] = copiedTable;
    }

    const copiedObjectIds = new Map<string, string>();
    for (const object of Object.values(this.state.sheetObjects)) {
      if (object.sheetId === sheetId) {
        plannedSheetObjectCounter = nextGeneratedIdOrdinal(
          plannedSheetObjectCounter,
          "Sheet-object",
        );
        copiedObjectIds.set(object.id, `sheet-object-${plannedSheetObjectCounter}`);
      }
    }

    const sourcePivotTables = Object.values(this.state.pivotTables).filter(
      (pivotTable) => pivotTable.sheetId === sheetId,
    );
    const pivotTableIdReservation = this.pivotOrchestrator.planPivotTableIds(
      sourcePivotTables.length,
    );
    const copiedPivotTableIds = new Map<string, string>();
    for (let index = 0; index < sourcePivotTables.length; index += 1) {
      copiedPivotTableIds.set(
        sourcePivotTables[index]!.id,
        pivotTableIdReservation.ids[index]!,
      );
    }

    const copiedPivotSourceIds = new Map<string, string>();
    const copiedPivotSources: Record<string, PivotSource> = {};
    for (const pivotTable of Object.values(this.state.pivotTables)) {
      if (!copiedPivotTableIds.has(pivotTable.id)) continue;
      const source = this.state.pivotSources[pivotTable.sourceId];
      if (!source) continue;
      const followsCopiedSheet = source.kind === "range"
        ? source.sheetId === sheetId
        : copiedTableIds.has(source.tableId);
      if (!followsCopiedSheet || copiedPivotSourceIds.has(source.id)) continue;

      const baseId = `${source.id}-copy-${copiedSheetId}`;
      let copiedSourceId = baseId;
      let suffix = 2;
      while (this.state.pivotSources[copiedSourceId] || copiedPivotSources[copiedSourceId]) {
        copiedSourceId = `${baseId}-${suffix++}`;
      }
      copiedPivotSourceIds.set(source.id, copiedSourceId);
      const copiedSource = clonePivotSource(source);
      copiedSource.id = copiedSourceId;
      if (copiedSource.kind === "range") {
        copiedSource.sheetId = copiedSheetId;
        rewriteRangeSheetName(copiedSource.range);
      } else {
        copiedSource.tableId = copiedTableIds.get(copiedSource.tableId)
          ?? copiedSource.tableId;
      }
      copiedPivotSources[copiedSourceId] = copiedSource;
    }

    const rewriteCopiedFormula = (formula: string): string => {
      let nextFormula = renameSheetRefsInFormula(
        formula,
        sourceSheet.name,
        copiedSheetName,
      );
      for (const [sourceTableName, copiedTableName] of copiedTableNames) {
        nextFormula = renameTableRefsInFormula(
          nextFormula,
          sourceTableName,
          copiedTableName,
        );
      }
      return nextFormula;
    };

    for (const cell of Object.values(copiedSheet.cells)) {
      if (cell.hyperlink?.kind === "namedRange" && cell.hyperlink.scope?.kind === "worksheet" && cell.hyperlink.scope.sheetId === sheetId)
        cell.hyperlink = {...cell.hyperlink, scope: {...cell.hyperlink.scope, sheetId: copiedSheetId}};
      const nextInput = rewriteCopiedFormula(cell.input);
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

    copiedSheet.conditionalFormats = (copiedSheet.conditionalFormats ?? []).map(
      (rule) => {
        plannedConditionalFormatCounter = nextGeneratedIdOrdinal(
          plannedConditionalFormatCounter,
          "Conditional-format",
        );
        const nextRule: ConditionalFormatRule = {
          ...rule,
          id: `cf-${plannedConditionalFormatCounter}`,
          ranges: rule.ranges.map((range) => {
            const nextRange = {
              start: { ...range.start },
              end: { ...range.end },
              ...(range.sheet ? { sheet: range.sheet } : {}),
            };
            rewriteRangeSheetName(nextRange);
            return nextRange;
          }),
          condition: rewriteConditionalFormatConditionFormulas(
            rule.condition,
            rewriteCopiedFormula,
          ),
          ...(rule.scope
            ? {
                scope: {
                  ...rule.scope,
                  pivotTableId: copiedPivotTableIds.get(rule.scope.pivotTableId)
                    ?? rule.scope.pivotTableId,
                },
              }
            : {}),
        };
        return nextRule;
      },
    );

    copiedSheet.dataValidationRules = copiedSheet.dataValidationRules?.map((rule) => {
      plannedDataValidationCounter = nextGeneratedIdOrdinal(
        plannedDataValidationCounter,
        "Data-validation",
      );
      const nextRule: DataValidationRule = {
        ...rule,
        id: `dv-${plannedDataValidationCounter}`,
        ranges: rule.ranges.map((range) => ({
          start: { ...range.start },
          end: { ...range.end },
        })),
      };
      if (nextRule.condition.kind === "list") {
        const source = nextRule.condition.source;
        if (source.kind === "range" && source.sheetId === sheetId) {
          nextRule.condition = {
            ...nextRule.condition,
            source: {
              ...source,
              sheetId: copiedSheetId,
              range: {
                start: { ...source.range.start },
                end: { ...source.range.end },
              },
            },
          };
        }
      } else if (nextRule.condition.kind === "customFormula") {
        nextRule.condition = {
          ...nextRule.condition,
          formula: rewriteCopiedFormula(nextRule.condition.formula),
        };
      } else if (nextRule.condition.kind === "number") {
        const rewriteOperand = (operand: DataValidationOperand): DataValidationOperand => (
          operand.kind === "formula"
            ? { kind: "formula", formula: rewriteCopiedFormula(operand.formula) }
            : { ...operand }
        );
        nextRule.condition = {
          ...nextRule.condition,
          operand: rewriteOperand(nextRule.condition.operand),
          ...(nextRule.condition.operand2
            ? { operand2: rewriteOperand(nextRule.condition.operand2) }
            : {}),
        };
      }
      return nextRule;
    });

    for (const copiedTableId of copiedTableIds.values()) {
      const copiedTable = copiedTables[copiedTableId]!;
      for (const column of copiedTable.columns) {
        if (column.calculatedFormula) {
          column.calculatedFormula = rewriteCopiedFormula(column.calculatedFormula);
        }
        if (column.total?.customFormula) {
          column.total.customFormula = rewriteCopiedFormula(column.total.customFormula);
        }
      }
    }

    const usedPivotNames = new Set(
      Object.values(this.state.pivotTables).map((pivotTable) => (
        pivotTable.name.toUpperCase()
      )),
    );
    const copiedPivotTables: Record<string, SpreadsheetPivotTable> = {};
    for (const sourcePivotTable of Object.values(this.state.pivotTables)) {
      const copiedPivotTableId = copiedPivotTableIds.get(sourcePivotTable.id);
      if (!copiedPivotTableId) continue;
      const copiedPivotTableName = nextCopyName(
        sourcePivotTable.name,
        usedPivotNames,
        "_",
      );
      usedPivotNames.add(copiedPivotTableName.toUpperCase());
      const definition = clonePivotDefinition(sourcePivotTable.definition);
      const copiedPivotTable: SpreadsheetPivotTable = {
        ...cloneSpreadsheetPivotTable(sourcePivotTable),
        id: copiedPivotTableId,
        name: copiedPivotTableName,
        sourceId: copiedPivotSourceIds.get(sourcePivotTable.sourceId)
          ?? sourcePivotTable.sourceId,
        sheetId: copiedSheetId,
        definition: clonePivotDefinition({
          ...definition,
          filters: definition.filters.map((filter, index) => ({
            ...filter,
            id: `${copiedPivotTableId}:filter:${index + 1}`,
            ...(filter.kind === "slicerItems"
              ? {
                  slicerId: copiedObjectIds.get(filter.slicerId)
                    ?? filter.slicerId,
                }
              : {}),
          })),
        }),
        resultRevision: 1,
      };
      copiedPivotTables[copiedPivotTableId] = copiedPivotTable;
    }

    const copiedNamedRanges: Record<string, NamedRange> = {};
    for (const namedRange of Object.values(this.state.namedRanges)) {
      const scope = getNamedRangeScope(namedRange);
      if (scope.kind !== "worksheet" || scope.sheetId !== sheetId) continue;

      const copiedScope = { kind: "worksheet" as const, sheetId: copiedSheetId };
      const copiedPivotTableId = namedRange.source
        ? copiedPivotTableIds.get(namedRange.source.pivotTableId)
        : undefined;
      copiedNamedRanges[getNamedRangeStorageKey(namedRange.name, copiedScope)] = {
        ...namedRange,
        sheetId: namedRange.sheetId === sheetId ? copiedSheetId : namedRange.sheetId,
        ...(namedRange.refersTo
          ? {
              refersTo: renameSheetRefsInFormula(
                namedRange.refersTo,
                sourceSheet.name,
                copiedSheetName,
              ),
            }
          : {}),
        start: { ...namedRange.start },
        end: { ...namedRange.end },
        ...(namedRange.baseCell ? { baseCell: { ...namedRange.baseCell } } : {}),
        scope: copiedScope,
        ...(namedRange.source
          ? {
              source: {
                ...namedRange.source,
                pivotTableId: copiedPivotTableId ?? namedRange.source.pivotTableId,
              },
            }
          : {}),
      };
    }

    const usedObjectNames = new Set(
      Object.values(this.state.sheetObjects).map((object) => (
        object.name.toUpperCase()
      )),
    );
    const copiedSheetObjects: Record<string, SheetObject> = {};
    for (const sourceObject of Object.values(this.state.sheetObjects)) {
      const copiedObjectId = copiedObjectIds.get(sourceObject.id);
      if (!copiedObjectId) continue;
      const copiedObjectName = nextCopyName(sourceObject.name, usedObjectNames, " (");
      usedObjectNames.add(copiedObjectName.toUpperCase());
      const copiedObject = cloneSheetObject(sourceObject);
      copiedObject.id = copiedObjectId;
      copiedObject.name = copiedObjectName;
      copiedObject.sheetId = copiedSheetId;
      if (copiedObject.kind === "chart" && copiedObject.chart) {
        copiedObject.chart = remapCopiedChartSpec(
          copiedObject.chart,
          sheetId,
          copiedSheetId,
          copiedTableIds,
          copiedPivotTableIds,
        );
      }
      if (copiedObject.kind === "slicer") {
        copiedObject.slicer = {
          ...copiedObject.slicer,
          sourceId: copiedPivotSourceIds.get(copiedObject.slicer.sourceId)
            ?? copiedObject.slicer.sourceId,
          pivotTableIds: copiedObject.slicer.pivotTableIds.map((pivotTableId) => (
            copiedPivotTableIds.get(pivotTableId) ?? pivotTableId
          )),
        };
      }
      copiedSheetObjects[copiedObjectId] = copiedObject;
    }

    this.updateDocument((document) => {
      document.sheets[copiedSheetId] = copiedSheet;
      document.sheetOrder.splice(insertionIndex, 0, copiedSheetId);
      Object.assign(document.tables, copiedTables);
      Object.assign(document.pivotSources, copiedPivotSources);
      Object.assign(document.pivotTables, copiedPivotTables);
      Object.assign(document.namedRanges, copiedNamedRanges);
      Object.assign(document.sheetObjects, copiedSheetObjects);
      this.pivotOrchestrator.commitPivotTableIds(pivotTableIdReservation);
      this.rebuildFormulaPlan(document);
      this.sheetCounter = plannedSheetCounter;
      this.tableCounter = plannedTableCounter;
      this.conditionalFormatCounter = plannedConditionalFormatCounter;
      this.dataValidationCounter = plannedDataValidationCounter;
      this.sheetObjectCounter = plannedSheetObjectCounter;
    }, {
      rebuildPivotResults: true,
      refreshAutomaticPivotSources: false,
    });
    return copiedSheetId;
  },

  moveSheet(this: WorkbookKernelContext, sheetId: string, targetIndex: number): boolean {
    if (!this.state.sheets[sheetId]) return false;
    if (
      !Number.isInteger(targetIndex)
      || targetIndex < 0
      || targetIndex >= this.state.sheetOrder.length
    ) {
      return false;
    }

    const currentIndex = this.state.sheetOrder.indexOf(sheetId);
    if (currentIndex < 0 || currentIndex === targetIndex) return false;

    this.updateDocument((document) => {
      const nextOrder = document.sheetOrder.filter((id) => id !== sheetId);
      nextOrder.splice(targetIndex, 0, sheetId);
      document.sheetOrder = nextOrder;
      this.rebuildFormulaPlan(document);
    }, {
      recalc: false,
      reapplyFilters: false,
      refreshAutomaticPivotSources: false,
    });

    return true;
  },

  getSheetVisibility(this: WorkbookKernelContext, sheetId: string): WorksheetVisibility | null {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return null;
    return sheet.visibility === "hidden" ? "hidden" : "visible";
  },

  setSheetVisibility(this: WorkbookKernelContext, sheetId: string, visibility: WorksheetVisibility): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet || (visibility !== "visible" && visibility !== "hidden")) return false;
    const currentVisibility = sheet.visibility === "hidden" ? "hidden" : "visible";
    if (currentVisibility === visibility) return false;
    if (
      visibility === "hidden"
      && this.state.sheetOrder.filter(
        (id) => this.state.sheets[id]?.visibility !== "hidden",
      ).length <= 1
    ) {
      return false;
    }

    this.updateDocument((document) => {
      const target = document.sheets[sheetId];
      if (target) target.visibility = visibility;
    }, {
      recalc: false,
      reapplyFilters: false,
      refreshAutomaticPivotSources: false,
    });
    return true;
  },

  getSheetGridlinesVisibility(this: WorkbookKernelContext, sheetId: string): boolean | null {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return null;
    return sheet.showGridlines !== false;
  },

  setSheetGridlinesVisibility(this: WorkbookKernelContext, sheetId: string, showGridlines: boolean): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet || typeof showGridlines !== "boolean") return false;
    if ((sheet.showGridlines !== false) === showGridlines) return false;

    this.updateDocument((document) => {
      const target = document.sheets[sheetId];
      if (target) target.showGridlines = showGridlines;
    }, {
      recalc: false,
      reapplyFilters: false,
      refreshAutomaticPivotSources: false,
    });
    return true;
  },

  getSheetTabColor(this: WorkbookKernelContext, sheetId: string): string | null | undefined {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return null;
    return normalizeDocumentColor(sheet.tabColor);
  },

  setSheetTabColor(this: WorkbookKernelContext, sheetId: string, color?: string): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return false;
    const nextColor = color === undefined ? undefined : normalizeDocumentColor(color);
    if (color !== undefined && !nextColor) return false;
    const currentColor = normalizeDocumentColor(sheet.tabColor);
    if (currentColor === nextColor) return false;

    this.updateDocument((document) => {
      const target = document.sheets[sheetId];
      if (!target) return;
      if (nextColor) target.tabColor = nextColor;
      else delete target.tabColor;
    }, {
      recalc: false,
      reapplyFilters: false,
      refreshAutomaticPivotSources: false,
    });
    return true;
  },

  removeSheet(this: WorkbookKernelContext, sheetId: string): boolean {
    if (this.state.sheetOrder.length <= 1) return false;
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return false;
    if (
      sheet.visibility !== "hidden"
      && this.state.sheetOrder.filter(
        (id) => this.state.sheets[id]?.visibility !== "hidden",
      ).length <= 1
    ) {
      return false;
    }

    const removedTableIds = new Set(
      Object.values(this.state.tables)
        .filter((table) => table.sheetId === sheetId)
        .map((table) => table.id),
    );
    const removedPivotTableIds = new Set(
      Object.values(this.state.pivotTables)
        .filter((pivotTable) => pivotTable.sheetId === sheetId)
        .map((pivotTable) => pivotTable.id),
    );
    const removedPivotSourceIds = new Set(
      Object.values(this.state.pivotSources)
        .filter((source) => (
          source.kind === "range"
            ? source.sheetId === sheetId
            : removedTableIds.has(source.tableId)
        ))
        .map((source) => source.id),
    );
    if (
      Object.values(this.state.pivotTables).some((pivotTable) => (
        !removedPivotTableIds.has(pivotTable.id)
        && removedPivotSourceIds.has(pivotTable.sourceId)
      ))
    ) {
      return false;
    }

    const removedSlicers = Object.values(this.state.sheetObjects).filter(
      (object): object is Extract<SheetObject, { kind: "slicer" }> => (
        object.kind === "slicer" && object.sheetId === sheetId
      ),
    );
    for (const slicer of removedSlicers) {
      for (const pivotTableId of slicer.slicer.pivotTableIds) {
        if (removedPivotTableIds.has(pivotTableId)) continue;
        const pivotTable = this.state.pivotTables[pivotTableId];
        if (!pivotTable) continue;
        const nextDefinition: PivotDefinition = {
          ...pivotTable.definition,
          filters: pivotTable.definition.filters.filter((filter) => (
            filter.kind !== "slicerItems" || filter.slicerId !== slicer.id
          )),
        };
        if (!this.pivotOrchestrator.updateDefinition(
          pivotTable.id,
          nextDefinition,
        ).ok) {
          return false;
        }
      }
    }

    this.updateDocument((document) => {
      const fallbackNameBaseSheetId = document.sheetOrder.find((id) => id !== sheetId);
      const invalidateRemovedSheetReference = (formula: string) => (
        invalidateSheetRefsInFormula(formula, sheet.name, {
          locale: this.locale,
          decimalSeparator: this.decimalSeparator,
        })
      );
      delete document.sheets[sheetId];
      document.namedRanges = Object.fromEntries(
        Object.entries(document.namedRanges).flatMap(([key, namedRange]) => {
          const scope = getNamedRangeScope(namedRange);
          if (scope.kind === "worksheet" && scope.sheetId === sheetId) return [];
          const refersTo = namedRange.refersTo
            ? invalidateRemovedSheetReference(namedRange.refersTo)
            : undefined;
          if (
            namedRange.refersTo
            && namedRange.sheetId === sheetId
            && fallbackNameBaseSheetId
          ) {
            return [[key, {
              ...namedRange,
              ...(refersTo ? { refersTo } : {}),
              sheetId: fallbackNameBaseSheetId,
              start: { ...namedRange.start },
              end: { ...namedRange.end },
              ...(namedRange.baseCell ? { baseCell: { ...namedRange.baseCell } } : {}),
            }]];
          }
          return [[key, namedRange.sheetId === sheetId
            ? {
                ...namedRange,
                ...(refersTo ? { refersTo } : {}),
                start: { ...namedRange.start },
                end: { ...namedRange.end },
                referenceError: ErrorType.REF,
              }
            : refersTo && refersTo !== namedRange.refersTo
              ? { ...namedRange, refersTo }
              : namedRange]];
        }),
      );
      document.sheetOrder = document.sheetOrder.filter((id) => id !== sheetId);
      for (const worksheet of Object.values(document.sheets)) {
        for (const cell of Object.values(worksheet.cells)) {
          const nextInput = invalidateRemovedSheetReference(cell.input);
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
        for (const rule of worksheet.dataValidationRules ?? []) {
          if (rule.condition.kind === "customFormula") {
            rule.condition.formula = invalidateRemovedSheetReference(
              rule.condition.formula,
            );
          } else if (rule.condition.kind === "number") {
            rule.condition.operand = rewriteFormulaOperand(
              rule.condition.operand,
              invalidateRemovedSheetReference,
            );
            if (rule.condition.operand2) {
              rule.condition.operand2 = rewriteFormulaOperand(
                rule.condition.operand2,
                invalidateRemovedSheetReference,
              );
            }
          }
        }
        if (worksheet.conditionalFormats) {
          worksheet.conditionalFormats = worksheet.conditionalFormats.map((rule) => ({
            ...rule,
            condition: rewriteConditionalFormatConditionFormulas(
              rule.condition,
              invalidateRemovedSheetReference,
            ),
          }));
        }
      }
      for (const table of Object.values(document.tables)) {
        if (table.sheetId === sheetId) continue;
        for (const column of table.columns) {
          if (column.calculatedFormula) {
            column.calculatedFormula = invalidateRemovedSheetReference(
              column.calculatedFormula,
            );
          }
          if (column.total?.customFormula) {
            column.total = {
              ...column.total,
              customFormula: invalidateRemovedSheetReference(
                column.total.customFormula,
              ),
            };
          }
        }
      }
      document.tables = Object.fromEntries(
        Object.entries(document.tables).filter(([, table]) => table.sheetId !== sheetId),
      );
      document.pivotSources = Object.fromEntries(
        Object.entries(document.pivotSources)
          .filter(([sourceId]) => !removedPivotSourceIds.has(sourceId)),
      );
      document.pivotTables = Object.fromEntries(
        Object.entries(document.pivotTables)
          .filter(([pivotTableId]) => !removedPivotTableIds.has(pivotTableId)),
      );
      this.pivotOrchestrator.removeRuntimeResultStates(removedPivotTableIds);
      document.sheetObjects = Object.fromEntries(
        Object.entries(document.sheetObjects)
          .filter(([, object]) => object.sheetId !== sheetId)
          .filter(([, object]) => !(
            object.kind === "chart"
            && object.chart?.pivotChart
            && object.chart.source?.kind === "pivotTableResult"
            && removedPivotTableIds.has(object.chart.source.pivotTableId)
          ))
          .map(([objectId, object]) => {
            const nextObject = cloneSheetObject(object);
            if (
              nextObject.kind === "chart"
            ) {
              const series = nextObject.chart?.series
                ?.flatMap((item) => (
                  item.valuesSource?.sheetId === sheetId
                    ? []
                    : [{
                        ...item,
                        ...(item.bubbleSizeSource?.sheetId === sheetId
                          ? { bubbleSizeSource: undefined }
                          : {}),
                        ...(item.nameSource?.sheetId === sheetId
                          ? { nameSource: undefined }
                          : {}),
                        ...(item.xValuesSource?.sheetId === sheetId
                          ? { xValuesSource: undefined }
                          : {}),
                      }]
                ));
              const axes = nextObject.chart?.axes
                ? Object.fromEntries(
                    Object.entries(nextObject.chart.axes).map(([key, axis]) => [
                      key,
                      axis?.title?.source?.sheetId === sheetId
                        ? {
                            ...axis,
                            title: {
                              ...axis.title,
                              source: undefined,
                            },
                          }
                        : axis,
                    ]),
                  ) as ChartSheetObjectSpec["axes"]
                : undefined;
              const source = nextObject.chart?.source;
              const namedRangeSource = source?.kind === "namedRange"
                ? resolveNamedRange(
                    document.namedRanges,
                    source.name,
                    nextObject.sheetId,
                    source.scope,
                  )
                : undefined;
              const sourceWasRemoved = source?.kind === "range"
                ? source.sheetId === sheetId
                : source?.kind === "table"
                  ? removedTableIds.has(source.tableId)
                  : source?.kind === "namedRange"
                    ? !namedRangeSource || Boolean(namedRangeSource.referenceError)
                    : source?.kind === "pivotTableResult"
                      ? removedPivotTableIds.has(source.pivotTableId)
                    : false;
              nextObject.chart = {
                ...nextObject.chart,
                ...(axes ? { axes } : {}),
                ...(nextObject.chart?.categorySource?.sheetId === sheetId
                  ? { categorySource: undefined }
                  : {}),
                ...(sourceWasRemoved
                  ? { source: undefined }
                  : {}),
                ...(nextObject.chart?.titleOptions?.source?.sheetId === sheetId
                  ? {
                      titleOptions: {
                        ...nextObject.chart.titleOptions,
                        source: undefined,
                      },
                    }
                  : {}),
                ...(series ? { series } : {}),
              };
            }
            return [objectId, nextObject];
          }),
      );
      for (const [objectId, object] of Object.entries(document.sheetObjects)) {
        if (object.kind !== "slicer") continue;
        const pivotTableIds = object.slicer.pivotTableIds.filter(
          (pivotTableId) => !removedPivotTableIds.has(pivotTableId),
        );
        if (pivotTableIds.length === object.slicer.pivotTableIds.length) continue;
        if (pivotTableIds.length === 0) {
          delete document.sheetObjects[objectId];
          continue;
        }
        object.slicer = {
          ...object.slicer,
          pivotTableIds,
        };
      }
      this.rebuildFormulaPlan(document);
    }, { invalidateAllPivotSources: true });

    return true;
  },

  renameSheet(this: WorkbookKernelContext, sheetId: string, name: string): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return false;

    const nextName = name.trim();
    if (!nextName || nextName === sheet.name) return false;
    const nextKey = normalizeNamedRangeKey(nextName);
    if (
      this.workbookName
      && nextKey === normalizeNamedRangeKey(this.workbookName)
    ) {
      return false;
    }
    if (
      Object.values(this.state.sheets).some(
        (other) => (
          other.id !== sheetId
          && normalizeNamedRangeKey(other.name) === nextKey
        ),
      )
    ) {
      return false;
    }

    this.updateDocument((document) => {
      const targetSheet = document.sheets[sheetId];
      if (!targetSheet) return;

      const previousName = targetSheet.name;
      targetSheet.name = nextName;

      for (const namedRange of Object.values(document.namedRanges)) {
        if (!namedRange.refersTo) continue;
        namedRange.refersTo = renameSheetRefsInFormula(
          namedRange.refersTo,
          previousName,
          nextName,
        );
      }

      for (const table of Object.values(document.tables)) {
        for (const column of table.columns) {
          if (column.calculatedFormula) {
            column.calculatedFormula = renameSheetRefsInFormula(
              column.calculatedFormula,
              previousName,
              nextName,
            );
          }
          if (column.total?.customFormula) {
            column.total.customFormula = renameSheetRefsInFormula(
              column.total.customFormula,
              previousName,
              nextName,
            );
          }
        }
      }

      for (const worksheet of Object.values(document.sheets)) {
        for (const cell of Object.values(worksheet.cells)) {
          const nextInput = renameSheetRefsInFormula(
            cell.input,
            previousName,
            nextName,
          );
          if (nextInput !== cell.input) {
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
        }
        for (const rule of worksheet.dataValidationRules ?? []) {
          if (rule.condition.kind === "customFormula") {
            rule.condition.formula = renameSheetRefsInFormula(
              rule.condition.formula,
              previousName,
              nextName,
            );
            continue;
          }
          if (rule.condition.kind !== "number") continue;
          rule.condition.operand = rule.condition.operand.kind === "formula"
            ? {
                kind: "formula",
                formula: renameSheetRefsInFormula(
                  rule.condition.operand.formula,
                  previousName,
                  nextName,
                ),
              }
            : rule.condition.operand;
          if (rule.condition.operand2?.kind === "formula") {
            rule.condition.operand2 = {
              kind: "formula",
              formula: renameSheetRefsInFormula(
                rule.condition.operand2.formula,
                previousName,
                nextName,
              ),
            };
          }
        }
        if (worksheet.conditionalFormats) {
          worksheet.conditionalFormats = worksheet.conditionalFormats.map((rule) => ({
            ...rule,
            condition: rewriteConditionalFormatConditionFormulas(
              rule.condition,
              (formula) => renameSheetRefsInFormula(
                formula,
                previousName,
                nextName,
              ),
            ),
          }));
        }
      }

      this.rebuildFormulaPlan(document);
    }, { invalidateAllPivotSources: true });

    return true;
  },

  defineNamedRange(this: WorkbookKernelContext, name: string, input: NamedRangeInput): boolean {
    if (!isValidNamedRangeName(name) || (input.comment?.length ?? 0) > 255) return false;

    const scope = input.scope?.kind === "worksheet"
      ? { kind: "worksheet" as const, sheetId: input.scope.sheetId }
      : { kind: "workbook" as const };
    if (scope.kind === "worksheet" && !this.state.sheets[scope.sheetId]) return false;
    if (Object.values(this.state.tables).some(
      (table) => normalizeNamedRangeKey(table.name) === normalizeNamedRangeKey(name),
    )) return false;

    const pivotResultState = input.source
      ? this.pivotOrchestrator.getResultState(input.source.pivotTableId)
      : undefined;
    if (input.source && !pivotResultState?.region) return false;
    const target = pivotResultState?.region
      ? {
          sheetId: pivotResultState.region.sheetId,
          start: pivotResultState.region.range.start,
          end: pivotResultState.region.range.end,
        }
      : input;
    const sheet = this.state.sheets[target.sheetId];
    if (!sheet) return false;

    if (!areRangesContainedByGrid([{
      start: target.start,
      end: target.end ?? target.start,
    }], this.getSheetGridSize(target.sheetId))) return false;

    const key = getNamedRangeStorageKey(name, scope);
    const start = this.resolveSheetCoord(sheet, target.start);
    const end = this.resolveSheetCoord(sheet, target.end ?? target.start);
    const normalized = createNamedRange(name, {
      sheetId: target.sheetId,
      start,
      end,
      ...(input.scope ? { scope } : {}),
      ...(input.source ? { source: input.source } : {}),
      ...(input.comment ? { comment: input.comment } : {}),
    });
    const previous = this.state.namedRanges[key];
    const previousScope = previous ? getNamedRangeScope(previous) : undefined;
    const normalizedScope = getNamedRangeScope(normalized);
    if (
      previous
      && previous.name === normalized.name
      && previous.sheetId === normalized.sheetId
      && previous.start.row === normalized.start.row
      && previous.start.col === normalized.start.col
      && previous.end.row === normalized.end.row
      && previous.end.col === normalized.end.col
      && previousScope?.kind === normalizedScope.kind
      && (
        normalizedScope.kind === "workbook"
        || previousScope?.kind === "worksheet"
        && previousScope.sheetId === normalizedScope.sheetId
      )
      && previous.source?.kind === normalized.source?.kind
      && previous.source?.pivotTableId === normalized.source?.pivotTableId
      && previous.refersTo === undefined
      && previous.referenceError === undefined
      && previous.comment === normalized.comment
    ) {
      return false;
    }

    this.updateDocument((document) => {
      document.namedRanges[key] = normalized;
    }, { formulaPlan: "rebuild", invalidateAllPivotSources: true });

    return true;
  },

  defineNamedFormula(this: WorkbookKernelContext, name: string, input: DefinedNameFormulaInput): boolean {
    if (!isValidNamedRangeName(name)) return false;
    const scope = input.scope?.kind === "worksheet"
      ? { kind: "worksheet" as const, sheetId: input.scope.sheetId }
      : { kind: "workbook" as const };
    if (scope.kind === "worksheet" && !this.state.sheets[scope.sheetId]) return false;
    const baseSheet = this.state.sheets[input.baseSheetId];
    if (!baseSheet || (input.comment?.length ?? 0) > 255) return false;
    if (Object.values(this.state.tables).some(
      (table) => normalizeNamedRangeKey(table.name) === normalizeNamedRangeKey(name),
    )) return false;

    let refersTo: string;
    try {
      const raw = input.refersTo.trim();
      const formula = raw.startsWith("=") ? raw : `=${raw}`;
      refersTo = canonicalizeFormulaInput(formula, {
        locale: this.locale,
        functionLanguage: this.functionLanguage,
        decimalSeparator: this.decimalSeparator,
        functionRegistry: this.formulaFunctionRegistry,
      });
      const expression = getFormulaExpression(refersTo);
      if (expression === null) return false;
      parseFormula(tokenizeFormula(expression), {
        functionRegistry: this.formulaFunctionRegistry,
      });
    } catch {
      return false;
    }

    const requestedBaseCell = input.baseCell ?? { row: 0, col: 0 };
    if (!areRangesContainedByGrid([{
      start: requestedBaseCell,
      end: requestedBaseCell,
    }], this.getSheetGridSize(baseSheet.id))) return false;
    const baseCell = this.resolveSheetCoord(baseSheet, requestedBaseCell);
    const normalized: NamedRange = {
      ...createNamedRange(name, {
        sheetId: baseSheet.id,
        start: baseCell,
        scope,
      }),
      refersTo,
      baseCell: { ...baseCell },
      ...(input.comment?.trim() ? { comment: input.comment.trim() } : {}),
    };
    const key = getNamedRangeStorageKey(name, scope);
    const previous = this.state.namedRanges[key];
    if (
      previous
      && previous.name === normalized.name
      && previous.refersTo === normalized.refersTo
      && previous.sheetId === normalized.sheetId
      && previous.baseCell?.row === normalized.baseCell?.row
      && previous.baseCell?.col === normalized.baseCell?.col
      && previous.comment === normalized.comment
    ) return false;

    this.updateDocument((document) => {
      document.namedRanges[key] = normalized;
    }, { formulaPlan: "rebuild", invalidateAllPivotSources: true });
    return true;
  },

  removeNamedRange(this: WorkbookKernelContext, name: string, scope: NamedRangeScope = { kind: "workbook" }): boolean {
    const key = getNamedRangeStorageKey(name, scope);
    if (!this.state.namedRanges[key]) return false;

    this.updateDocument((document) => {
      delete document.namedRanges[key];
    }, { formulaPlan: "rebuild", invalidateAllPivotSources: true });

    return true;
  },

  renameNamedRange(this: WorkbookKernelContext, name: string, nextName: string, scope: NamedRangeScope = { kind: "workbook" }): boolean {
    const currentKey = getNamedRangeStorageKey(name, scope);
    const nextKey = getNamedRangeStorageKey(nextName, scope);
    const current = this.state.namedRanges[currentKey];
    if (!current || !isValidNamedRangeName(nextName)) return false;
    if (currentKey !== nextKey && this.state.namedRanges[nextKey]) return false;
    if (Object.values(this.state.tables).some(
      (table) => normalizeNamedRangeKey(table.name) === normalizeNamedRangeKey(nextName),
    )) return false;
    if (current.name === nextName.trim()) return false;

    this.updateDocument((document) => {
      const currentScope = getNamedRangeScope(current);
      const referenceResolvesToCurrent = (
        hostSheetId: string,
        qualifier?: string,
      ): boolean => {
        if (!qualifier) {
          if (currentScope.kind === "worksheet") {
            return currentScope.sheetId === hostSheetId;
          }
          return !document.namedRanges[getNamedRangeStorageKey(current.name, {
            kind: "worksheet",
            sheetId: hostSheetId,
          })];
        }

        const qualifierKey = normalizeNamedRangeKey(qualifier);
        const qualifiedSheet = Object.values(document.sheets).find(
          (sheet) => normalizeNamedRangeKey(sheet.name) === qualifierKey,
        );
        if (qualifiedSheet) {
          return currentScope.kind === "worksheet"
            && currentScope.sheetId === qualifiedSheet.id;
        }
        return currentScope.kind === "workbook"
          && Boolean(this.workbookName)
          && normalizeNamedRangeKey(this.workbookName!) === qualifierKey;
      };
      const rewriteForHost = (formula: string, hostSheetId: string) => (
        renameNamedRangeRefsInFormula(
          formula,
          current.name,
          nextName.trim(),
          {
            locale: this.locale,
            decimalSeparator: this.decimalSeparator,
            functionRegistry: this.formulaFunctionRegistry,
            shouldRename: ({ qualifier }) => (
              referenceResolvesToCurrent(hostSheetId, qualifier)
            ),
          },
        )
      );
      const renamed = {
        ...current,
        name: nextName.trim(),
        start: { ...current.start },
        end: { ...current.end },
        ...(current.source ? { source: { ...current.source } } : {}),
      };
      delete document.namedRanges[currentKey];
      document.namedRanges[nextKey] = renamed;
      for (const sheet of Object.values(document.sheets)) {
        for (const rule of sheet.dataValidationRules ?? []) {
          if (rule.condition.kind === "list") {
            const source = rule.condition.source;
            if (
              source.kind === "namedRange"
              && normalizeNamedRangeKey(source.name) === normalizeNamedRangeKey(current.name)
              && referenceResolvesToCurrent(sheet.id)
            ) {
              source.name = renamed.name;
            }
          } else if (rule.condition.kind === "number") {
            rule.condition.operand = renameNamedRangeFormulaOperand(
              rule.condition.operand,
              (formula) => rewriteForHost(formula, sheet.id),
            );
            if (rule.condition.operand2) {
              rule.condition.operand2 = renameNamedRangeFormulaOperand(
                rule.condition.operand2,
                (formula) => rewriteForHost(formula, sheet.id),
              );
            }
          } else if (rule.condition.kind === "customFormula") {
            rule.condition.formula = rewriteForHost(
              rule.condition.formula,
              sheet.id,
            );
          }
        }

        for (const cell of Object.values(sheet.cells)) {
          if (
            cell.hyperlink?.kind === "namedRange"
            && normalizeNamedRangeKey(cell.hyperlink.name)
              === normalizeNamedRangeKey(current.name)
            && (cell.hyperlink.scope ? getNamedRangeStorageKey(cell.hyperlink.name, cell.hyperlink.scope) === currentKey : referenceResolvesToCurrent(sheet.id))
          ) {
            cell.hyperlink = { ...cell.hyperlink, name: renamed.name };
          }
          const nextInput = rewriteForHost(
            cell.input,
            sheet.id,
          );
          if (nextInput !== cell.input) {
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
        }

        if (sheet.conditionalFormats) {
          sheet.conditionalFormats = sheet.conditionalFormats.map((rule) => ({
            ...rule,
            condition: renameNamedRangeInConditionalFormatCondition(
              rule.condition,
              (formula) => rewriteForHost(formula, sheet.id),
            ),
          }));
        }
      }

      for (const table of Object.values(document.tables)) {
        for (const column of table.columns) {
          if (column.calculatedFormula) {
            column.calculatedFormula = rewriteForHost(
              column.calculatedFormula,
              table.sheetId,
            );
          }
          if (column.total?.customFormula) {
            column.total = {
              ...column.total,
              customFormula: rewriteForHost(
                column.total.customFormula,
                table.sheetId,
              ),
            };
          }
        }
      }

      for (const definedName of Object.values(document.namedRanges)) {
        if (!definedName.refersTo || definedName === renamed) continue;
        const definedScope = getNamedRangeScope(definedName);
        const evaluationSheetId = definedScope.kind === "worksheet"
          ? definedScope.sheetId
          : definedName.sheetId;
        definedName.refersTo = rewriteForHost(
          definedName.refersTo,
          evaluationSheetId,
        );
      }

      for (const object of Object.values(document.sheetObjects)) {
        if (object.kind !== "chart" || !object.chart?.source) continue;
        const source = object.chart.source;
        if (
          source.kind === "namedRange"
          && normalizeNamedRangeKey(source.name) === normalizeNamedRangeKey(current.name)
          && (source.scope ? getNamedRangeStorageKey(source.name, source.scope) === currentKey : referenceResolvesToCurrent(object.sheetId))
        ) {
          object.chart = {
            ...object.chart,
            source: { ...source, name: renamed.name },
          };
        }
      }
    }, { formulaPlan: "rebuild", invalidateAllPivotSources: true });

    return true;
  },

  getSheet(this: WorkbookKernelContext, sheetId: string): Worksheet | undefined {
    return this.state.sheets[sheetId];
  },

  getWorksheetPrintSettings(this: WorkbookKernelContext, sheetId: string): WorksheetPrintSettings | null {
    const sheet = this.state.sheets[sheetId];
    return sheet ? cloneWorksheetPrintSettings(sheet.printSettings) : null;
  },

  setWorksheetPrintSettings(this: WorkbookKernelContext, sheetId: string, settings: Partial<WorksheetPrintSettings>): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return false;
    const current = normalizeWorksheetPrintSettings(sheet.printSettings);
    const next = normalizeWorksheetPrintSettings(
      { ...current, ...settings },
      this.state.config,
    );
    if (JSON.stringify(current) === JSON.stringify(next)) return false;

    this.updateDocument((document) => {
      document.sheets[sheetId]!.printSettings = next;
    }, { recalc: false, reapplyFilters: false });
    return true;
  },

  getWorksheetProtection(this: WorkbookKernelContext, sheetId: string): WorksheetProtection | null {
    const sheet = this.state.sheets[sheetId];
    return sheet ? cloneWorksheetProtection(sheet.protection) ?? null : null;
  },

  setWorksheetProtection(this: WorkbookKernelContext, sheetId: string, protection: (
      Omit<Partial<WorksheetProtection>, "permissions">
      & { permissions?: Partial<WorksheetProtection["permissions"]> }
    ) | null): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return false;
    const current = normalizeWorksheetProtection(sheet.protection, this.state.config);
    const next = protection === null
      ? undefined
      : normalizeWorksheetProtection({
          ...current,
          ...protection,
          permissions: {
            ...current?.permissions,
            ...protection.permissions,
          } as WorksheetProtection["permissions"],
        }, this.state.config);
    if (JSON.stringify(current) === JSON.stringify(next)) return false;

    this.updateDocument((document) => {
      const target = document.sheets[sheetId];
      if (!target) return;
      if (next) target.protection = next;
      else delete target.protection;
    }, { recalc: false, reapplyFilters: false });
    return true;
  },

  getCellProtection(this: WorkbookKernelContext, sheetId: string, coord: CellCoord): { locked: boolean; hiddenFormula: boolean } | null {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return null;
    const target = this.resolveSheetCoord(sheet, coord);
    const format = sheet.cells[cellKey(target.row, target.col)]?.format;
    return {
      locked: format?.locked !== false,
      hiddenFormula: format?.hiddenFormula === true,
    };
  },

  setCellProtection(this: WorkbookKernelContext, sheetId: string, coords: Iterable<CellCoord>, protection: Partial<{ locked: boolean; hiddenFormula: boolean }> | null): CellWriteResult {
    return this.formatCells(sheetId, coords, protection
      ? {
          ...(typeof protection.locked === "boolean" ? { locked: protection.locked } : {}),
          ...(typeof protection.hiddenFormula === "boolean"
            ? { hiddenFormula: protection.hiddenFormula }
            : {}),
        }
      : { locked: undefined, hiddenFormula: undefined });
  },

  getResolvedCoord(this: WorkbookKernelContext, sheetId: string, coord: CellCoord): CellCoord {
    const sheet = this.state.sheets[sheetId];
    return this.resolveSheetCoord(sheet, coord);
  },

  getMergeInfo(this: WorkbookKernelContext, sheetId: string, coord: CellCoord): MergeInfo | null {
    return lookupMergeInfo(this.state.sheets[sheetId], coord);
  },

  getExpandedBounds(this: WorkbookKernelContext, sheetId: string, bounds: RectBounds): RectBounds {
    return expandBoundsToMergedRegions(this.state.sheets[sheetId], normalizeBounds(bounds));
  },

  getCurrentRegion(this: WorkbookKernelContext, sheetId: string, coord: CellCoord): RectBounds | null {
    return getWorksheetCurrentRegion(
      this.state.sheets[sheetId],
      coord,
      this.state.config,
    );
  },

  getCurrentRegionWithinCellLimit(this: WorkbookKernelContext, sheetId: string, coord: CellCoord, maxCells: number): WorksheetCurrentRegionWithinCellLimitResult {
    return getWorksheetCurrentRegionWithinCellLimit(
      this.state.sheets[sheetId],
      coord,
      this.state.config,
      maxCells,
    );
  },

  getUsedRange(this: WorkbookKernelContext, sheetId: string): RectBounds | null {
    return getWorksheetUsedRange(this.state.sheets[sheetId], this.state.config);
  },

  getLastUsedCell(this: WorkbookKernelContext, sheetId: string): CellCoord | null {
    return getWorksheetLastUsedCell(this.state.sheets[sheetId], this.state.config);
  },

  findCellsByKind(this: WorkbookKernelContext, sheetId: string, bounds: RectBounds, kind: SpreadsheetSpecialCellKind, options?: SpreadsheetSpecialCellOptions): SelectionRange[] {
    return findWorksheetCellsByKind(
      this.state.sheets[sheetId],
      normalizeBounds(bounds),
      this.state.config,
      kind,
      options,
    );
  },

  findVisibleCells(this: WorkbookKernelContext, sheetId: string, bounds: RectBounds): SelectionRange[] {
    return findWorksheetVisibleCells(
      this.state.sheets[sheetId],
      normalizeBounds(bounds),
      this.state.config,
    );
  },

  getCellData(this: WorkbookKernelContext, sheetId: string, row: number, col: number): CellData | undefined {
    const cells = this.state.sheets[sheetId]?.cells;
    const key = cellKey(row, col);
    return (
      this.getPivotGeneratedCellData(sheetId, row, col)
      ?? (cells && Object.prototype.hasOwnProperty.call(cells, key)
        ? cells[key]
        : undefined)
    );
  },

  getNamedRange(this: WorkbookKernelContext, name: string, worksheetId?: string | null): NamedRange | undefined {
    const namedRange = resolveNamedRange(this.state.namedRanges, name, worksheetId);
    return namedRange
      ? {
          ...namedRange,
          start: { ...namedRange.start },
          end: { ...namedRange.end },
          ...(namedRange.scope?.kind === "worksheet"
            ? { scope: { kind: "worksheet" as const, sheetId: namedRange.scope.sheetId } }
            : namedRange.scope?.kind === "workbook"
              ? { scope: { kind: "workbook" as const } }
              : {}),
          ...(namedRange.source ? { source: { ...namedRange.source } } : {}),
          ...(namedRange.baseCell ? { baseCell: { ...namedRange.baseCell } } : {}),
        }
      : undefined;
  },

  getNamedRangeByStorageKey(this: WorkbookKernelContext, storageKey: string): NamedRange | undefined {
    const namedRange = this.state.namedRanges[storageKey];
    return namedRange
      ? {
          ...namedRange,
          start: { ...namedRange.start },
          end: { ...namedRange.end },
          ...(namedRange.scope?.kind === "worksheet"
            ? { scope: { kind: "worksheet" as const, sheetId: namedRange.scope.sheetId } }
            : namedRange.scope?.kind === "workbook"
              ? { scope: { kind: "workbook" as const } }
              : {}),
          ...(namedRange.source ? { source: { ...namedRange.source } } : {}),
          ...(namedRange.baseCell ? { baseCell: { ...namedRange.baseCell } } : {}),
        }
      : undefined;
  },

  getNamedRanges(this: WorkbookKernelContext): Record<string, NamedRange> {
    const result: Record<string, NamedRange> = {};
    for (const [key, namedRange] of Object.entries(this.state.namedRanges)) {
      result[key] = {
        ...namedRange,
        start: { ...namedRange.start },
        end: { ...namedRange.end },
        ...(namedRange.scope?.kind === "worksheet"
          ? { scope: { kind: "worksheet" as const, sheetId: namedRange.scope.sheetId } }
          : namedRange.scope?.kind === "workbook"
            ? { scope: { kind: "workbook" as const } }
            : {}),
        ...(namedRange.source ? { source: { ...namedRange.source } } : {}),
        ...(namedRange.baseCell ? { baseCell: { ...namedRange.baseCell } } : {}),
      };
    }
    return result;
  },

  evaluateDefinedNameValue(this: WorkbookKernelContext, storageKey: string, contextSheetId: string = this.state.sheetOrder[0], contextCell: CellCoord = { row: 0, col: 0 }): CellValue | undefined {
    const namedRange = this.state.namedRanges[storageKey];
    if (!namedRange) return undefined;
    if (namedRange.referenceError) return new SpreadsheetError(ErrorType.REF);
    if (!namedRange.refersTo) {
      const cells = this.state.sheets[namedRange.sheetId]?.cells;
      const key = cellKey(namedRange.start.row, namedRange.start.col);
      return cells && Object.prototype.hasOwnProperty.call(cells, key)
        ? cells[key]?.value ?? null
        : null;
    }

    const snapshot = cloneDocument(this.state);
    const evaluationSheetId = snapshot.sheets[contextSheetId]
      ? contextSheetId
      : snapshot.sheetOrder[0];
    const evaluationSheet = snapshot.sheets[evaluationSheetId];
    if (!evaluationSheet) return new SpreadsheetError(ErrorType.REF);
    const contextCoord = this.resolveSheetCoord(evaluationSheet, contextCell);
    const coord = {
      row: (evaluationSheet.gridRows ?? snapshot.config.rows) + 1,
      col: (evaluationSheet.gridCols ?? snapshot.config.cols) + 1,
    };
    const snapshotNamedRange = snapshot.namedRanges[storageKey];
    if (snapshotNamedRange?.refersTo) {
      const originalBaseCell = namedRange.baseCell ?? namedRange.start;
      snapshot.namedRanges[storageKey] = {
        ...snapshotNamedRange,
        baseCell: {
          row: coord.row - contextCoord.row + originalBaseCell.row,
          col: coord.col - contextCoord.col + originalBaseCell.col,
        },
      };
    }
    const scope = getNamedRangeScope(namedRange);
    let qualifier: string;
    if (scope.kind === "worksheet") {
      const scopeSheet = snapshot.sheets[scope.sheetId];
      if (!scopeSheet) return new SpreadsheetError(ErrorType.REF);
      qualifier = `'${scopeSheet.name.replace(/'/g, "''")}'`;
    } else {
      qualifier = "MSHEET_WORKBOOK";
      while (Object.values(snapshot.sheets).some(
        (sheet) => sheet.name.toUpperCase() === qualifier,
      )) qualifier = `_${qualifier}`;
    }
    const key = cellKey(coord.row, coord.col);
    evaluationSheet.cells[key] = {
      input: `=${qualifier}!${namedRange.name}`,
      value: null,
    };
    parseInput(
      evaluationSheet.cells[key],
      this.numericBackend,
      this.locale,
      this.dateOrderPreference,
      this.decimalSeparator,
      this.thousandsSeparator,
      this.functionLanguage,
      "canonical",
      this.formulaFunctionRegistry,
    );
    const formulaPlan = rebuildFormulaRecalcPlan(
      snapshot.sheets,
      snapshot.sheetOrder,
      snapshot.namedRanges,
      this.formulaFunctionRegistry,
      snapshot.tables,
      qualifier,
    );
    recalculate(snapshot.sheets, snapshot.sheetOrder, this.numericBackend, {
      locale: this.locale,
      dateOrderPreference: this.dateOrderPreference,
      decimalSeparator: this.decimalSeparator,
      thousandsSeparator: this.thousandsSeparator,
      namedRanges: snapshot.namedRanges,
      tables: snapshot.tables,
      formulaPlan,
      functionRegistry: this.formulaFunctionRegistry,
      resolvePivotData: (request) => this.resolveFormulaPivotData(request),
      workbookName: qualifier,
    });
    return evaluationSheet.cells[key]?.value;
  },

  resolveGoToTarget(this: WorkbookKernelContext, input: string, activeSheetId: string = this.state.sheetOrder[0]): SpreadsheetGoToResult {
    return resolveSpreadsheetGoToTarget(input, this.state, activeSheetId);
  },

  findCells(this: WorkbookKernelContext, options: SpreadsheetFindOptions): SpreadsheetFindMatch[] {
    return findSpreadsheetCells(this.state, options, {
      locale: this.locale,
      dateOrderPreference: this.dateOrderPreference,
      decimalSeparator: this.decimalSeparator,
      thousandsSeparator: this.thousandsSeparator,
      functionLanguage: this.functionLanguage,
      functionRegistry: this.formulaFunctionRegistry,
    });
  },

  findNextCell(this: WorkbookKernelContext, options: SpreadsheetFindOptions): SpreadsheetFindNextResult {
    return findNextSpreadsheetCell(this.state, options, {
      locale: this.locale,
      dateOrderPreference: this.dateOrderPreference,
      decimalSeparator: this.decimalSeparator,
      thousandsSeparator: this.thousandsSeparator,
      functionLanguage: this.functionLanguage,
      functionRegistry: this.formulaFunctionRegistry,
    });
  },
};
export type SheetsMethods = typeof sheetsMethods;

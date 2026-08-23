import { type CellCoord, type CellData, type CellValue, type CellWrite, type CreateSpreadsheetTableOptions, type DataValidationOperand, type DataValidationRule, type DeletedTableColumnInvalidation, MAX_TRIM_WHITESPACE_CELLS, type RectBounds, type SelectionRange, type SpreadsheetDocumentState, type SpreadsheetRangeRemoveDuplicatesOptions, type SpreadsheetRangeRemoveDuplicatesResult, type SpreadsheetTable, type SpreadsheetTableColumn, type SpreadsheetTableFilter, type SpreadsheetTableInput, type SpreadsheetTableRemoveDuplicatesResult, type SpreadsheetTableSortKey, type SpreadsheetTableSortResult, type SpreadsheetTableStyleOptions, type SpreadsheetTableTotalFunction, type SpreadsheetTrimWhitespaceResult, TABLE_TOTAL_LABEL, TABLE_TOTAL_SUBTOTAL_FUNCTIONS, type TableAutoExpansionCandidate, type TableAutoExpansionCellEdit, type TableAutoExpansionPlan, type TableBodyRowMetrics, type TableCalculatedColumnCellEdit, type TableColumnRename, type Worksheet, type WorksheetColorTarget, type WorksheetFilter, type WorksheetFilterCriterion, type WorksheetFilterSort, type WorksheetFilterTarget, areBoundsEqual, boundsContainCoord, boundsToCellRange, boundsToRegion, cellKey, cloneCalculatedFormulaOverrides, cloneCellFormat, cloneFilterCriterion, cloneSpreadsheetTables, cloneTableColumnTotal, coalesceSelectionRanges, createSpreadsheetTableColumnNames, createSpreadsheetTableColumns, doBoundsIntersect, doSpreadsheetTableRangesOverlap, findSpreadsheetTableByName, formatA1Range, formatStructuredReferenceColumn, getCellColorValue, getSpreadsheetTableBounds, getSpreadsheetTableColumnDataBodyBounds, getSpreadsheetTableDataBodyBounds, getSpreadsheetTableFilterBounds, getSpreadsheetTableTotalRowIndex, getWorksheetEffectiveHiddenColumns, invalidateTableColumnRefsInFormula, isError, isFormulaInput, isNumericValue, isValidSpreadsheetTableName, normalizeBounds, normalizeNamedRangeKey, normalizeSpreadsheetTableBounds, normalizeSpreadsheetTableNameKey, normalizeSpreadsheetTableStyleOptions, normalizeWorksheetColor, parseCellCoordKey, parseInput, renameTableColumnRefsInFormula, renameTableRefsInFormula, translateFormulaReferences, withCalculatedFormulaOverrides } from "./workbook-kernel-shared";
import type { WorkbookKernelContext } from "./workbook-kernel-context";
import { rewriteConditionalFormatConditionFormulas } from "./conditional-format-formulas";
import { nextGeneratedIdOrdinal } from "./generated-id";

function isTableBoundsWithinGrid(
  bounds: RectBounds,
  grid: { rows: number; cols: number },
): boolean {
  return bounds.topLeft.row >= 0
    && bounds.topLeft.col >= 0
    && bounds.bottomRight.row < grid.rows
    && bounds.bottomRight.col < grid.cols;
}

export const tablesMethods = {
  createTable(this: WorkbookKernelContext, input: SpreadsheetTableInput): SpreadsheetTable | null {
    const sheet = this.state.sheets[input.sheetId];
    if (!sheet) return null;

    const bounds = this.normalizeTableBounds(input.start, input.end ?? input.start);
    if (!bounds || !isTableBoundsWithinGrid(bounds, this.getSheetGridSize(input.sheetId))) {
      return null;
    }
    if (this.hasPivotGeneratedRegionIntersection(input.sheetId, bounds)) {
      return null;
    }

    const name = input.name?.trim() || this.nextDefaultTableName();
    if (!this.isTableNameAvailable(name)) return null;

    const range = boundsToCellRange(bounds);
    const probe = {
      sheetId: input.sheetId,
      range,
    };
    if (
      Object.values(this.state.tables).some((table) =>
        doSpreadsheetTableRangesOverlap(table, probe)
      )
    ) {
      return null;
    }

    const hasHeaders = input.hasHeaders ?? true;
    const columnNames = this.getTableColumnNames(sheet, bounds, hasHeaders);
    const table: SpreadsheetTable = {
      id: this.nextTableId(),
      name,
      sheetId: input.sheetId,
      range,
      hasHeaders,
      style: normalizeSpreadsheetTableStyleOptions(undefined),
      columns: createSpreadsheetTableColumns(columnNames),
    };

    this.updateDocument((document) => {
      document.tables[table.id] = table;
    }, {
      formulaPlan: "rebuild",
      reapplyFilters: false,
      dirtyPivotSourceRanges: [{ sheetId: table.sheetId, range: table.range }],
    });

    return this.cloneTable(table);
  },

  createTableFromRange(this: WorkbookKernelContext, sheetId: string, bounds: RectBounds, options: CreateSpreadsheetTableOptions = {}): SpreadsheetTable | null {
    return this.createTable({
      sheetId,
      start: bounds.topLeft,
      end: bounds.bottomRight,
      name: options.name,
      hasHeaders: options.hasHeaders,
    });
  },

  resizeTable(this: WorkbookKernelContext, tableIdOrName: string, bounds: RectBounds): SpreadsheetTable | null {
    const table = this.resolveTable(tableIdOrName);
    if (!table) return null;

    const sheet = this.state.sheets[table.sheetId];
    if (!sheet) return null;

    const nextBounds = this.normalizeTableBounds(bounds.topLeft, bounds.bottomRight);
    if (
      !nextBounds
      || !isTableBoundsWithinGrid(nextBounds, this.getSheetGridSize(table.sheetId))
    ) return null;

    const currentBounds = normalizeSpreadsheetTableBounds(table.range.start, table.range.end);
    if (areBoundsEqual(currentBounds, nextBounds)) return null;
    if (this.hasPivotGeneratedRegionIntersection(table.sheetId, nextBounds)) {
      return null;
    }

    const range = boundsToCellRange(nextBounds);
    const probe = {
      sheetId: table.sheetId,
      range,
    };
    if (
      Object.values(this.state.tables).some((candidate) =>
        candidate.id !== table.id
        && doSpreadsheetTableRangesOverlap(candidate, probe)
      )
    ) {
      return null;
    }

    const columns = this.getResizedTableColumns(sheet, table, nextBounds);
    const resizedProbe: SpreadsheetTable = {
      ...table,
      range,
      columns,
    };
    const filterBounds = getSpreadsheetTableFilterBounds(resizedProbe);
    const filter = this.getResizedTableFilter(table.filter, filterBounds);
    const shouldUpdateFilteredRows = !!table.filter || !!filter;
    const resizedTable: SpreadsheetTable = {
      ...table,
      range,
      columns,
      ...(filter ? { filter } : {}),
    };
    if (!filter) delete resizedTable.filter;

    this.updateDocument((document) => {
      const target = document.tables[table.id];
      if (!target) return;
      if (table.showTotals) {
        this.clearTableTotalRowCells(document, table);
      }

      target.range = range;
      target.columns = columns.map((column) => ({
        ...column,
        ...withCalculatedFormulaOverrides(column.calculatedFormulaOverrides),
        ...(column.total ? { total: cloneTableColumnTotal(column.total) } : {}),
      }));
      if (filter) {
        target.filter = {
          criteria: Object.fromEntries(
            Object.entries(filter.criteria).map(([col, criterion]) => [
              col,
              cloneFilterCriterion(criterion),
            ]),
          ) as Record<number, WorksheetFilterCriterion>,
          ...(filter.sort ? { sort: this.cloneFilterSort(filter.sort) } : {}),
        };
      } else {
        delete target.filter;
      }
      if (shouldUpdateFilteredRows) {
        const targetSheet = document.sheets[target.sheetId];
        if (targetSheet) {
          targetSheet.filteredRows = this.evaluateFilterRegionsForSheet(targetSheet, document.tables);
        }
      }
      this.applyTableCalculatedColumnCells(document, target);
      if (target.showTotals) {
        this.applyTableTotalRowCells(document, target);
      }
    }, {
      formulaPlan: "rebuild",
      reapplyFilters: false,
      dirtyPivotSourceTableIds: [table.id],
      dirtyPivotSourceRanges: [
        { sheetId: table.sheetId, range: table.range },
        { sheetId: table.sheetId, range },
      ],
    });

    return this.cloneTable(resizedTable);
  },

  setTableTotalRow(this: WorkbookKernelContext, tableIdOrName: string, showTotals: boolean): SpreadsheetTable | null {
    const table = this.resolveTable(tableIdOrName);
    if (!table || !!table.showTotals === showTotals) return null;

    const sheet = this.state.sheets[table.sheetId];
    if (!sheet) return null;

    const currentBounds = getSpreadsheetTableBounds(table);
    const nextBounds = showTotals
      ? {
          topLeft: { ...currentBounds.topLeft },
          bottomRight: {
            row: currentBounds.bottomRight.row + 1,
            col: currentBounds.bottomRight.col,
          },
        }
      : {
          topLeft: { ...currentBounds.topLeft },
          bottomRight: {
            row: currentBounds.bottomRight.row - 1,
            col: currentBounds.bottomRight.col,
          },
        };

    const normalizedBounds = this.normalizeTableBounds(nextBounds.topLeft, nextBounds.bottomRight);
    if (
      !normalizedBounds
      || !isTableBoundsWithinGrid(normalizedBounds, this.getSheetGridSize(table.sheetId))
    ) return null;
    if (this.hasPivotGeneratedRegionIntersection(table.sheetId, normalizedBounds)) {
      return null;
    }
    if (showTotals && this.rowSegmentHasContent(sheet, nextBounds.bottomRight.row, nextBounds)) {
      return null;
    }
    if (this.tableBoundsOverlapOtherTable(table, normalizedBounds)) {
      return null;
    }

    const nextTable: SpreadsheetTable = {
      ...table,
      range: boundsToCellRange(normalizedBounds),
      ...(showTotals ? { showTotals: true } : {}),
    };
    if (!showTotals) delete nextTable.showTotals;

    this.updateDocument((document) => {
      const target = document.tables[table.id];
      if (!target) return;
      if (table.showTotals) {
        this.clearTableTotalRowCells(document, table);
      }

      target.range = boundsToCellRange(normalizedBounds);
      if (showTotals) {
        target.showTotals = true;
      } else {
        delete target.showTotals;
      }

      if (target.filter || table.filter) {
        const targetSheet = document.sheets[target.sheetId];
        if (targetSheet) {
          targetSheet.filteredRows = this.evaluateFilterRegionsForSheet(targetSheet, document.tables);
        }
      }
      if (target.showTotals) {
        this.applyTableTotalRowCells(document, target);
      }
    }, {
      formulaPlan: "rebuild",
      reapplyFilters: false,
      dirtyPivotSourceTableIds: [table.id],
      dirtyPivotSourceRanges: [
        { sheetId: table.sheetId, range: table.range },
        { sheetId: table.sheetId, range: nextTable.range },
      ],
    });

    return this.cloneTable(nextTable);
  },

  setTableColumnTotal(this: WorkbookKernelContext, tableIdOrName: string, columnIdOrIndex: string | number, totalFunction: SpreadsheetTableTotalFunction): SpreadsheetTable | null {
    const table = this.resolveTable(tableIdOrName);
    if (!table) return null;
    if (totalFunction !== "none" && !TABLE_TOTAL_SUBTOTAL_FUNCTIONS[totalFunction]) {
      return null;
    }

    const columnIndex = this.resolveTableColumnIndex(table, columnIdOrIndex);
    if (columnIndex < 0) return null;

    const currentColumn = table.columns[columnIndex];
    if (!currentColumn) return null;
    const currentFunction = currentColumn.total?.function ?? "none";
    if (currentFunction === totalFunction) return null;

    const columns = table.columns.map((column, index) => {
      if (index !== columnIndex) {
        return {
          ...column,
          ...(column.total ? { total: cloneTableColumnTotal(column.total) } : {}),
        };
      }

      const nextColumn: SpreadsheetTableColumn = { ...column };
      if (totalFunction === "none") {
        delete nextColumn.total;
      } else {
        nextColumn.total = { function: totalFunction };
      }
      return nextColumn;
    });
    const nextTable: SpreadsheetTable = {
      ...table,
      columns,
    };

    this.updateDocument((document) => {
      const target = document.tables[table.id];
      if (!target) return;
      target.columns = columns.map((column) => ({
        ...column,
        ...(column.total ? { total: cloneTableColumnTotal(column.total) } : {}),
      }));
      if (target.showTotals) {
        this.applyTableTotalRowCells(document, target);
      }
    }, {
      recalc: !!table.showTotals,
      reapplyFilters: false,
      dirtyPivotSourceTableIds: [table.id],
      dirtyPivotSourceRanges: [{ sheetId: table.sheetId, range: table.range }],
    });

    return this.cloneTable(nextTable);
  },

  setTableStyleOptions(this: WorkbookKernelContext, tableIdOrName: string, options: Partial<SpreadsheetTableStyleOptions>): SpreadsheetTable | null {
    const table = this.resolveTable(tableIdOrName);
    if (!table) return null;

    const currentStyle = normalizeSpreadsheetTableStyleOptions(undefined, table.style);
    const nextStyle = normalizeSpreadsheetTableStyleOptions(options, table.style);
    if (!nextStyle.showHeaderRow) {
      nextStyle.showFilterButtons = false;
    }
    const shouldClearTableFilter = !nextStyle.showHeaderRow && !!table.filter;
    if (this.tableStyleOptionsEqual(currentStyle, nextStyle) && !shouldClearTableFilter) {
      return null;
    }

    const nextTable: SpreadsheetTable = {
      ...table,
      style: nextStyle,
    };
    if (shouldClearTableFilter) {
      delete nextTable.filter;
    }

    this.updateDocument((document) => {
      const target = document.tables[table.id];
      if (!target) return;
      target.style = { ...nextStyle };
      if (!nextStyle.showHeaderRow && target.filter) {
        delete target.filter;
        const targetSheet = document.sheets[target.sheetId];
        if (targetSheet) {
          targetSheet.filteredRows = this.evaluateFilterRegionsForSheet(targetSheet, document.tables);
        }
      }
    }, { recalc: false, reapplyFilters: false });

    return this.cloneTable(nextTable);
  },

  renameTable(this: WorkbookKernelContext, tableIdOrName: string, name: string): boolean {
    const table = this.resolveTable(tableIdOrName);
    if (!table) return false;

    const nextName = name.trim();
    if (nextName === table.name) return false;
    if (!this.isTableNameAvailable(nextName, table.id)) return false;

    this.updateDocument((document) => {
      const target = document.tables[table.id];
      if (!target) return;
      const previousName = target.name;
      target.name = nextName;

      for (const column of target.columns) {
        if (!column.calculatedFormula) continue;
        column.calculatedFormula = renameTableRefsInFormula(
          column.calculatedFormula,
          previousName,
          nextName,
        );
      }

      for (const worksheet of Object.values(document.sheets)) {
        for (const cell of Object.values(worksheet.cells)) {
          const nextInput = renameTableRefsInFormula(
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
        this.rewriteDataValidationFormulaConditions(
          worksheet,
          (formula) => renameTableRefsInFormula(
            formula,
            previousName,
            nextName,
          ),
        );
      }

      this.rebuildFormulaPlan(document);
    }, {
      formulaPlan: "preserve",
      reapplyFilters: false,
      invalidateAllPivotSources: true,
    });

    return true;
  },

  removeTable(this: WorkbookKernelContext, tableIdOrName: string): boolean {
    const table = this.resolveTable(tableIdOrName);
    if (!table) return false;
    const shouldUpdateFilteredRows = !!table.filter;

    this.updateDocument((document) => {
      delete document.tables[table.id];
      if (shouldUpdateFilteredRows) {
        const targetSheet = document.sheets[table.sheetId];
        if (targetSheet) {
          targetSheet.filteredRows = this.evaluateFilterRegionsForSheet(targetSheet, document.tables);
        }
      }
    }, {
      formulaPlan: "rebuild",
      reapplyFilters: false,
      dirtyPivotSourceTableIds: [table.id],
      dirtyPivotSourceRanges: [{ sheetId: table.sheetId, range: table.range }],
    });

    return true;
  },

  insertTableRows(this: WorkbookKernelContext, tableIdOrName: string, startBodyRowIndex: number, count: number = 1): SpreadsheetTable | null {
    const table = this.resolveTable(tableIdOrName);
    const normalizedCount = this.normalizeStructuralCount(count);
    if (!table || normalizedCount === null) return null;

    const metrics = this.getTableBodyRowMetrics(table);
    if (
      !Number.isInteger(startBodyRowIndex)
      || startBodyRowIndex < 0
      || startBodyRowIndex > metrics.bodyRowCount
    ) {
      return null;
    }

    const nextBounds = {
      topLeft: { ...metrics.bounds.topLeft },
      bottomRight: {
        row: metrics.bounds.bottomRight.row + normalizedCount,
        col: metrics.bounds.bottomRight.col,
      },
    };
    if (!this.normalizeTableBounds(nextBounds.topLeft, nextBounds.bottomRight)) return null;

    const startRow = table.showTotals
      ? Math.min(metrics.bodyStartRow + startBodyRowIndex, metrics.bounds.bottomRight.row)
      : metrics.bodyStartRow + startBodyRowIndex;
    const inserted = this.applyRowStructuralEdit(
      table.sheetId,
      startRow,
      normalizedCount,
      "insert",
      { tableId: table.id, bounds: nextBounds },
    );

    return inserted ? this.getTable(table.id) ?? null : null;
  },

  deleteTableRows(this: WorkbookKernelContext, tableIdOrName: string, startBodyRowIndex: number, count: number = 1): SpreadsheetTable | null {
    const table = this.resolveTable(tableIdOrName);
    const normalizedCount = this.normalizeStructuralCount(count);
    if (!table || normalizedCount === null) return null;

    const metrics = this.getTableBodyRowMetrics(table);
    if (
      metrics.bodyRowCount <= 0
      || !Number.isInteger(startBodyRowIndex)
      || startBodyRowIndex < 0
      || startBodyRowIndex >= metrics.bodyRowCount
    ) {
      return null;
    }

    const actualCount = Math.min(normalizedCount, metrics.bodyRowCount - startBodyRowIndex);
    const nextBounds = {
      topLeft: { ...metrics.bounds.topLeft },
      bottomRight: {
        row: metrics.bounds.bottomRight.row - actualCount,
        col: metrics.bounds.bottomRight.col,
      },
    };
    if (!this.normalizeTableBounds(nextBounds.topLeft, nextBounds.bottomRight)) return null;

    const deleted = this.applyRowStructuralEdit(
      table.sheetId,
      metrics.bodyStartRow + startBodyRowIndex,
      actualCount,
      "delete",
      { tableId: table.id, bounds: nextBounds },
    );

    return deleted ? this.getTable(table.id) ?? null : null;
  },

  canTrimWhitespaceInRanges(this: WorkbookKernelContext, sheetId: string, ranges: readonly SelectionRange[]): boolean {
    return this.normalizeTrimWhitespaceRanges(sheetId, ranges) !== null;
  },

  trimWhitespaceInRanges(this: WorkbookKernelContext, sheetId: string, ranges: readonly SelectionRange[]): SpreadsheetTrimWhitespaceResult | null {
    const normalizedRanges = this.normalizeTrimWhitespaceRanges(sheetId, ranges);
    const sheet = this.state.sheets[sheetId];
    if (!normalizedRanges || !sheet) return null;

    const writes: CellWrite[] = [];
    let scannedCellCount = 0;
    for (const range of normalizedRanges) {
      const bounds = normalizeBounds(range);
      for (let row = bounds.topLeft.row; row <= bounds.bottomRight.row; row += 1) {
        for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
          scannedCellCount += 1;
          const cell = sheet.cells[cellKey(row, col)];
          if (!this.isDurableLiteralTextCell(cell)) continue;

          const normalizedText = this.trimOrdinarySpaces(cell.value);
          if (normalizedText === cell.value) continue;
          writes.push(normalizedText === ""
            ? { kind: "clear-input", sheetId, row, col }
            : {
                kind: "literal-value",
                sheetId,
                row,
                col,
                input: normalizedText,
                value: normalizedText,
                source: { kind: "text" },
                ...(cell.format ? { format: cell.format } : {}),
              });
        }
      }
    }

    const result = this.writeCells(writes);
    return {
      ...result,
      changedCellCount: result.ok ? writes.length : 0,
      scannedCellCount,
    };
  },

  canRemoveDuplicatesFromRange(this: WorkbookKernelContext, sheetId: string, range: SelectionRange, columnIndexes: readonly number[], options: SpreadsheetRangeRemoveDuplicatesOptions = {}): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return false;

    const bounds = normalizeBounds(range);
    const width = bounds.bottomRight.col - bounds.topLeft.col + 1;
    const height = bounds.bottomRight.row - bounds.topLeft.row + 1;
    const duplicateColumnIndexes = this.normalizeRangeDuplicateColumnIndexes(
      bounds,
      columnIndexes,
    );
    const hasHeaders = options.hasHeaders ?? false;
    const dataStartRow = bounds.topLeft.row + (hasHeaders ? 1 : 0);

    return bounds.topLeft.row >= 0
      && bounds.topLeft.col >= 0
      && bounds.bottomRight.row < this.state.config.rows
      && bounds.bottomRight.col < this.state.config.cols
      && width * height <= 100_000
      && duplicateColumnIndexes.length > 0
      && dataStartRow <= bounds.bottomRight.row
      && !this.hasPivotGeneratedRegionIntersection(sheetId, bounds)
      && !this.hasMergeInRange(sheetId, bounds)
      && !this.hasSpillInRange(sheet, bounds)
      && !Object.values(this.state.tables).some((table) => (
        table.sheetId === sheetId
        && doBoundsIntersect(bounds, getSpreadsheetTableBounds(table))
      ));
  },

  removeDuplicatesFromRange(this: WorkbookKernelContext, sheetId: string, range: SelectionRange, columnIndexes: readonly number[], options: SpreadsheetRangeRemoveDuplicatesOptions = {}): SpreadsheetRangeRemoveDuplicatesResult | null {
    if (!this.canRemoveDuplicatesFromRange(sheetId, range, columnIndexes, options)) {
      return null;
    }

    const sheet = this.state.sheets[sheetId];
    if (!sheet) return null;

    const bounds = normalizeBounds(range);
    const duplicateColumnIndexes = this.normalizeRangeDuplicateColumnIndexes(
      bounds,
      columnIndexes,
    );
    const hasHeaders = options.hasHeaders ?? false;
    const dataStartRow = bounds.topLeft.row + (hasHeaders ? 1 : 0);
    const rowPlan = this.getRangeRemoveDuplicatesRowPlan(
      sheet,
      bounds,
      dataStartRow,
      duplicateColumnIndexes,
    );
    const resultBounds = {
      topLeft: { ...bounds.topLeft },
      bottomRight: {
        row: Math.max(bounds.topLeft.row, dataStartRow + rowPlan.keepRows.length - 1),
        col: bounds.bottomRight.col,
      },
    };

    if (rowPlan.duplicateRows.length > 0) {
      this.updateDocument((document) => {
        this.applyRangeRemoveDuplicatesRows(
          document,
          sheetId,
          bounds,
          dataStartRow,
          rowPlan.keepRows,
        );
        this.rebuildFormulaPlan(document);
      }, {
        invalidateAllPivotSources: true,
      });
    }

    return {
      range: boundsToCellRange(resultBounds),
      removedRowCount: rowPlan.duplicateRows.length,
      uniqueRowCount: rowPlan.keepRows.length,
    };
  },

  removeTableDuplicates(this: WorkbookKernelContext, tableIdOrName: string, columnIndexes: readonly number[]): SpreadsheetTableRemoveDuplicatesResult | null {
    const table = this.resolveTable(tableIdOrName);
    if (!table) return null;

    const sheet = this.state.sheets[table.sheetId];
    if (!sheet) return null;

    const metrics = this.getTableBodyRowMetrics(table);
    const duplicateColumnIndexes = this.normalizeTableDuplicateColumnIndexes(table, columnIndexes);
    if (duplicateColumnIndexes.length === 0) return null;

    if (metrics.bodyRowCount <= 0) {
      return {
        table: this.cloneTable(table),
        removedRowCount: 0,
        uniqueRowCount: 0,
      };
    }

    const bodyBounds = getSpreadsheetTableDataBodyBounds(table);
    if (
      !bodyBounds
      || this.hasPivotGeneratedRegionIntersection(table.sheetId, bodyBounds)
      || this.hasMergeInRange(table.sheetId, bodyBounds)
      || this.hasSpillInRange(sheet, bodyBounds)
    ) {
      return null;
    }

    const rowPlan = this.getTableRemoveDuplicatesRowPlan(sheet, table, duplicateColumnIndexes);
    if (rowPlan.duplicateRows.length === 0) {
      return {
        table: this.cloneTable(table),
        removedRowCount: 0,
        uniqueRowCount: rowPlan.keepRows.length,
      };
    }

    const nextBounds = {
      topLeft: { ...metrics.bounds.topLeft },
      bottomRight: {
        row: metrics.bounds.bottomRight.row - rowPlan.duplicateRows.length,
        col: metrics.bounds.bottomRight.col,
      },
    };
    const normalizedBounds = this.normalizeTableBounds(nextBounds.topLeft, nextBounds.bottomRight);
    if (!normalizedBounds) return null;

    this.updateDocument((document) => {
      const target = document.tables[table.id];
      const targetSheet = document.sheets[table.sheetId];
      if (!target || !targetSheet) return;

      this.applyTableRemoveDuplicatesRows(document, target, rowPlan.keepRows, normalizedBounds);
    }, { formulaPlan: "rebuild", invalidateAllPivotSources: true });

    const updatedTable = this.getTable(table.id);
    return updatedTable
      ? {
          table: updatedTable,
          removedRowCount: rowPlan.duplicateRows.length,
          uniqueRowCount: rowPlan.keepRows.length,
        }
      : null;
  },

  sortTableByColumns(this: WorkbookKernelContext, tableIdOrName: string, sortKeys: readonly SpreadsheetTableSortKey[]): SpreadsheetTableSortResult | null {
    const table = this.resolveTable(tableIdOrName);
    if (!table) return null;

    return this.sortTableByValueKeys(
      { kind: "table", sheetId: table.sheetId, tableId: table.id },
      sortKeys,
    );
  },

  insertTableColumns(this: WorkbookKernelContext, tableIdOrName: string, startColumnIndex: number, count: number = 1): SpreadsheetTable | null {
    const table = this.resolveTable(tableIdOrName);
    const normalizedCount = this.normalizeStructuralCount(count);
    if (!table || normalizedCount === null) return null;

    const bounds = getSpreadsheetTableBounds(table);
    const columnCount = bounds.bottomRight.col - bounds.topLeft.col + 1;
    if (
      !Number.isInteger(startColumnIndex)
      || startColumnIndex < 0
      || startColumnIndex > columnCount
    ) {
      return null;
    }

    const nextBounds = {
      topLeft: { ...bounds.topLeft },
      bottomRight: {
        row: bounds.bottomRight.row,
        col: bounds.bottomRight.col + normalizedCount,
      },
    };
    if (!this.normalizeTableBounds(nextBounds.topLeft, nextBounds.bottomRight)) return null;

    const startCol = bounds.topLeft.col + startColumnIndex;
    const inserted = this.applyColumnStructuralEdit(
      table.sheetId,
      startCol,
      normalizedCount,
      "insert",
      { tableId: table.id, bounds: nextBounds },
    );

    return inserted ? this.getTable(table.id) ?? null : null;
  },

  deleteTableColumns(this: WorkbookKernelContext, tableIdOrName: string, startColumnIndex: number, count: number = 1): SpreadsheetTable | null {
    const table = this.resolveTable(tableIdOrName);
    const normalizedCount = this.normalizeStructuralCount(count);
    if (!table || normalizedCount === null) return null;

    const bounds = getSpreadsheetTableBounds(table);
    const columnCount = bounds.bottomRight.col - bounds.topLeft.col + 1;
    if (
      columnCount <= 1
      || !Number.isInteger(startColumnIndex)
      || startColumnIndex < 0
      || startColumnIndex >= columnCount
    ) {
      return null;
    }

    const actualCount = Math.min(normalizedCount, columnCount - startColumnIndex);
    if (columnCount - actualCount < 1) return null;

    const nextBounds = {
      topLeft: { ...bounds.topLeft },
      bottomRight: {
        row: bounds.bottomRight.row,
        col: bounds.bottomRight.col - actualCount,
      },
    };
    if (!this.normalizeTableBounds(nextBounds.topLeft, nextBounds.bottomRight)) return null;

    const deleted = this.applyColumnStructuralEdit(
      table.sheetId,
      bounds.topLeft.col + startColumnIndex,
      actualCount,
      "delete",
      { tableId: table.id, bounds: nextBounds },
    );

    return deleted ? this.getTable(table.id) ?? null : null;
  },

  getTable(this: WorkbookKernelContext, tableIdOrName: string): SpreadsheetTable | undefined {
    const table = this.resolveTable(tableIdOrName);
    return table ? this.cloneTable(table) : undefined;
  },

  getTables(this: WorkbookKernelContext): Record<string, SpreadsheetTable> {
    return cloneSpreadsheetTables(this.state.tables);
  },

  applyTableFilter(this: WorkbookKernelContext, target: Extract<WorksheetFilterTarget, { kind: "table" }>, criteria: Record<number, WorksheetFilterCriterion>): boolean {
    const table = this.resolveTableTarget(target);
    if (!table) return false;
    if (!this.isTableAutoFilterAvailable(table)) return false;

    const bounds = getSpreadsheetTableFilterBounds(table);
    const nextFilter: WorksheetFilter = {
      range: boundsToRegion(bounds),
      criteria: this.normalizeFilterCriteria(criteria, bounds),
      sort: this.normalizeFilterSort(table.filter?.sort, bounds),
    };
    if (this.filtersEqual(this.getTableWorksheetFilter(table), nextFilter)) {
      return false;
    }

    this.updateDocument((document) => {
      const targetTable = document.tables[target.tableId];
      if (!targetTable || targetTable.sheetId !== target.sheetId) return;

      this.setTableFilterFromWorksheetFilter(targetTable, nextFilter);
      const targetSheet = document.sheets[targetTable.sheetId];
      if (!targetSheet) return;
      targetSheet.filteredRows = this.evaluateFilterRegionsForSheet(targetSheet, document.tables);
    }, { reapplyFilters: false });

    return true;
  },

  clearTableFilter(this: WorkbookKernelContext, target: Extract<WorksheetFilterTarget, { kind: "table" }>): boolean {
    const table = this.resolveTableTarget(target);
    if (!table?.filter) return false;

    this.updateDocument((document) => {
      const targetTable = document.tables[target.tableId];
      if (!targetTable || targetTable.sheetId !== target.sheetId) return;

      delete targetTable.filter;
      const targetSheet = document.sheets[targetTable.sheetId];
      if (!targetSheet) return;
      targetSheet.filteredRows = this.evaluateFilterRegionsForSheet(targetSheet, document.tables);
    }, { reapplyFilters: false });

    return true;
  },

  sortTableByColumn(this: WorkbookKernelContext, target: Extract<WorksheetFilterTarget, { kind: "table" }>, sortCol: number, order: "asc" | "desc" = "asc"): boolean {
    const table = this.resolveTableTarget(target);
    if (!table) return false;

    const bounds = getSpreadsheetTableBounds(table);
    return this.sortTableByValueKeys(target, [{
      columnIndex: sortCol - bounds.topLeft.col,
      order,
    }]) !== null;
  },

  sortTableByValueKeys(this: WorkbookKernelContext, target: Extract<WorksheetFilterTarget, { kind: "table" }>, sortKeys: readonly SpreadsheetTableSortKey[]): SpreadsheetTableSortResult | null {
    const table = this.resolveTableTarget(target);
    const sheet = table ? this.state.sheets[table.sheetId] : undefined;
    if (!table || !sheet) return null;
    if (!this.isTableAutoFilterAvailable(table)) return null;

    const normalized = getSpreadsheetTableFilterBounds(table);
    const normalizedKeys = this.normalizeTableSortKeys(table, sortKeys);
    if (normalizedKeys.length === 0) return null;

    const firstSortCol = normalized.topLeft.col + normalizedKeys[0]!.columnIndex;
    if (!this.canSortRange(table.sheetId, sheet, normalized, firstSortCol)) {
      return null;
    }
    if (
      normalizedKeys.some((key) => {
        const col = normalized.topLeft.col + key.columnIndex;
        return col < normalized.topLeft.col || col > normalized.bottomRight.col;
      })
    ) {
      return null;
    }

    const nextSort = this.normalizeFilterSort(
      { kind: "value", col: firstSortCol, order: normalizedKeys[0]!.order },
      normalized,
    );
    if (!nextSort) return null;

    const sortStateChanged = !this.filterSortsEqual(table.filter?.sort, nextSort);
    const rowIndexes = this.getSortableRowIndexes(normalized);
    const collator = new Intl.Collator(this.locale, {
      numeric: true,
      sensitivity: "base",
    });
    const sortedRows = [...rowIndexes].sort((left, right) => {
      for (const key of normalizedKeys) {
        const sortCol = normalized.topLeft.col + key.columnIndex;
        const comparison = this.compareCellsForSort(
          sheet.cells[cellKey(left, sortCol)]?.value ?? null,
          sheet.cells[cellKey(right, sortCol)]?.value ?? null,
          key.order,
          collator,
        );
        if (comparison !== 0) return comparison;
      }
      return left - right;
    });

    const rowOrderChanged = !rowIndexes.every((row, index) => row === sortedRows[index]);
    if (!rowOrderChanged && !sortStateChanged) {
      return null;
    }

    if (rowOrderChanged) {
      this.reorderRangeRows(table.sheetId, normalized, rowIndexes, sortedRows);
    }
    if (sortStateChanged) {
      this.updateTableFilterSort(target, nextSort);
    }

    const updatedTable = this.getTable(table.id);
    return updatedTable
      ? {
          table: updatedTable,
          sortKeys: normalizedKeys,
          rowOrderChanged,
          sortStateChanged,
        }
      : null;
  },

  sortTableByColor(this: WorkbookKernelContext, filterTarget: Extract<WorksheetFilterTarget, { kind: "table" }>, sortCol: number, target: WorksheetColorTarget, color?: string): boolean {
    const table = this.resolveTableTarget(filterTarget);
    const sheet = table ? this.state.sheets[table.sheetId] : undefined;
    if (!table || !sheet) return false;
    if (!this.isTableAutoFilterAvailable(table)) return false;

    const normalized = getSpreadsheetTableFilterBounds(table);
    if (!this.canSortRange(table.sheetId, sheet, normalized, sortCol)) {
      return false;
    }

    const nextSort = this.normalizeFilterSort(
      { kind: "color", col: sortCol, target, ...(color ? { color } : {}) },
      normalized,
    );
    if (!nextSort) return false;

    const normalizedColor = nextSort.kind === "color"
      ? normalizeWorksheetColor(nextSort.color)
      : normalizeWorksheetColor(color);
    const sortStateChanged = !this.filterSortsEqual(table.filter?.sort, nextSort);
    const rowIndexes = this.getSortableRowIndexes(normalized);
    const sortedRows = [...rowIndexes].sort((left, right) => {
      const leftMatches = getCellColorValue(sheet.cells[cellKey(left, sortCol)], target) === normalizedColor;
      const rightMatches = getCellColorValue(sheet.cells[cellKey(right, sortCol)], target) === normalizedColor;
      if (leftMatches === rightMatches) {
        return left - right;
      }
      return leftMatches ? -1 : 1;
    });

    if (rowIndexes.every((row, index) => row === sortedRows[index])) {
      if (!sortStateChanged) {
        return false;
      }
      this.updateTableFilterSort(filterTarget, nextSort);
      return true;
    }

    this.reorderRangeRows(table.sheetId, normalized, rowIndexes, sortedRows);
    this.updateTableFilterSort(filterTarget, nextSort);
    return true;
  },

  isColumnHidden(this: WorkbookKernelContext, sheetId: string, col: number): boolean {
    return !!getWorksheetEffectiveHiddenColumns(this.state.sheets[sheetId])[col];
  },

  nextSheetId(this: WorkbookKernelContext): string {
    this.sheetCounter = nextGeneratedIdOrdinal(this.sheetCounter, "Worksheet");
    return `sheet_${this.sheetCounter}`;
  },

  nextTableId(this: WorkbookKernelContext): string {
    this.tableCounter = nextGeneratedIdOrdinal(this.tableCounter, "Table");
    return `table_${this.tableCounter}`;
  },

  nextDefaultTableName(this: WorkbookKernelContext): string {
    let index = 1;
    while (!this.isTableNameAvailable(`Table${index}`)) {
      index += 1;
    }
    return `Table${index}`;
  },

  normalizeTableBounds(this: WorkbookKernelContext, start: CellCoord, end: CellCoord): RectBounds | null {
    if (
      !Number.isInteger(start.row)
      || !Number.isInteger(start.col)
      || !Number.isInteger(end.row)
      || !Number.isInteger(end.col)
    ) {
      return null;
    }

    const bounds = normalizeSpreadsheetTableBounds(start, end);
    if (
      bounds.topLeft.row < 0
      || bounds.topLeft.col < 0
      || bounds.bottomRight.row >= this.state.config.rows
      || bounds.bottomRight.col >= this.state.config.cols
    ) {
      return null;
    }

    return bounds;
  },

  getTableBodyRowMetrics(this: WorkbookKernelContext, table: SpreadsheetTable): TableBodyRowMetrics {
    const bounds = getSpreadsheetTableBounds(table);
    const dataBodyBounds = getSpreadsheetTableDataBodyBounds(table);
    const bodyStartRow = table.hasHeaders ? bounds.topLeft.row + 1 : bounds.topLeft.row;
    const bodyEndRow = dataBodyBounds?.bottomRight.row ?? bodyStartRow - 1;
    return {
      bounds,
      bodyStartRow,
      bodyRowCount: Math.max(0, bodyEndRow - bodyStartRow + 1),
    };
  },

  normalizeTableDuplicateColumnIndexes(this: WorkbookKernelContext, table: SpreadsheetTable, columnIndexes: readonly number[]): number[] {
    const columnCount = table.columns.length;
    return [...new Set(columnIndexes)]
      .filter((index) => Number.isInteger(index) && index >= 0 && index < columnCount)
      .sort((left, right) => left - right);
  },

  normalizeRangeDuplicateColumnIndexes(this: WorkbookKernelContext, bounds: RectBounds, columnIndexes: readonly number[]): number[] {
    const columnCount = bounds.bottomRight.col - bounds.topLeft.col + 1;
    return [...new Set(columnIndexes)]
      .filter((index) => Number.isInteger(index) && index >= 0 && index < columnCount)
      .sort((left, right) => left - right);
  },

  normalizeTrimWhitespaceRanges(this: WorkbookKernelContext, sheetId: string, ranges: readonly SelectionRange[]): SelectionRange[] | null {
    if (!this.state.sheets[sheetId] || ranges.length === 0) return null;
    for (const range of ranges) {
      if (
        !Number.isInteger(range.start.row)
        || !Number.isInteger(range.start.col)
        || !Number.isInteger(range.end.row)
        || !Number.isInteger(range.end.col)
      ) {
        return null;
      }
    }

    const grid = this.getSheetGridSize(sheetId);
    const normalized = coalesceSelectionRanges(ranges);
    let cellCount = 0;
    for (const range of normalized) {
      const bounds = normalizeBounds(range);
      if (
        bounds.topLeft.row < 0
        || bounds.topLeft.col < 0
        || bounds.bottomRight.row >= grid.rows
        || bounds.bottomRight.col >= grid.cols
        || this.hasPivotGeneratedRegionIntersection(sheetId, bounds)
      ) {
        return null;
      }
      cellCount += (bounds.bottomRight.row - bounds.topLeft.row + 1)
        * (bounds.bottomRight.col - bounds.topLeft.col + 1);
      if (cellCount > MAX_TRIM_WHITESPACE_CELLS) return null;
    }
    return normalized.map((range) => ({
      start: { ...range.start },
      end: { ...range.end },
    }));
  },

  isDurableLiteralTextCell(this: WorkbookKernelContext, cell: CellData | undefined): cell is CellData & {
    value: string;
  } {
    if (!cell || typeof cell.value !== "string" || cell.input === "") return false;
    return cell.source?.kind === "text" || cell.source === undefined;
  },

  trimOrdinarySpaces(this: WorkbookKernelContext, text: string): string {
    return text.replace(/ +/g, " ").replace(/^ | $/g, "");
  },

  getRangeRemoveDuplicatesRowPlan(this: WorkbookKernelContext, sheet: Worksheet, bounds: RectBounds, dataStartRow: number, columnIndexes: readonly number[]): { duplicateRows: number[]; keepRows: number[] } {
    const seen = new Set<string>();
    const duplicateRows: number[] = [];
    const keepRows: number[] = [];

    for (let row = dataStartRow; row <= bounds.bottomRight.row; row += 1) {
      const key = JSON.stringify(columnIndexes.map((columnIndex) => {
        const col = bounds.topLeft.col + columnIndex;
        return this.getRemoveDuplicatesValueKey(sheet.cells[cellKey(row, col)]?.value ?? null);
      }));
      if (seen.has(key)) {
        duplicateRows.push(row);
      } else {
        seen.add(key);
        keepRows.push(row);
      }
    }

    return { duplicateRows, keepRows };
  },

  getTableRemoveDuplicatesRowPlan(this: WorkbookKernelContext, sheet: Worksheet, table: SpreadsheetTable, columnIndexes: readonly number[]): { duplicateRows: number[]; keepRows: number[] } {
    const metrics = this.getTableBodyRowMetrics(table);
    const seen = new Set<string>();
    const duplicateRows: number[] = [];
    const keepRows: number[] = [];

    for (let offset = 0; offset < metrics.bodyRowCount; offset += 1) {
      const row = metrics.bodyStartRow + offset;
      const key = this.getTableRemoveDuplicatesRowKey(sheet, table, row, columnIndexes);
      if (seen.has(key)) {
        duplicateRows.push(row);
      } else {
        seen.add(key);
        keepRows.push(row);
      }
    }

    return { duplicateRows, keepRows };
  },

  getTableRemoveDuplicatesRowKey(this: WorkbookKernelContext, sheet: Worksheet, table: SpreadsheetTable, row: number, columnIndexes: readonly number[]): string {
    const bounds = getSpreadsheetTableBounds(table);
    return JSON.stringify(columnIndexes.map((columnIndex) => {
      const col = bounds.topLeft.col + columnIndex;
      return this.getRemoveDuplicatesValueKey(sheet.cells[cellKey(row, col)]?.value ?? null);
    }));
  },

  getRemoveDuplicatesValueKey(this: WorkbookKernelContext, value: CellValue): string {
    if (value === null || value === "") return "blank:";
    if (typeof value === "boolean") return `boolean:${value}`;
    if (typeof value === "string") return `text:${value.toLocaleLowerCase(this.locale)}`;
    if (typeof value === "number") return `number:${value}`;
    if (isNumericValue(value)) return `number:${this.numericBackend.toCanonicalString(value)}`;
    if (isError(value)) return `error:${value.type}`;
    return `text:${String(value).toLocaleLowerCase(this.locale)}`;
  },

  applyTableRemoveDuplicatesRows(this: WorkbookKernelContext, document: SpreadsheetDocumentState, table: SpreadsheetTable, keepRows: readonly number[], nextBounds: RectBounds): void {
    const sheet = document.sheets[table.sheetId];
    if (!sheet) return;

    const currentBounds = getSpreadsheetTableBounds(table);
    const metrics = this.getTableBodyRowMetrics(table);
    const rowSnapshots = new Map<number, Map<number, CellData | undefined>>();
    for (const sourceRow of keepRows) {
      const snapshot = new Map<number, CellData | undefined>();
      for (let col = currentBounds.topLeft.col; col <= currentBounds.bottomRight.col; col += 1) {
        const cell = sheet.cells[cellKey(sourceRow, col)];
        snapshot.set(col, cell ? this.cloneSortedCell(cell) : undefined);
      }
      rowSnapshots.set(sourceRow, snapshot);
    }

    table.columns = table.columns.map((column, columnIndex) => {
      const nextColumn = { ...column };
      delete nextColumn.calculatedFormulaOverrides;
      const overrides = this.projectRemoveDuplicatesCalculatedFormulaOverrides(
        column.calculatedFormulaOverrides,
        keepRows,
        metrics.bodyStartRow,
      );
      if (overrides) {
        nextColumn.calculatedFormulaOverrides = overrides;
      }
      nextColumn.index = columnIndex;
      return nextColumn;
    });

    for (let offset = 0; offset < keepRows.length; offset += 1) {
      const sourceRow = keepRows[offset]!;
      const destinationRow = metrics.bodyStartRow + offset;
      const snapshot = rowSnapshots.get(sourceRow);
      if (!snapshot) continue;

      for (let col = currentBounds.topLeft.col; col <= currentBounds.bottomRight.col; col += 1) {
        const key = cellKey(destinationRow, col);
        const sourceCell = snapshot.get(col);
        if (!sourceCell) {
          delete sheet.cells[key];
          continue;
        }

        sheet.cells[key] = this.prepareSortedCell(sourceCell, sourceRow, destinationRow);
      }
    }

    for (let row = metrics.bodyStartRow + keepRows.length; row <= currentBounds.bottomRight.row; row += 1) {
      for (let col = currentBounds.topLeft.col; col <= currentBounds.bottomRight.col; col += 1) {
        delete sheet.cells[cellKey(row, col)];
      }
    }

    table.range = boundsToCellRange(nextBounds, table.range.sheet);
    this.applyTableCalculatedColumnCells(document, table);
    if (table.showTotals) {
      this.applyTableTotalRowCells(document, table);
    }
  },

  applyRangeRemoveDuplicatesRows(this: WorkbookKernelContext, document: SpreadsheetDocumentState, sheetId: string, bounds: RectBounds, dataStartRow: number, keepRows: readonly number[]): void {
    const sheet = document.sheets[sheetId];
    if (!sheet) return;

    const rowSnapshots = new Map<number, Map<number, CellData | undefined>>();
    for (const sourceRow of keepRows) {
      const snapshot = new Map<number, CellData | undefined>();
      for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
        const cell = sheet.cells[cellKey(sourceRow, col)];
        snapshot.set(col, cell ? this.cloneSortedCell(cell) : undefined);
      }
      rowSnapshots.set(sourceRow, snapshot);
    }

    for (let offset = 0; offset < keepRows.length; offset += 1) {
      const sourceRow = keepRows[offset]!;
      const destinationRow = dataStartRow + offset;
      const snapshot = rowSnapshots.get(sourceRow);
      if (!snapshot) continue;

      for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
        const key = cellKey(destinationRow, col);
        const sourceCell = snapshot.get(col);
        if (!sourceCell) {
          delete sheet.cells[key];
          continue;
        }
        sheet.cells[key] = this.prepareSortedCell(sourceCell, sourceRow, destinationRow);
      }
    }

    for (let row = dataStartRow + keepRows.length; row <= bounds.bottomRight.row; row += 1) {
      for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
        delete sheet.cells[cellKey(row, col)];
      }
    }
  },

  projectRemoveDuplicatesCalculatedFormulaOverrides(this: WorkbookKernelContext, overrides: SpreadsheetTableColumn["calculatedFormulaOverrides"], keepRows: readonly number[], bodyStartRow: number): SpreadsheetTableColumn["calculatedFormulaOverrides"] {
    if (!overrides) return undefined;

    const nextOverrides: Record<number, true> = {};
    for (let offset = 0; offset < keepRows.length; offset += 1) {
      const sourceRow = keepRows[offset]!;
      if (overrides[sourceRow]) {
        nextOverrides[bodyStartRow + offset] = true;
      }
    }

    return Object.keys(nextOverrides).length > 0 ? nextOverrides : undefined;
  },

  getTableColumnNames(this: WorkbookKernelContext, sheet: Worksheet, bounds: RectBounds, hasHeaders: boolean): string[] {
    const width = bounds.bottomRight.col - bounds.topLeft.col + 1;
    const requestedNames = hasHeaders
      ? Array.from({ length: width }, (_, index) => {
          const col = bounds.topLeft.col + index;
          return sheet.cells[cellKey(bounds.topLeft.row, col)]?.input;
        })
      : [];
    return createSpreadsheetTableColumnNames(width, requestedNames);
  },

  findHeaderTableForCoord(this: WorkbookKernelContext, tables: Record<string, SpreadsheetTable>, sheetId: string, coord: CellCoord): SpreadsheetTable | undefined {
    return Object.values(tables).find((table) => {
      if (!table.hasHeaders || table.sheetId !== sheetId) return false;
      const bounds = getSpreadsheetTableBounds(table);
      return (
        coord.row === bounds.topLeft.row
        && coord.col >= bounds.topLeft.col
        && coord.col <= bounds.bottomRight.col
      );
    });
  },

  getSyncedTableHeaderColumns(this: WorkbookKernelContext, sheet: Worksheet, table: SpreadsheetTable): { columns: SpreadsheetTableColumn[]; renames: TableColumnRename[] } {
    const bounds = getSpreadsheetTableBounds(table);
    const nextNames = this.getTableColumnNames(sheet, bounds, true);
    const renames: TableColumnRename[] = [];
    const columns = nextNames.map((name, index) => {
      const current = table.columns[index];
      if (current?.name !== undefined && current.name !== name) {
        renames.push({
          oldName: current.name,
          newName: name,
        });
      }

      return {
        id: current?.id ?? `column_${index + 1}`,
        name,
        index,
        ...(current?.calculatedFormula ? { calculatedFormula: current.calculatedFormula } : {}),
        ...withCalculatedFormulaOverrides(current?.calculatedFormulaOverrides),
        ...(current?.total ? { total: cloneTableColumnTotal(current.total) } : {}),
      };
    });

    return { columns, renames };
  },

  rewriteTableColumnReferences(this: WorkbookKernelContext, document: SpreadsheetDocumentState, table: SpreadsheetTable, renames: readonly TableColumnRename[]): void {
    if (renames.length === 0) return;

    const tableBounds = getSpreadsheetTableBounds(table);
    for (const column of table.columns) {
      if (!column.calculatedFormula) continue;

      let nextFormula = column.calculatedFormula;
      for (const rename of renames) {
        nextFormula = renameTableColumnRefsInFormula(nextFormula, {
          tableName: table.name,
          oldColumnName: rename.oldName,
          newColumnName: rename.newName,
          includeImplicit: true,
        });
      }
      column.calculatedFormula = nextFormula;
    }

    for (const worksheet of Object.values(document.sheets)) {
      this.rewriteDataValidationFormulaConditions(worksheet, (formula, rule) => {
        const includeImplicit = (
          worksheet.id === table.sheetId
          && rule.ranges.some((range) => (
            doBoundsIntersect(tableBounds, normalizeBounds(range))
          ))
        );
        let nextFormula = formula;
        for (const rename of renames) {
          nextFormula = renameTableColumnRefsInFormula(nextFormula, {
            tableName: table.name,
            oldColumnName: rename.oldName,
            newColumnName: rename.newName,
            includeImplicit,
          });
        }
        return nextFormula;
      });

      for (const [key, cell] of Object.entries(worksheet.cells)) {
        if (!isFormulaInput(cell.input)) continue;

        const coord = parseCellCoordKey(key);
        const includeImplicit = (
          worksheet.id === table.sheetId
          && coord !== null
          && boundsContainCoord(tableBounds, coord)
        );
        let nextInput = cell.input;
        for (const rename of renames) {
          nextInput = renameTableColumnRefsInFormula(nextInput, {
            tableName: table.name,
            oldColumnName: rename.oldName,
            newColumnName: rename.newName,
            includeImplicit,
          });
        }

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
    }
  },

  rewriteDeletedTableColumnReferences(this: WorkbookKernelContext, document: SpreadsheetDocumentState, invalidations: readonly DeletedTableColumnInvalidation[]): void {
    if (invalidations.length === 0) return;

    for (const namedRange of Object.values(document.namedRanges)) {
      if (!namedRange.refersTo) continue;
      let nextFormula = namedRange.refersTo;
      for (const invalidation of invalidations) {
        nextFormula = invalidateTableColumnRefsInFormula(nextFormula, {
          tableName: invalidation.tableName,
          columnNames: invalidation.columnNames,
          invalidateEntireTable: invalidation.tableDeleted,
        });
      }
      namedRange.refersTo = nextFormula;
    }

    for (const table of Object.values(document.tables)) {
      for (const column of table.columns) {
        if (column.calculatedFormula) {
          let nextFormula = column.calculatedFormula;
          for (const invalidation of invalidations) {
            nextFormula = invalidateTableColumnRefsInFormula(nextFormula, {
              tableName: invalidation.tableName,
              columnNames: invalidation.columnNames,
              includeImplicit: table.id === invalidation.tableId,
              invalidateEntireTable: invalidation.tableDeleted,
            });
          }
          column.calculatedFormula = nextFormula;
        }

        if (column.total?.customFormula) {
          let nextFormula = column.total.customFormula;
          for (const invalidation of invalidations) {
            nextFormula = invalidateTableColumnRefsInFormula(nextFormula, {
              tableName: invalidation.tableName,
              columnNames: invalidation.columnNames,
              includeImplicit: table.id === invalidation.tableId,
              invalidateEntireTable: invalidation.tableDeleted,
            });
          }
          column.total = {
            ...column.total,
            customFormula: nextFormula,
          };
        }
      }
    }

    for (const worksheet of Object.values(document.sheets)) {
      if (worksheet.conditionalFormats) {
        worksheet.conditionalFormats = worksheet.conditionalFormats.map((rule) => ({
          ...rule,
          condition: rewriteConditionalFormatConditionFormulas(
            rule.condition,
            (formula) => {
              let nextFormula = formula;
              for (const invalidation of invalidations) {
                const table = document.tables[invalidation.tableId];
                const includeImplicit = (
                  !!table
                  && worksheet.id === table.sheetId
                  && rule.ranges.some((range) => (
                    doBoundsIntersect(
                      getSpreadsheetTableBounds(table),
                      normalizeBounds(range),
                    )
                  ))
                );
                nextFormula = invalidateTableColumnRefsInFormula(nextFormula, {
                  tableName: invalidation.tableName,
                  columnNames: invalidation.columnNames,
                  includeImplicit,
                  invalidateEntireTable: invalidation.tableDeleted,
                });
              }
              return nextFormula;
            },
          ),
        }));
      }

      this.rewriteDataValidationFormulaConditions(worksheet, (formula, rule) => {
        let nextFormula = formula;
        for (const invalidation of invalidations) {
          const table = document.tables[invalidation.tableId];
          const includeImplicit = (
            !!table
            && worksheet.id === table.sheetId
            && rule.ranges.some((range) => (
              doBoundsIntersect(getSpreadsheetTableBounds(table), normalizeBounds(range))
            ))
          );
          nextFormula = invalidateTableColumnRefsInFormula(nextFormula, {
            tableName: invalidation.tableName,
            columnNames: invalidation.columnNames,
            includeImplicit,
            invalidateEntireTable: invalidation.tableDeleted,
          });
        }
        return nextFormula;
      });

      for (const [key, cell] of Object.entries(worksheet.cells)) {
        if (!isFormulaInput(cell.input)) continue;

        const coord = parseCellCoordKey(key);
        let nextInput = cell.input;
        for (const invalidation of invalidations) {
          const table = document.tables[invalidation.tableId];
          const includeImplicit = (
            !!table
            && worksheet.id === table.sheetId
            && coord !== null
            && boundsContainCoord(getSpreadsheetTableBounds(table), coord)
          );
          nextInput = invalidateTableColumnRefsInFormula(nextInput, {
            tableName: invalidation.tableName,
            columnNames: invalidation.columnNames,
            includeImplicit,
            invalidateEntireTable: invalidation.tableDeleted,
          });
        }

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
    }
  },

  rewriteDataValidationFormulaConditions(this: WorkbookKernelContext, worksheet: Worksheet, rewriteFormula: (formula: string, rule: DataValidationRule) => string): void {
    for (const rule of worksheet.dataValidationRules ?? []) {
      if (rule.condition.kind === "customFormula") {
        const formula = rewriteFormula(rule.condition.formula, rule);
        if (formula !== rule.condition.formula) {
          rule.condition = { ...rule.condition, formula };
        }
        continue;
      }
      if (rule.condition.kind !== "number") continue;

      const rewriteOperand = (operand: DataValidationOperand): DataValidationOperand => {
        if (operand.kind === "literal") return operand;
        const formula = rewriteFormula(operand.formula, rule);
        return formula === operand.formula ? operand : { kind: "formula", formula };
      };
      const operand = rewriteOperand(rule.condition.operand);
      const operand2 = rule.condition.operand2
        ? rewriteOperand(rule.condition.operand2)
        : undefined;
      if (operand === rule.condition.operand && operand2 === rule.condition.operand2) continue;
      rule.condition = {
        ...rule.condition,
        operand,
        ...(operand2 ? { operand2 } : {}),
      };
    }
  },

  syncTableCellWriteMutations(this: WorkbookKernelContext, document: SpreadsheetDocumentState, headerSyncTargets: readonly { sheetId: string; coord: CellCoord }[], autoExpansionTargets: readonly TableAutoExpansionCellEdit[], syncFormulaPlan = true): void {
    const autoExpandedTableIds = this.syncTableAutoExpansionForCellEdits(
      document,
      autoExpansionTargets,
      syncFormulaPlan,
    );
    const calculatedColumnEdits: TableCalculatedColumnCellEdit[] = [];
    const seen = new Set<string>();
    for (const target of headerSyncTargets) {
      const key = `${target.sheetId}!${cellKey(target.coord.row, target.coord.col)}`;
      if (seen.has(key)) continue;
      seen.add(key);
      this.syncTableHeaderForCellEdit(
        document,
        target.sheetId,
        target.coord,
        syncFormulaPlan,
      );
      calculatedColumnEdits.push({
        sheetId: target.sheetId,
        coord: target.coord,
        kind: isFormulaInput(
          document.sheets[target.sheetId]?.cells[cellKey(target.coord.row, target.coord.col)]?.input ?? "",
        )
          ? "formula"
          : "nonFormula",
      });
    }
    this.syncTableCalculatedColumnsForCellEdits(
      document,
      calculatedColumnEdits,
      syncFormulaPlan,
    );
    this.applyTableAutoExpansionFollowers(
      document,
      autoExpandedTableIds,
      syncFormulaPlan,
    );
    if (syncFormulaPlan && autoExpandedTableIds.size > 0) {
      this.rebuildFormulaPlan(document);
    }
  },

  syncTableAutoExpansionForCellEdits(this: WorkbookKernelContext, document: SpreadsheetDocumentState, edits: readonly TableAutoExpansionCellEdit[], syncFormulaPlan = true): Set<string> {
    const expandedTableIds = new Set<string>();
    if (edits.length === 0) return expandedTableIds;

    const originalBounds = new Map(
      Object.values(document.tables).map((table) => [
        table.id,
        getSpreadsheetTableBounds(table),
      ]),
    );
    const sortedEdits = [...edits]
      .sort((a, b) =>
        a.sheetId.localeCompare(b.sheetId)
        || a.coord.row - b.coord.row
        || a.coord.col - b.coord.col
      );
    const seen = new Set<string>();
    const plans = new Map<string, TableAutoExpansionPlan>();
    for (const edit of sortedEdits) {
      const key = `${edit.sheetId}!${cellKey(edit.coord.row, edit.coord.col)}`;
      if (seen.has(key)) continue;
      seen.add(key);

      const sheet = document.sheets[edit.sheetId];
      const cell = sheet?.cells[cellKey(edit.coord.row, edit.coord.col)];
      if (!sheet || !cell || cell.input === "") continue;

      const candidate = this.findTableAutoExpansionCandidate(
        document.tables,
        originalBounds,
        edit.sheetId,
        edit.coord,
      );
      if (!candidate) continue;

      const plan = plans.get(candidate.table.id) ?? {
        table: candidate.table,
        originalBounds: originalBounds.get(candidate.table.id)
          ?? getSpreadsheetTableBounds(candidate.table),
        rowIndexes: new Set<number>(),
        columnIndexes: new Set<number>(),
      };
      if (candidate.direction === "row") {
        plan.rowIndexes.add(candidate.index);
      } else {
        plan.columnIndexes.add(candidate.index);
      }
      plans.set(candidate.table.id, plan);
    }

    for (const plan of plans.values()) {
      const bounds = this.getTableAutoExpansionBounds(plan);
      if (!bounds) continue;

      if (this.applyTableAutoExpansionBounds(
        document,
        plan.table,
        bounds,
        syncFormulaPlan,
      )) {
        expandedTableIds.add(plan.table.id);
      }
    }

    return expandedTableIds;
  },

  findTableAutoExpansionCandidate(this: WorkbookKernelContext, tables: Record<string, SpreadsheetTable>, originalBounds: ReadonlyMap<string, RectBounds>, sheetId: string, coord: CellCoord): TableAutoExpansionCandidate | null {
    for (const table of Object.values(tables)) {
      if (table.sheetId !== sheetId) continue;

      const initialBounds = originalBounds.get(table.id)
        ?? getSpreadsheetTableBounds(table);
      const totalRow = getSpreadsheetTableTotalRowIndex(table);
      const initialLastEditableTableRow = totalRow === null
        ? initialBounds.bottomRight.row
        : initialBounds.bottomRight.row - 1;

      if (
        totalRow === null
        && coord.row > initialBounds.bottomRight.row
        && coord.col >= initialBounds.topLeft.col
        && coord.col <= initialBounds.bottomRight.col
      ) {
        return {
          table,
          direction: "row",
          index: coord.row,
        };
      }

      if (
        coord.col > initialBounds.bottomRight.col
        && coord.row >= initialBounds.topLeft.row
        && coord.row <= initialLastEditableTableRow
      ) {
        return {
          table,
          direction: "column",
          index: coord.col,
        };
      }
    }

    return null;
  },

  getTableAutoExpansionBounds(this: WorkbookKernelContext, plan: TableAutoExpansionPlan): RectBounds | null {
    let bottomRow = plan.originalBounds.bottomRight.row;
    for (
      let row = plan.originalBounds.bottomRight.row + 1;
      plan.rowIndexes.has(row);
      row += 1
    ) {
      bottomRow = row;
    }

    let rightCol = plan.originalBounds.bottomRight.col;
    for (
      let col = plan.originalBounds.bottomRight.col + 1;
      plan.columnIndexes.has(col);
      col += 1
    ) {
      rightCol = col;
    }

    if (
      bottomRow === plan.originalBounds.bottomRight.row
      && rightCol === plan.originalBounds.bottomRight.col
    ) {
      return null;
    }

    return {
      topLeft: { ...plan.originalBounds.topLeft },
      bottomRight: {
        row: bottomRow,
        col: rightCol,
      },
    };
  },

  applyTableAutoExpansionBounds(this: WorkbookKernelContext, document: SpreadsheetDocumentState, table: SpreadsheetTable, bounds: RectBounds, syncFormulaPlan = true): boolean {
    const sheet = document.sheets[table.sheetId];
    if (!sheet) return false;

    const normalizedBounds = this.normalizeTableBounds(bounds.topLeft, bounds.bottomRight);
    const documentGrid = {
      rows: sheet.gridRows ?? document.config.rows,
      cols: sheet.gridCols ?? document.config.cols,
    };
    if (!normalizedBounds || !isTableBoundsWithinGrid(normalizedBounds, documentGrid)) {
      return false;
    }
    if (this.hasPivotGeneratedRegionIntersection(table.sheetId, normalizedBounds)) {
      return false;
    }

    const range = boundsToCellRange(normalizedBounds, table.range.sheet);
    const probe = {
      sheetId: table.sheetId,
      range,
    };
    if (
      Object.values(document.tables).some((candidate) =>
        candidate.id !== table.id
        && doSpreadsheetTableRangesOverlap(candidate, probe)
      )
    ) {
      return false;
    }

    const target = document.tables[table.id];
    if (!target) return false;

    const columns = this.getResizedTableColumns(sheet, table, normalizedBounds);
    const resizedProbe: SpreadsheetTable = {
      ...target,
      range,
      columns,
    };
    const filter = this.getResizedTableFilter(
      target.filter,
      getSpreadsheetTableFilterBounds(resizedProbe),
    );

    target.range = range;
    target.columns = columns.map((column) => ({
      ...column,
      ...(column.calculatedFormula ? { calculatedFormula: column.calculatedFormula } : {}),
      ...withCalculatedFormulaOverrides(column.calculatedFormulaOverrides),
      ...(column.total ? { total: cloneTableColumnTotal(column.total) } : {}),
    }));
    if (filter) {
      target.filter = {
        criteria: Object.fromEntries(
          Object.entries(filter.criteria).map(([col, criterion]) => [
            col,
            cloneFilterCriterion(criterion),
          ]),
        ) as Record<number, WorksheetFilterCriterion>,
        ...(filter.sort ? { sort: this.cloneFilterSort(filter.sort) } : {}),
      };
    } else {
      delete target.filter;
    }

    this.ensureTableHeaderCells(document, target, syncFormulaPlan);
    return true;
  },

  applyTableAutoExpansionFollowers(this: WorkbookKernelContext, document: SpreadsheetDocumentState, tableIds: ReadonlySet<string>, syncFormulaPlan = true): void {
    for (const tableId of tableIds) {
      const table = document.tables[tableId];
      if (!table) continue;

      this.applyTableCalculatedColumnCells(document, table, undefined, syncFormulaPlan);
      if (table.showTotals) {
        this.applyTableTotalRowCells(document, table, syncFormulaPlan);
      }
    }
  },

  syncTableHeaderForCellEdit(this: WorkbookKernelContext, document: SpreadsheetDocumentState, sheetId: string, coord: CellCoord, syncFormulaPlan = true): boolean {
    const table = this.findHeaderTableForCoord(document.tables, sheetId, coord);
    const sheet = document.sheets[sheetId];
    if (!table || !sheet) return false;

    const { columns, renames } = this.getSyncedTableHeaderColumns(sheet, table);
    if (renames.length === 0) return false;

    table.columns = columns;
    this.rewriteTableColumnReferences(document, table, renames);
    if (table.showTotals) {
      this.applyTableTotalRowCells(document, table, syncFormulaPlan);
    }
    if (syncFormulaPlan) {
      this.rebuildFormulaPlan(document);
    }
    return true;
  },

  findDataBodyTableForCoord(this: WorkbookKernelContext, tables: Record<string, SpreadsheetTable>, sheetId: string, coord: CellCoord): { table: SpreadsheetTable; columnIndex: number; bodyBounds: RectBounds } | null {
    for (const table of Object.values(tables)) {
      if (table.sheetId !== sheetId) continue;

      const bodyBounds = getSpreadsheetTableDataBodyBounds(table);
      if (!bodyBounds || !boundsContainCoord(bodyBounds, coord)) continue;

      const tableBounds = getSpreadsheetTableBounds(table);
      const columnIndex = coord.col - tableBounds.topLeft.col;
      if (columnIndex < 0 || columnIndex >= table.columns.length) continue;

      return { table, columnIndex, bodyBounds };
    }

    return null;
  },

  normalizeTableCalculatedFormulaForTopBodyRow(this: WorkbookKernelContext, input: string, sourceRow: number, bodyStartRow: number): string {
    return translateFormulaReferences(input, bodyStartRow - sourceRow, 0);
  },

  getTableCalculatedFormulaForRow(this: WorkbookKernelContext, column: SpreadsheetTableColumn, row: number, bodyStartRow: number): string | null {
    return column.calculatedFormula
      ? translateFormulaReferences(column.calculatedFormula, row - bodyStartRow, 0)
      : null;
  },

  applyTableCalculatedColumnCells(this: WorkbookKernelContext, document: SpreadsheetDocumentState, table: SpreadsheetTable, columnIndex?: number, syncFormulaPlan = true): void {
    const sheet = document.sheets[table.sheetId];
    if (!sheet) return;

    const startIndex = columnIndex ?? 0;
    const endIndex = columnIndex ?? table.columns.length - 1;
    for (let index = startIndex; index <= endIndex; index += 1) {
      const column = table.columns[index];
      if (!column?.calculatedFormula) continue;

      const columnBounds = getSpreadsheetTableColumnDataBodyBounds(table, index);
      if (!columnBounds) continue;

      const bodyStartRow = columnBounds.topLeft.row;
      for (let row = columnBounds.topLeft.row; row <= columnBounds.bottomRight.row; row += 1) {
        if (column.calculatedFormulaOverrides?.[row]) continue;

        const key = cellKey(row, columnBounds.topLeft.col);
        const format = cloneCellFormat(sheet.cells[key]?.format);
        const formula = this.getTableCalculatedFormulaForRow(column, row, bodyStartRow);
        if (!formula) continue;

        sheet.cells[key] = this.parseCellInput(formula, {
          format,
          formulaMode: "canonical",
        });
        if (syncFormulaPlan) {
          this.syncFormulaPlanCell(document, table.sheetId, key);
        }
      }
    }
  },

  refreshTableCalculatedColumnFormulasFromBody(this: WorkbookKernelContext, document: SpreadsheetDocumentState, table: SpreadsheetTable): void {
    const sheet = document.sheets[table.sheetId];
    if (!sheet) return;

    for (let index = 0; index < table.columns.length; index += 1) {
      const column = table.columns[index];
      if (!column?.calculatedFormula) continue;

      const columnBounds = getSpreadsheetTableColumnDataBodyBounds(table, index);
      if (!columnBounds) continue;

      let nextFormula: string | null = null;
      for (let row = columnBounds.topLeft.row; row <= columnBounds.bottomRight.row; row += 1) {
        if (column.calculatedFormulaOverrides?.[row]) continue;

        const cell = sheet.cells[cellKey(row, columnBounds.topLeft.col)];
        if (!cell || !isFormulaInput(cell.input)) continue;

        nextFormula = this.normalizeTableCalculatedFormulaForTopBodyRow(
          cell.input,
          row,
          columnBounds.topLeft.row,
        );
        break;
      }

      if (nextFormula) {
        column.calculatedFormula = nextFormula;
      }
    }
  },

  getTableCalculatedColumnGroupKey(this: WorkbookKernelContext, tableId: string, columnIndex: number): string {
    return `${tableId}:${columnIndex}`;
  },

  isTableCalculatedColumnFullyOverridden(this: WorkbookKernelContext, table: SpreadsheetTable, columnIndex: number, overrides: SpreadsheetTableColumn["calculatedFormulaOverrides"]): boolean {
    const columnBounds = getSpreadsheetTableColumnDataBodyBounds(table, columnIndex);
    if (!columnBounds) return true;

    for (let row = columnBounds.topLeft.row; row <= columnBounds.bottomRight.row; row += 1) {
      if (!overrides?.[row]) return false;
    }

    return true;
  },

  syncTableCalculatedColumnsForCellEdits(this: WorkbookKernelContext, document: SpreadsheetDocumentState, edits: readonly TableCalculatedColumnCellEdit[], syncFormulaPlan = true): boolean {
    if (edits.length === 0) return false;

    const groups = new Map<string, {
      table: SpreadsheetTable;
      columnIndex: number;
      col: number;
      bodyBounds: RectBounds;
      formulaRows: number[];
      overrideRows: number[];
    }>();
    for (const edit of edits) {
      const target = this.findDataBodyTableForCoord(document.tables, edit.sheetId, edit.coord);
      if (!target) continue;

      const groupKey = this.getTableCalculatedColumnGroupKey(target.table.id, target.columnIndex);
      const group = groups.get(groupKey) ?? {
        table: target.table,
        columnIndex: target.columnIndex,
        col: edit.coord.col,
        bodyBounds: target.bodyBounds,
        formulaRows: [],
        overrideRows: [],
      };
      if (edit.kind === "formula") {
        group.formulaRows.push(edit.coord.row);
      } else {
        group.overrideRows.push(edit.coord.row);
      }
      groups.set(groupKey, group);
    }

    let changed = false;
    for (const group of groups.values()) {
      const sheet = document.sheets[group.table.sheetId];
      const column = group.table.columns[group.columnIndex];
      if (!sheet || !column) continue;

      let calculatedFormula = column.calculatedFormula;
      let overrides = cloneCalculatedFormulaOverrides(column.calculatedFormulaOverrides) ?? {};
      if (group.formulaRows.length > 0) {
        const sourceRow = group.formulaRows[group.formulaRows.length - 1]!;
        const sourceCell = sheet.cells[cellKey(sourceRow, group.col)];
        if (!sourceCell || !isFormulaInput(sourceCell.input)) continue;

        const nextFormula = this.normalizeTableCalculatedFormulaForTopBodyRow(
          sourceCell.input,
          sourceRow,
          group.bodyBounds.topLeft.row,
        );
        if (nextFormula !== calculatedFormula) {
          overrides = {};
        }
        calculatedFormula = nextFormula;

        for (const row of group.formulaRows) {
          delete overrides[row];
        }
        for (const row of group.overrideRows) {
          overrides[row] = true;
        }

        const nextColumn: SpreadsheetTableColumn = {
          ...column,
          calculatedFormula,
          ...(column.total ? { total: cloneTableColumnTotal(column.total) } : {}),
        };
        delete nextColumn.calculatedFormulaOverrides;
        const nextOverrides = cloneCalculatedFormulaOverrides(overrides);
        if (nextOverrides) {
          nextColumn.calculatedFormulaOverrides = nextOverrides;
        }
        group.table.columns[group.columnIndex] = nextColumn;
        this.applyTableCalculatedColumnCells(
          document,
          group.table,
          group.columnIndex,
          syncFormulaPlan,
        );
        changed = true;
        continue;
      }

      if (!calculatedFormula) continue;

      for (const row of group.overrideRows) {
        overrides[row] = true;
      }

      const nextColumn: SpreadsheetTableColumn = {
        ...column,
        ...(column.total ? { total: cloneTableColumnTotal(column.total) } : {}),
      };
      if (this.isTableCalculatedColumnFullyOverridden(
        group.table,
        group.columnIndex,
        overrides,
      )) {
        delete nextColumn.calculatedFormula;
        delete nextColumn.calculatedFormulaOverrides;
      } else {
        nextColumn.calculatedFormula = calculatedFormula;
        const nextOverrides = cloneCalculatedFormulaOverrides(overrides);
        if (nextOverrides) {
          nextColumn.calculatedFormulaOverrides = nextOverrides;
        } else {
          delete nextColumn.calculatedFormulaOverrides;
        }
      }
      group.table.columns[group.columnIndex] = nextColumn;
      changed = true;
    }

    return changed;
  },

  getResizedTableColumns(this: WorkbookKernelContext, sheet: Worksheet, table: SpreadsheetTable, bounds: RectBounds) {
    const width = bounds.bottomRight.col - bounds.topLeft.col + 1;
    const requestedNames = Array.from({ length: width }, (_, index) => {
      const existingName = table.columns[index]?.name;
      if (existingName) return existingName;
      if (!table.hasHeaders) return undefined;

      const col = bounds.topLeft.col + index;
      return sheet.cells[cellKey(bounds.topLeft.row, col)]?.input;
    });

    return createSpreadsheetTableColumns(createSpreadsheetTableColumnNames(width, requestedNames))
      .map((column, index) => {
        const current = table.columns[index];
        const total = cloneTableColumnTotal(current?.total);
        return {
          ...column,
          ...(current?.calculatedFormula ? { calculatedFormula: current.calculatedFormula } : {}),
          ...withCalculatedFormulaOverrides(current?.calculatedFormulaOverrides),
          ...(total ? { total } : {}),
        };
      });
  },

  getResizedTableFilter(this: WorkbookKernelContext, filter: SpreadsheetTableFilter | undefined, bounds: RectBounds): SpreadsheetTableFilter | undefined {
    if (!filter) return undefined;

    const criteria = Object.fromEntries(
      Object.entries(filter.criteria).flatMap(([key, criterion]) => {
        const col = Number(key);
        if (
          !Number.isInteger(col)
          || col < bounds.topLeft.col
          || col > bounds.bottomRight.col
        ) {
          return [];
        }

        const normalized = this.normalizeFilterCriterion(criterion);
        return normalized ? [[col, normalized]] : [];
      }),
    ) as Record<number, WorksheetFilterCriterion>;
    const sort = this.normalizeFilterSort(filter.sort, bounds);

    if (Object.keys(criteria).length === 0 && !sort) {
      return undefined;
    }

    return {
      criteria,
      ...(sort ? { sort } : {}),
    };
  },

  resolveTableColumnIndex(this: WorkbookKernelContext, table: SpreadsheetTable, columnIdOrIndex: string | number): number {
    if (typeof columnIdOrIndex === "number") {
      return Number.isInteger(columnIdOrIndex)
        && columnIdOrIndex >= 0
        && columnIdOrIndex < table.columns.length
        ? columnIdOrIndex
        : -1;
    }

    const key = columnIdOrIndex.trim().toUpperCase();
    return table.columns.findIndex((column) =>
      column.id.toUpperCase() === key || column.name.toUpperCase() === key
    );
  },

  rowSegmentHasContent(this: WorkbookKernelContext, sheet: Worksheet, row: number, bounds: RectBounds): boolean {
    for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
      const cell = sheet.cells[cellKey(row, col)];
      if (cell && (cell.input.trim() !== "" || cell.value !== null)) {
        return true;
      }
    }
    return false;
  },

  tableBoundsOverlapOtherTable(this: WorkbookKernelContext, table: SpreadsheetTable, bounds: RectBounds): boolean {
    const probe = {
      sheetId: table.sheetId,
      range: boundsToCellRange(bounds),
    };
    return Object.values(this.state.tables).some((candidate) =>
      candidate.id !== table.id && doSpreadsheetTableRangesOverlap(candidate, probe)
    );
  },

  getTableTotalFormula(this: WorkbookKernelContext, table: SpreadsheetTable, columnIndex: number, totalFunction: SpreadsheetTableTotalFunction): string | null {
    const functionNum = TABLE_TOTAL_SUBTOTAL_FUNCTIONS[totalFunction];
    if (!functionNum) return null;

    const columnBodyBounds = getSpreadsheetTableColumnDataBodyBounds(table, columnIndex);
    if (!columnBodyBounds) return null;

    const columnName = table.columns[columnIndex]?.name ?? "";
    const reference = formatStructuredReferenceColumn(columnName)
      ?? formatA1Range(columnBodyBounds);
    return `=SUBTOTAL(${functionNum},${reference})`;
  },

  clearTableTotalRowCells(this: WorkbookKernelContext, document: SpreadsheetDocumentState, table: SpreadsheetTable): void {
    const sheet = document.sheets[table.sheetId];
    const totalRow = getSpreadsheetTableTotalRowIndex(table);
    if (!sheet || totalRow === null) return;

    const bounds = getSpreadsheetTableBounds(table);
    for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
      const key = cellKey(totalRow, col);
      delete sheet.cells[key];
      this.syncFormulaPlanCell(document, table.sheetId, key);
    }
  },

  ensureTableHeaderCells(this: WorkbookKernelContext, document: SpreadsheetDocumentState, table: SpreadsheetTable, syncFormulaPlan = true): void {
    if (!table.hasHeaders) return;

    const sheet = document.sheets[table.sheetId];
    if (!sheet) return;

    const bounds = getSpreadsheetTableBounds(table);
    for (let columnIndex = 0; columnIndex < table.columns.length; columnIndex += 1) {
      const col = bounds.topLeft.col + columnIndex;
      if (col > bounds.bottomRight.col) break;

      const column = table.columns[columnIndex];
      if (!column) continue;

      const key = cellKey(bounds.topLeft.row, col);
      if (sheet.cells[key]?.input === column.name) continue;

      const format = cloneCellFormat(sheet.cells[key]?.format);
      sheet.cells[key] = this.parseCellInput(column.name, { format });
      if (syncFormulaPlan) {
        this.syncFormulaPlanCell(document, table.sheetId, key);
      }
    }
  },

  applyTableTotalRowCells(this: WorkbookKernelContext, document: SpreadsheetDocumentState, table: SpreadsheetTable, syncFormulaPlan = true): void {
    const sheet = document.sheets[table.sheetId];
    const totalRow = getSpreadsheetTableTotalRowIndex(table);
    if (!sheet || totalRow === null) return;

    const bounds = getSpreadsheetTableBounds(table);
    for (let columnIndex = 0; columnIndex < table.columns.length; columnIndex += 1) {
      const col = bounds.topLeft.col + columnIndex;
      if (col > bounds.bottomRight.col) break;

      const key = cellKey(totalRow, col);
      const total = table.columns[columnIndex]?.total;
      const formula = total ? this.getTableTotalFormula(table, columnIndex, total.function) : null;
      if (formula) {
        sheet.cells[key] = this.parseCellInput(formula, { formulaMode: "canonical" });
      } else if (columnIndex === 0) {
        sheet.cells[key] = this.parseCellInput(TABLE_TOTAL_LABEL);
      } else {
        delete sheet.cells[key];
      }
      if (syncFormulaPlan) {
        this.syncFormulaPlanCell(document, table.sheetId, key);
      }
    }
  },

  isTableNameAvailable(this: WorkbookKernelContext, name: string, excludeTableId?: string): boolean {
    if (!isValidSpreadsheetTableName(name)) return false;

    const key = normalizeSpreadsheetTableNameKey(name);
    if (Object.values(this.state.namedRanges).some(
      (namedRange) => normalizeNamedRangeKey(namedRange.name) === key,
    )) return false;

    return !Object.values(this.state.tables).some((table) =>
      table.id !== excludeTableId
      && normalizeSpreadsheetTableNameKey(table.name) === key
    );
  },

  resolveTable(this: WorkbookKernelContext, tableIdOrName: string): SpreadsheetTable | undefined {
    return this.state.tables[tableIdOrName]
      ?? findSpreadsheetTableByName(this.state.tables, tableIdOrName);
  },

  resolveTableTarget(this: WorkbookKernelContext, target: Extract<WorksheetFilterTarget, { kind: "table" }>): SpreadsheetTable | undefined {
    const table = this.state.tables[target.tableId];
    return table?.sheetId === target.sheetId ? table : undefined;
  },

  hasActiveTableFilters(this: WorkbookKernelContext, sheetId: string): boolean {
    return Object.values(this.state.tables).some((table) =>
      table.sheetId === sheetId
      && !!table.filter
      && this.isTableAutoFilterAvailable(table)
    );
  },

  isTableAutoFilterAvailable(this: WorkbookKernelContext, table: SpreadsheetTable): boolean {
    return normalizeSpreadsheetTableStyleOptions(undefined, table.style).showHeaderRow;
  },

  getTableAutoFilterTables(this: WorkbookKernelContext, tables: Record<string, SpreadsheetTable>): Record<string, SpreadsheetTable> {
    return Object.fromEntries(
      Object.entries(tables).filter(([, table]) => this.isTableAutoFilterAvailable(table)),
    );
  },

  cloneTable(this: WorkbookKernelContext, table: SpreadsheetTable): SpreadsheetTable {
    return cloneSpreadsheetTables({ [table.id]: table })[table.id];
  },

  getTableWorksheetFilter(this: WorkbookKernelContext, table: SpreadsheetTable): WorksheetFilter {
    const bounds = getSpreadsheetTableFilterBounds(table);
    return {
      range: {
        start: { ...bounds.topLeft },
        end: { ...bounds.bottomRight },
        sheet: table.range.sheet,
      },
      criteria: Object.fromEntries(
        Object.entries(table.filter?.criteria ?? {}).map(([col, criterion]) => [
          col,
          cloneFilterCriterion(criterion),
        ]),
      ) as Record<number, WorksheetFilterCriterion>,
      sort: this.cloneFilterSortOptional(table.filter?.sort),
    };
  },

  setTableFilterFromWorksheetFilter(this: WorkbookKernelContext, table: SpreadsheetTable, filter: WorksheetFilter): void {
    const nextFilter = this.toTableFilter(filter);
    if (!nextFilter) {
      delete table.filter;
      return;
    }

    table.filter = nextFilter;
  },

  toTableFilter(this: WorkbookKernelContext, filter: WorksheetFilter): SpreadsheetTableFilter | undefined {
    const criteria = Object.fromEntries(
      Object.entries(filter.criteria).map(([col, criterion]) => [
        col,
        cloneFilterCriterion(criterion),
      ]),
    ) as Record<number, WorksheetFilterCriterion>;
    const sort = this.cloneFilterSortOptional(filter.sort);
    if (Object.keys(criteria).length === 0 && !sort) {
      return undefined;
    }

    return {
      criteria,
      ...(sort ? { sort } : {}),
    };
  },

  cloneFilterSortOptional(this: WorkbookKernelContext, sort: WorksheetFilterSort | undefined): WorksheetFilterSort | undefined {
    return sort ? this.cloneFilterSort(sort) : undefined;
  },

  updateTableFilterSort(this: WorkbookKernelContext, target: Extract<WorksheetFilterTarget, { kind: "table" }>, sort: WorksheetFilterSort): void {
    this.updateDocument((document) => {
      const targetTable = document.tables[target.tableId];
      if (!targetTable || targetTable.sheetId !== target.sheetId) return;

      targetTable.filter = {
        criteria: Object.fromEntries(
          Object.entries(targetTable.filter?.criteria ?? {}).map(([col, criterion]) => [
            col,
            cloneFilterCriterion(criterion),
          ]),
        ) as Record<number, WorksheetFilterCriterion>,
        sort: this.cloneFilterSort(sort),
      };
    }, { recalc: false, reapplyFilters: false });
  },
};
export type TablesMethods = typeof tablesMethods;

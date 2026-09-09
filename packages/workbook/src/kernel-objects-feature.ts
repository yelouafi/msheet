import type { ChartSeriesSpec } from "@msheet/core/types";
import { type CellValue, type ChartDataOptions, type ChartDataSource, type ChartRangeReference, type ChartSheetObjectSpec, type CreateChartSheetObjectOptions, type CreatePivotChartSheetObjectOptions, type CreatePivotSlicerSheetObjectOptions, type DateOrderPreference, type PivotDefinition, type PivotFilter, type PivotSlicerItemFilter, type PivotSlicerMutationResult, type PivotSlicerMutationTask, type PivotSlicerSheetObjectSpec, type PivotSourceFieldKind, type PivotTimelineLevel, type ResolveRangeChartDataOptions, type ResolvedChartData, type ResolvedChartSeries, type SheetObject, type SheetObjectAnchor, type SheetObjectAnchorInput, type SpreadsheetDocumentState, type SpreadsheetPivotTable, cloneChartDataSource, clonePivotCellValue, cloneSheetObject, createPivotCellValueKey, isCurrentPivotSlicerMutationTarget, isPivotSlicerConnectionCompatible, isPivotTimelineFieldKind, isPivotTimelineLevel, isWorksheetOutlineIndexHidden, normalizeChartSpec, normalizeSheetObjectAnchor, resolveChartCellLabel, resolveChartCellsIncludedIndexes, resolveChartRangeIncludedIndexes, resolveChartRangeLabels, resolveChartRangeValues, resolveNamedRange, resolveNamedRangeChartData, resolvePivotChartData, resolvePivotTableResultChartData, resolveRangeChartData, resolveTableChartData, stringArraysEqual } from "./workbook-kernel-shared";
import {
  resolveBubbleChart,
  type ResolvedBubbleChart,
} from "./bubble-chart-data-resolver";
import type { WorkbookKernelContext } from "./workbook-kernel-context";
import { areChartSheetObjectReferencesValid } from "./workbook-document-validation";

function isSheetObjectAnchorWithinGrid(
  context: WorkbookKernelContext,
  sheetId: string,
  anchor: SheetObjectAnchor,
): boolean {
  const grid = context.getSheetGridSize(sheetId);
  return Number.isSafeInteger(anchor.cell.row)
    && Number.isSafeInteger(anchor.cell.col)
    && anchor.cell.row >= 0
    && anchor.cell.col >= 0
    && anchor.cell.row < grid.rows
    && anchor.cell.col < grid.cols;
}

function isSheetObjectAnchorValidForPublication(
  context: WorkbookKernelContext,
  sheetId: string,
  anchor: SheetObjectAnchor,
): boolean {
  return isSheetObjectAnchorWithinGrid(context, sheetId, anchor)
    && Number.isSafeInteger(anchor.offsetX)
    && Number.isSafeInteger(anchor.offsetY)
    && Number.isSafeInteger(anchor.width)
    && Number.isSafeInteger(anchor.height)
    && anchor.width >= 24
    && anchor.height >= 24;
}

function getChartRangeLogicalLength(
  reference: ChartRangeReference | undefined,
): number | null {
  if (!reference) return null;
  const rowCount = Math.abs(reference.range.end.row - reference.range.start.row) + 1;
  const colCount = Math.abs(reference.range.end.col - reference.range.start.col) + 1;
  return rowCount > 1 && colCount > 1 ? null : Math.max(rowCount, colCount);
}

function resolveExplicitSourceLessChartBase(
  context: WorkbookKernelContext,
  chart: ChartSheetObjectSpec,
  dataOptions: ChartDataOptions | undefined,
): ResolvedChartData | null {
  const configuredSeries = chart.type === "pie"
    ? chart.series?.slice(0, 1)
    : chart.series;
  const valueReferences = configuredSeries?.flatMap((series) => (
    series.valuesSource && getChartRangeLogicalLength(series.valuesSource) !== null
      ? [series.valuesSource]
      : []
  )) ?? [];
  const provenanceReference = valueReferences[0];
  if (!provenanceReference) return null;

  const valueCount = valueReferences.reduce((count, reference) => (
    Math.max(count, getChartRangeLogicalLength(reference) ?? 0)
  ), 0);
  const categoryCount = Math.max(
    valueCount,
    getChartRangeLogicalLength(chart.categorySource) ?? 0,
  );
  const categoryOptions = chart.categorySource
    ? context.createChartDataResolverOptions(chart.categorySource.sheetId, {
        ...dataOptions,
        includeFilteredRows: true,
        includeHiddenColumns: true,
        includeHiddenRows: true,
      })
    : null;
  const resolvedCategoryLabels = chart.categorySource && categoryOptions
    ? resolveChartRangeLabels(chart.categorySource, categoryOptions) ?? []
    : [];
  const categoryLabels = Array.from({ length: categoryCount }, (_, index) => (
    resolvedCategoryLabels[index] ?? {
      fallback: `${index + 1}`,
      kind: "fallback" as const,
      text: `${index + 1}`,
    }
  ));
  const { start, end } = provenanceReference.range;
  const orientation = start.col === end.col ? "columns" : "rows";
  return {
    categories: categoryLabels.map((label) => label.text),
    categoryLabels,
    source: {
      kind: "range",
      orientation,
      range: { start: { ...start }, end: { ...end } },
      sheetId: provenanceReference.sheetId,
    },
    series: [],
  };
}

function mergeChartVisibilityMask(
  masksByLength: Map<number, number[]>,
  length: number,
  includedIndexes: readonly number[],
): void {
  if (length < 1) return;
  const current = masksByLength.get(length);
  if (!current) {
    masksByLength.set(length, [...includedIndexes]);
    return;
  }
  const includedIndexSet = new Set(includedIndexes);
  masksByLength.set(
    length,
    current.filter((index) => includedIndexSet.has(index)),
  );
}

interface ChartVisibilityState {
  fixedAxesIncluded: boolean;
  masksByLength: Map<number, number[]>;
}

function createChartCellsPositionResolverOptions(
  cells: readonly { col: number; row: number }[],
  options: ResolveRangeChartDataOptions,
): ResolveRangeChartDataOptions {
  const first = cells[0];
  const rowsVary = !!first && cells.some((cell) => cell.row !== first.row);
  const columnsVary = !!first && cells.some((cell) => cell.col !== first.col);
  return {
    getCellData: options.getCellData,
    ...(columnsVary && options.includeColumn
      ? { includeColumn: options.includeColumn }
      : {}),
    ...(rowsVary && options.includeRow
      ? { includeRow: options.includeRow }
      : {}),
  };
}

function createChartRangePositionResolverOptions(
  reference: ChartRangeReference,
  options: ResolveRangeChartDataOptions,
): ResolveRangeChartDataOptions {
  const rowsVary = reference.range.start.row !== reference.range.end.row;
  const columnsVary = reference.range.start.col !== reference.range.end.col;
  return {
    getCellData: options.getCellData,
    ...(columnsVary && options.includeColumn
      ? { includeColumn: options.includeColumn }
      : {}),
    ...(rowsVary && options.includeRow
      ? { includeRow: options.includeRow }
      : {}),
  };
}

function areChartCellsFixedAxesIncluded(
  cells: readonly { col: number; row: number }[],
  options: ResolveRangeChartDataOptions,
): boolean {
  const first = cells[0];
  if (!first) return true;
  const rowsVary = cells.some((cell) => cell.row !== first.row);
  const columnsVary = cells.some((cell) => cell.col !== first.col);
  return (rowsVary || (options.includeRow?.(first.row) ?? true))
    && (columnsVary || (options.includeColumn?.(first.col) ?? true));
}

function areChartRangeFixedAxesIncluded(
  reference: ChartRangeReference,
  options: ResolveRangeChartDataOptions,
): boolean {
  const rowsVary = reference.range.start.row !== reference.range.end.row;
  const columnsVary = reference.range.start.col !== reference.range.end.col;
  return (
    rowsVary
    || (options.includeRow?.(reference.range.start.row) ?? true)
  ) && (
    columnsVary
    || (options.includeColumn?.(reference.range.start.col) ?? true)
  );
}

function filterResolvedChartSeriesByIndexes(
  series: ResolvedChartSeries,
  includedIndexes: readonly number[],
): ResolvedChartSeries {
  return {
    ...series,
    pointIndexes: [...includedIndexes],
    valueCells: includedIndexes.flatMap((index) => (
      series.valueCells?.[index] ? [{ ...series.valueCells[index]! }] : []
    )),
    values: includedIndexes.flatMap((index) => (
      index < series.values.length ? [series.values[index]!] : []
    )),
  };
}

function resolveBubbleChartForKernel(
  context: WorkbookKernelContext,
  chart: ChartSheetObjectSpec,
  dataOptions: ChartDataOptions | undefined,
  worksheetId: string,
): ResolvedBubbleChart | null {
  return resolveBubbleChart(chart, dataOptions, {
    createRangeOptions: (sheetId, options) => (
      context.createChartDataResolverOptions(sheetId, options)
    ),
    resolveSourceData: (source, options) => {
      switch (source.kind) {
        case "range":
          return context.resolveRangeChartData(source, options);
        case "table":
          return context.resolveTableChartData(source, options);
        case "namedRange":
          return context.resolveNamedRangeChartData(source, options, worksheetId);
        case "pivotTableResult":
          return context.resolvePivotTableResultChartData(source, options);
      }
    },
    resolveSourceSheetId: (source) => {
      switch (source.kind) {
        case "range":
          return source.sheetId;
        case "table":
          return context.state.tables[source.tableId]?.sheetId;
        case "namedRange":
          return resolveNamedRange(
            context.state.namedRanges,
            source.name,
            worksheetId,
            source.scope,
          )?.sheetId;
        case "pivotTableResult":
          return context.pivotOrchestrator.getResultState(
            source.pivotTableId,
          )?.region?.sheetId;
      }
    },
  });
}

export const objectsMethods = {
  getSheetObject(this: WorkbookKernelContext, objectId: string): SheetObject | undefined {
    const object = this.state.sheetObjects[objectId];
    return object ? cloneSheetObject(object) : undefined;
  },

  getSheetObjects(this: WorkbookKernelContext, sheetId?: string): SheetObject[] {
    return Object.values(this.state.sheetObjects)
      .filter((object) => sheetId === undefined || object.sheetId === sheetId)
      .sort((a, b) => a.zIndex - b.zIndex || a.id.localeCompare(b.id))
      .map((object) => cloneSheetObject(object));
  },

  createPivotSlicerSheetObject(this: WorkbookKernelContext, sheetId: string, options: CreatePivotSlicerSheetObjectOptions): SheetObject | null {
    if (!this.state.sheets[sheetId]) return null;

    const pivotTable = this.state.pivotTables[options.pivotTableId];
    if (!pivotTable) return null;
    const sourceMembers = this.getPivotSlicerFieldMembers(
      pivotTable.id,
      options.fieldId,
    );
    if (!sourceMembers) return null;
    if (
      options.presentation === "timeline"
      && !isPivotTimelineFieldKind(sourceMembers.fieldKind)
    ) {
      return null;
    }

    const anchor = normalizeSheetObjectAnchor(options.anchor);
    if (!anchor || !isSheetObjectAnchorValidForPublication(this, sheetId, anchor)) return null;

    const zIndex = this.getNextSheetObjectZIndex(sheetId);
    const id = this.nextSheetObjectId();
    const object: SheetObject = {
      id,
      kind: "slicer",
      name: options.name?.trim() || sourceMembers.fieldName,
      sheetId,
      anchor,
      zIndex,
      slicer: {
        sourceId: pivotTable.sourceId,
        fieldId: options.fieldId,
        pivotTableIds: [pivotTable.id],
        ...(options.presentation === "timeline"
          ? {
              presentation: "timeline" as const,
              timelineLevel: isPivotTimelineLevel(options.timelineLevel)
                ? options.timelineLevel
                : "month",
            }
          : {}),
      },
    };

    this.updateDocument((document) => {
      if (!document.sheets[sheetId]) return;
      document.sheetObjects[id] = cloneSheetObject(object);
    }, { recalc: false, reapplyFilters: false });

    return cloneSheetObject(object);
  },

  createPivotTimelineSheetObject(this: WorkbookKernelContext, sheetId: string, options: Omit<CreatePivotSlicerSheetObjectOptions, "presentation">): SheetObject | null {
    return this.createPivotSlicerSheetObject(sheetId, {
      ...options,
      presentation: "timeline",
    });
  },

  setPivotTimelineLevel(this: WorkbookKernelContext, objectId: string, level: PivotTimelineLevel): SheetObject | null {
    if (!isPivotTimelineLevel(level)) return null;
    const object = this.state.sheetObjects[objectId];
    if (
      !object
      || object.kind !== "slicer"
      || object.slicer.presentation !== "timeline"
    ) {
      return null;
    }
    if (object.slicer.timelineLevel === level) return cloneSheetObject(object);

    let updated: SheetObject | null = null;
    this.updateDocument((document) => {
      const current = document.sheetObjects[objectId];
      if (
        !current
        || current.kind !== "slicer"
        || current.slicer.presentation !== "timeline"
      ) {
        return;
      }
      updated = {
        ...current,
        slicer: {
          ...current.slicer,
          pivotTableIds: [...current.slicer.pivotTableIds],
          timelineLevel: level,
          ...(current.slicer.selectedMemberKeys
            ? { selectedMemberKeys: [...current.slicer.selectedMemberKeys] }
            : {}),
        },
      };
      document.sheetObjects[objectId] = cloneSheetObject(updated);
    }, { recalc: false, reapplyFilters: false });
    return updated ? cloneSheetObject(updated) : null;
  },

  setPivotSlicerSelection(this: WorkbookKernelContext, objectId: string, selectedMemberKeys: readonly string[] | null): SheetObject | null {
    const object = this.state.sheetObjects[objectId];
    if (!object || object.kind !== "slicer") return null;
    const pivotTables = object.slicer.pivotTableIds.map(
      (pivotTableId) => this.state.pivotTables[pivotTableId],
    );
    if (
      pivotTables.length === 0
      || pivotTables.some((pivotTable) => (
        !pivotTable || pivotTable.sourceId !== object.slicer.sourceId
      ))
    ) {
      return null;
    }
    const primaryPivotTable = pivotTables[0]!;

    const sourceMembers = this.getPivotSlicerFieldMembers(
      primaryPivotTable.id,
      object.slicer.fieldId,
    );
    if (!sourceMembers) return null;

    const memberByKey = new Map(
      sourceMembers.members.map((member) => [member.key, member] as const),
    );
    const requestedKeys = selectedMemberKeys === null
      ? sourceMembers.members.map((member) => member.key)
      : [...new Set(selectedMemberKeys)];
    if (
      requestedKeys.length === 0
      || requestedKeys.some((key) => !memberByKey.has(key))
    ) {
      return null;
    }
    const requestedKeySet = new Set(requestedKeys);
    const canonicalKeys = sourceMembers.members
      .filter((member) => requestedKeySet.has(member.key))
      .map((member) => member.key);
    const normalizedKeys = canonicalKeys.length === sourceMembers.members.length
      ? undefined
      : canonicalKeys;
    if (
      stringArraysEqual(
        object.slicer.selectedMemberKeys,
        normalizedKeys,
      )
    ) {
      return cloneSheetObject(object);
    }

    const definitions = new Map(
      pivotTables.map((pivotTable) => [
        pivotTable!.id,
        this.withPivotSlicerFilter(
          pivotTable!.definition,
          object,
          normalizedKeys,
          sourceMembers.members,
        ),
      ] as const),
    );
    let updated: SheetObject | null = null;
    const refresh = this.pivotOrchestrator.updateDefinitionsAtomically(
      definitions,
      (document) => {
        const current = document.sheetObjects[objectId];
        if (!current || current.kind !== "slicer") return;
        const slicer: PivotSlicerSheetObjectSpec = {
          ...current.slicer,
          pivotTableIds: [...current.slicer.pivotTableIds],
          ...(normalizedKeys ? { selectedMemberKeys: [...normalizedKeys] } : {}),
        };
        if (!normalizedKeys) delete slicer.selectedMemberKeys;
        updated = {
          ...current,
          slicer,
        };
        document.sheetObjects[objectId] = cloneSheetObject(updated);
      },
    );
    if (!refresh.ok) return null;

    return updated ? cloneSheetObject(updated) : null;
  },

  setPivotSlicerSelectionAsync(this: WorkbookKernelContext, objectId: string, selectedMemberKeys: readonly string[] | null): PivotSlicerMutationTask {
    const object = this.state.sheetObjects[objectId];
    if (!object || object.kind !== "slicer") {
      return this.createCompletedPivotSlicerMutationTask({
        ok: false,
        code: "invalidSlicerMutation",
      });
    }
    const pivotTables = object.slicer.pivotTableIds.map(
      (pivotTableId) => this.state.pivotTables[pivotTableId],
    );
    if (
      pivotTables.length === 0
      || pivotTables.some((pivotTable) => (
        !pivotTable || pivotTable.sourceId !== object.slicer.sourceId
      ))
    ) {
      return this.createCompletedPivotSlicerMutationTask({
        ok: false,
        code: "invalidSlicerMutation",
      });
    }
    const primaryPivotTable = pivotTables[0]!;
    const sourceMembers = this.getPivotSlicerFieldMembers(
      primaryPivotTable.id,
      object.slicer.fieldId,
    );
    if (!sourceMembers) {
      return this.createCompletedPivotSlicerMutationTask({
        ok: false,
        code: "invalidSlicerMutation",
      });
    }
    const memberByKey = new Map(
      sourceMembers.members.map((member) => [member.key, member] as const),
    );
    const requestedKeys = selectedMemberKeys === null
      ? sourceMembers.members.map((member) => member.key)
      : [...new Set(selectedMemberKeys)];
    if (
      requestedKeys.length === 0
      || requestedKeys.some((key) => !memberByKey.has(key))
    ) {
      return this.createCompletedPivotSlicerMutationTask({
        ok: false,
        code: "invalidSlicerMutation",
      });
    }
    const requestedKeySet = new Set(requestedKeys);
    const canonicalKeys = sourceMembers.members
      .filter((member) => requestedKeySet.has(member.key))
      .map((member) => member.key);
    const normalizedKeys = canonicalKeys.length === sourceMembers.members.length
      ? undefined
      : canonicalKeys;
    if (stringArraysEqual(object.slicer.selectedMemberKeys, normalizedKeys)) {
      return this.createCompletedPivotSlicerMutationTask({
        ok: true,
        changed: false,
        object: cloneSheetObject(object),
      });
    }
    const mutationTarget = cloneSheetObject(object) as Extract<
      SheetObject,
      { kind: "slicer" }
    >;

    const definitions = new Map(
      pivotTables.map((pivotTable) => [
        pivotTable!.id,
        this.withPivotSlicerFilter(
          pivotTable!.definition,
          object,
          normalizedKeys,
          sourceMembers.members,
        ),
      ] as const),
    );
    let updated: SheetObject | null = null;
    const refresh = this.pivotOrchestrator.updateDefinitionsAtomicallyAsync(
      definitions,
      this.pivotComputationExecutor,
      (document) => {
        const current = document.sheetObjects[objectId];
        if (!current || current.kind !== "slicer") return;
        const slicer: PivotSlicerSheetObjectSpec = {
          ...current.slicer,
          pivotTableIds: [...current.slicer.pivotTableIds],
          ...(normalizedKeys ? { selectedMemberKeys: [...normalizedKeys] } : {}),
        };
        if (!normalizedKeys) delete slicer.selectedMemberKeys;
        updated = { ...current, slicer };
        document.sheetObjects[objectId] = cloneSheetObject(updated);
      },
      (document) => isCurrentPivotSlicerMutationTarget(
        document.sheetObjects[objectId],
        mutationTarget,
      ),
    );
    return {
      cancel: () => refresh.cancel(),
      result: refresh.result.then((result): PivotSlicerMutationResult => {
        if (!result.ok) {
          return {
            ok: false,
            code: "pivotRefreshFailed",
            error: result.error,
          };
        }
        return updated
          ? { ok: true, changed: true, object: cloneSheetObject(updated) }
          : { ok: false, code: "invalidSlicerMutation" };
      }),
    };
  },

  setPivotSlicerConnections(this: WorkbookKernelContext, objectId: string, pivotTableIds: readonly string[]): SheetObject | null {
    const object = this.state.sheetObjects[objectId];
    if (!object || object.kind !== "slicer") return null;
    const canonicalPivotTableIds = [...new Set(pivotTableIds)].sort((left, right) => (
      left.localeCompare(right)
    ));
    if (canonicalPivotTableIds.length === 0) return null;

    const nextPivotTables = canonicalPivotTableIds.map(
      (pivotTableId) => this.state.pivotTables[pivotTableId],
    );
    if (nextPivotTables.some((pivotTable) => (
      !pivotTable
      || pivotTable.sourceId !== object.slicer.sourceId
      || !isPivotSlicerConnectionCompatible(
        this.getPivotSlicerFieldMembers(
          pivotTable.id,
          object.slicer.fieldId,
        ),
        object.slicer.presentation,
      )
    ))) {
      return null;
    }
    if (stringArraysEqual(
      [...object.slicer.pivotTableIds].sort((left, right) => left.localeCompare(right)),
      canonicalPivotTableIds,
    )) {
      return cloneSheetObject(object);
    }

    const updateObject = (document: SpreadsheetDocumentState): void => {
      const current = document.sheetObjects[objectId];
      if (!current || current.kind !== "slicer") return;
      current.slicer = {
        ...current.slicer,
        pivotTableIds: canonicalPivotTableIds,
        ...(current.slicer.selectedMemberKeys
          ? { selectedMemberKeys: [...current.slicer.selectedMemberKeys] }
          : {}),
      };
    };
    if (!object.slicer.selectedMemberKeys) {
      this.updateDocument(updateObject, { recalc: false, reapplyFilters: false });
      return this.getSheetObject(objectId) ?? null;
    }

    const nextConnectionIds = new Set(canonicalPivotTableIds);
    const affectedPivotTableIds = new Set([
      ...object.slicer.pivotTableIds,
      ...canonicalPivotTableIds,
    ]);
    const definitions = new Map<string, PivotDefinition>();
    for (const pivotTableId of [...affectedPivotTableIds].sort()) {
      const pivotTable = this.state.pivotTables[pivotTableId];
      if (!pivotTable) continue;
      if (!nextConnectionIds.has(pivotTableId)) {
        definitions.set(pivotTableId, {
          ...pivotTable.definition,
          filters: pivotTable.definition.filters.filter((filter) => (
            filter.kind !== "slicerItems" || filter.slicerId !== object.id
          )),
        });
        continue;
      }
      const sourceMembers = this.getPivotSlicerFieldMembers(
        pivotTableId,
        object.slicer.fieldId,
      );
      if (!sourceMembers) return null;
      definitions.set(
        pivotTableId,
        this.withPivotSlicerFilter(
          pivotTable.definition,
          object,
          object.slicer.selectedMemberKeys,
          sourceMembers.members,
        ),
      );
    }
    const updated = this.pivotOrchestrator.updateDefinitionsAtomically(
      definitions,
      updateObject,
    );
    return updated.ok ? this.getSheetObject(objectId) ?? null : null;
  },

  setPivotSlicerConnectionsAsync(this: WorkbookKernelContext, objectId: string, pivotTableIds: readonly string[]): PivotSlicerMutationTask {
    const object = this.state.sheetObjects[objectId];
    if (!object || object.kind !== "slicer") {
      return this.createCompletedPivotSlicerMutationTask({
        ok: false,
        code: "invalidSlicerMutation",
      });
    }
    const canonicalPivotTableIds = [...new Set(pivotTableIds)].sort(
      (left, right) => left.localeCompare(right),
    );
    if (canonicalPivotTableIds.length === 0) {
      return this.createCompletedPivotSlicerMutationTask({
        ok: false,
        code: "invalidSlicerMutation",
      });
    }
    const nextPivotTables = canonicalPivotTableIds.map(
      (pivotTableId) => this.state.pivotTables[pivotTableId],
    );
    if (nextPivotTables.some((pivotTable) => (
      !pivotTable
      || pivotTable.sourceId !== object.slicer.sourceId
      || !isPivotSlicerConnectionCompatible(
        this.getPivotSlicerFieldMembers(pivotTable.id, object.slicer.fieldId),
        object.slicer.presentation,
      )
    ))) {
      return this.createCompletedPivotSlicerMutationTask({
        ok: false,
        code: "invalidSlicerMutation",
      });
    }
    if (stringArraysEqual(
      [...object.slicer.pivotTableIds].sort((left, right) => left.localeCompare(right)),
      canonicalPivotTableIds,
    )) {
      return this.createCompletedPivotSlicerMutationTask({
        ok: true,
        changed: false,
        object: cloneSheetObject(object),
      });
    }
    const mutationTarget = cloneSheetObject(object) as Extract<
      SheetObject,
      { kind: "slicer" }
    >;

    const updateObject = (document: SpreadsheetDocumentState): void => {
      const current = document.sheetObjects[objectId];
      if (!current || current.kind !== "slicer") return;
      current.slicer = {
        ...current.slicer,
        pivotTableIds: canonicalPivotTableIds,
        ...(current.slicer.selectedMemberKeys
          ? { selectedMemberKeys: [...current.slicer.selectedMemberKeys] }
          : {}),
      };
    };
    if (!object.slicer.selectedMemberKeys) {
      this.updateDocument(updateObject, { recalc: false, reapplyFilters: false });
      const updated = this.getSheetObject(objectId);
      return this.createCompletedPivotSlicerMutationTask(updated
        ? { ok: true, changed: true, object: updated }
        : { ok: false, code: "invalidSlicerMutation" });
    }

    const nextConnectionIds = new Set(canonicalPivotTableIds);
    const affectedPivotTableIds = new Set([
      ...object.slicer.pivotTableIds,
      ...canonicalPivotTableIds,
    ]);
    const definitions = new Map<string, PivotDefinition>();
    for (const pivotTableId of [...affectedPivotTableIds].sort()) {
      const pivotTable = this.state.pivotTables[pivotTableId];
      if (!pivotTable) continue;
      if (!nextConnectionIds.has(pivotTableId)) {
        definitions.set(pivotTableId, {
          ...pivotTable.definition,
          filters: pivotTable.definition.filters.filter((filter) => (
            filter.kind !== "slicerItems" || filter.slicerId !== object.id
          )),
        });
        continue;
      }
      const sourceMembers = this.getPivotSlicerFieldMembers(
        pivotTableId,
        object.slicer.fieldId,
      );
      if (!sourceMembers) {
        return this.createCompletedPivotSlicerMutationTask({
          ok: false,
          code: "invalidSlicerMutation",
        });
      }
      definitions.set(
        pivotTableId,
        this.withPivotSlicerFilter(
          pivotTable.definition,
          object,
          object.slicer.selectedMemberKeys,
          sourceMembers.members,
        ),
      );
    }
    const refresh = this.pivotOrchestrator.updateDefinitionsAtomicallyAsync(
      definitions,
      this.pivotComputationExecutor,
      updateObject,
      (document) => isCurrentPivotSlicerMutationTarget(
        document.sheetObjects[objectId],
        mutationTarget,
      ),
    );
    return {
      cancel: () => refresh.cancel(),
      result: refresh.result.then((result): PivotSlicerMutationResult => {
        if (!result.ok) {
          return {
            ok: false,
            code: "pivotRefreshFailed",
            error: result.error,
          };
        }
        const updated = this.getSheetObject(objectId);
        return updated
          ? { ok: true, changed: true, object: updated }
          : { ok: false, code: "invalidSlicerMutation" };
      }),
    };
  },

  createCompletedPivotSlicerMutationTask(this: WorkbookKernelContext, result: PivotSlicerMutationResult): PivotSlicerMutationTask {
    return {
      cancel(): void {},
      result: Promise.resolve(result),
    };
  },

  createChartSheetObject(this: WorkbookKernelContext, sheetId: string, options: CreateChartSheetObjectOptions): SheetObject | null {
    if (!this.state.sheets[sheetId]) return null;

    const anchor = normalizeSheetObjectAnchor(options.anchor);
    if (!anchor || !isSheetObjectAnchorValidForPublication(this, sheetId, anchor)) return null;

    const chart = normalizeChartSpec({
      ...(options.chart ?? {}),
      ...(options.title?.trim() ? { title: options.title.trim() } : {}),
    });
    if (!areChartSheetObjectReferencesValid(this.state, sheetId, chart)) return null;

    const zIndex = this.getNextSheetObjectZIndex(sheetId);
    const id = this.nextSheetObjectId();
    const object: SheetObject = {
      id,
      kind: "chart",
      name: options.name?.trim() || `Chart ${this.sheetObjectCounter}`,
      sheetId,
      anchor,
      zIndex,
      chart,
    };

    this.updateDocument((document) => {
      if (!document.sheets[sheetId]) return;
      document.sheetObjects[id] = cloneSheetObject(object);
    }, { recalc: false, reapplyFilters: false });

    return cloneSheetObject(object);
  },

  createPivotChartSheetObject(this: WorkbookKernelContext, sheetId: string, options: CreatePivotChartSheetObjectOptions): SheetObject | null {
    const pivotTable = this.state.pivotTables[options.pivotTableId];
    const resultState = this.pivotOrchestrator.getResultState(
      options.pivotTableId,
    );
    const source = {
      kind: "pivotTableResult" as const,
      orientation: "columns" as const,
      pivotTableId: options.pivotTableId,
    };
    if (
      !pivotTable
      || !resultState
      || !resolvePivotChartData(
        source,
        resultState,
        this.numericBackend,
        this.getPivotMemberDisplayOptions(),
      )
    ) {
      return null;
    }
    return this.createChartSheetObject(sheetId, {
      anchor: options.anchor,
      chart: {
        pivotChart: true,
        source,
        title: options.title?.trim() || pivotTable.name,
        type: options.type ?? "column",
      },
      name: options.name?.trim()
        || `PivotChart ${this.sheetObjectCounter + 1}`,
    });
  },

  updateChartSpec(this: WorkbookKernelContext, objectId: string, spec: ChartSheetObjectSpec): SheetObject | null {
    const current = this.state.sheetObjects[objectId];
    if (!current || current.kind !== "chart") return null;
    const chart = normalizeChartSpec({
      ...(current.chart ?? {}),
      ...spec,
    });
    if (
      (current.chart?.pivotChart && !chart.pivotChart && spec.pivotChart !== false)
      || (chart.pivotChart && !this.isValidPivotChartConfiguration(current, chart))
      || !areChartSheetObjectReferencesValid(this.state, current.sheetId, chart)
    ) {
      return null;
    }

    let updated: SheetObject | null = null;
    this.updateDocument((document) => {
      const object = document.sheetObjects[objectId];
      if (!object || object.kind !== "chart") return;

      updated = {
        ...object,
        chart,
      };
      document.sheetObjects[objectId] = cloneSheetObject(updated);
    }, { recalc: false, reapplyFilters: false });

    return updated ? cloneSheetObject(updated) : null;
  },

  updateChartSource(this: WorkbookKernelContext, objectId: string, source: ChartDataSource | undefined): SheetObject | null {
    return this.updateChartSpec(objectId, {
      source: cloneChartDataSource(source),
    });
  },

  getResolvedBubbleChartDefinition(this: WorkbookKernelContext, objectId: string) {
    const object = this.state.sheetObjects[objectId];
    if (!object || object.kind !== "chart") return null;
    const chart = normalizeChartSpec(object.chart);
    return resolveBubbleChartForKernel(
      this,
      chart,
      chart.dataOptions,
      object.sheetId,
    )?.durable ?? null;
  },

  getResolvedChartData(this: WorkbookKernelContext, objectId: string, dataOptionsOverride?: ChartDataOptions): ResolvedChartData | null {
    const object = this.state.sheetObjects[objectId];
    if (!object || object.kind !== "chart") return null;
    const chart = normalizeChartSpec(object.chart);
    const dataOptions = dataOptionsOverride ?? chart.dataOptions;
    if (chart.type === "bubble" && !chart.pivotChart) {
      return resolveBubbleChartForKernel(
        this,
        chart,
        dataOptions,
        object.sheetId,
      )?.visible ?? null;
    }
    const source = chart.source;
    if (!source) {
      const explicitBase = resolveExplicitSourceLessChartBase(
        this,
        chart,
        dataOptions,
      );
      return explicitBase
        ? this.applyChartConfiguration(
            explicitBase,
            chart,
            dataOptions,
            object.sheetId,
            explicitBase,
          )
        : null;
    }

    const resolveSourceData = (
      options: ChartDataOptions | undefined,
    ): ResolvedChartData | null => {
      switch (source.kind) {
        case "range":
          return this.resolveRangeChartData(source, options);
        case "table":
          return this.resolveTableChartData(source, options);
        case "namedRange":
          return this.resolveNamedRangeChartData(source, options, object.sheetId);
        case "pivotTableResult":
          return chart.pivotChart
            ? (() => {
                const state = this.pivotOrchestrator.getResultState(
                  source.pivotTableId,
                );
                return state
                  ? resolvePivotChartData(
                      source,
                      state,
                      this.numericBackend,
                      this.getPivotMemberDisplayOptions(),
                    )
                  : null;
              })()
            : this.resolvePivotTableResultChartData(source, options);
      }
    };
    const data = resolveSourceData(dataOptions);
    return data
      ? this.applyChartConfiguration(data, chart, dataOptions, object.sheetId)
      : null;
  },

  updateSheetObjectAnchor(this: WorkbookKernelContext, objectId: string, anchor: SheetObjectAnchor | SheetObjectAnchorInput): SheetObject | null {
    const normalizedAnchor = normalizeSheetObjectAnchor(anchor);
    const current = this.state.sheetObjects[objectId];
    if (
      !current
      || !normalizedAnchor
      || !isSheetObjectAnchorValidForPublication(this, current.sheetId, normalizedAnchor)
    ) return null;

    let updated: SheetObject | null = null;
    this.updateDocument((document) => {
      const object = document.sheetObjects[objectId];
      if (!object || !document.sheets[object.sheetId]) return;

      updated = {
        ...object,
        anchor: normalizedAnchor,
      };
      document.sheetObjects[objectId] = cloneSheetObject(updated);
    }, { recalc: false, reapplyFilters: false });

    return updated ? cloneSheetObject(updated) : null;
  },

  updateSheetObjectZIndex(this: WorkbookKernelContext, objectId: string, zIndex: number): SheetObject | null {
    if (!Number.isSafeInteger(zIndex) || zIndex < 0) return null;

    let updated: SheetObject | null = null;
    this.updateDocument((document) => {
      const object = document.sheetObjects[objectId];
      if (!object) return;

      updated = {
        ...object,
        zIndex,
      };
      document.sheetObjects[objectId] = cloneSheetObject(updated);
    }, { recalc: false, reapplyFilters: false });

    return updated ? cloneSheetObject(updated) : null;
  },

  duplicateSheetObject(this: WorkbookKernelContext, objectId: string): SheetObject | null {
    const source = this.state.sheetObjects[objectId];
    if (!source || !this.state.sheets[source.sheetId]) return null;

    const anchor = normalizeSheetObjectAnchor({
      ...source.anchor,
      offsetX: source.anchor.offsetX + 24,
      offsetY: source.anchor.offsetY + 24,
    });
    if (
      !anchor
      || !isSheetObjectAnchorValidForPublication(this, source.sheetId, anchor)
    ) return null;

    const zIndex = this.getNextSheetObjectZIndex(source.sheetId);
    const id = this.nextSheetObjectId();
    const duplicate: SheetObject = {
      ...cloneSheetObject(source),
      id,
      name: `${source.name} Copy`,
      anchor,
      zIndex,
    };
    if (duplicate.kind === "slicer") {
      duplicate.slicer = {
        ...duplicate.slicer,
        pivotTableIds: [...duplicate.slicer.pivotTableIds],
      };
      delete duplicate.slicer.selectedMemberKeys;
    }

    this.updateDocument((document) => {
      if (!document.sheets[source.sheetId]) return;
      document.sheetObjects[id] = cloneSheetObject(duplicate);
    }, { recalc: false, reapplyFilters: false });

    return cloneSheetObject(duplicate);
  },

  removeSheetObject(this: WorkbookKernelContext, objectId: string): boolean {
    const object = this.state.sheetObjects[objectId];
    if (!object) return false;

    if (object.kind === "slicer" && object.slicer.selectedMemberKeys) {
      const definitions = new Map<string, PivotDefinition>();
      for (const pivotTableId of object.slicer.pivotTableIds) {
        const pivotTable = this.state.pivotTables[pivotTableId];
        if (!pivotTable) continue;
        definitions.set(pivotTable.id, {
          ...pivotTable.definition,
          filters: pivotTable.definition.filters.filter((filter) => (
            filter.kind !== "slicerItems" || filter.slicerId !== object.id
          )),
        });
      }
      if (definitions.size > 0) {
        return this.pivotOrchestrator.updateDefinitionsAtomically(
          definitions,
          (document) => {
            delete document.sheetObjects[objectId];
          },
        ).ok;
      }
    }

    this.updateDocument((document) => {
      delete document.sheetObjects[objectId];
    }, { recalc: false, reapplyFilters: false });

    return true;
  },

  createChartDataResolverOptions(this: WorkbookKernelContext, sheetId: string, dataOptions: ChartDataOptions | undefined): ResolveRangeChartDataOptions | null {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return null;

    return {
      getCellData: (row, col) => this.getCellData(sheetId, row, col),
      includeColumn: (col) => (
        dataOptions?.includeHiddenColumns !== false
        || (
          !sheet.hiddenColumns?.[col]
          && !isWorksheetOutlineIndexHidden(sheet.columnGroups, col)
        )
      ),
      includeRow: (row) => (
        (dataOptions?.includeFilteredRows !== false || !sheet.filteredRows?.[row])
        && (
          dataOptions?.includeHiddenRows !== false
          || (
            !sheet.hiddenRows?.[row]
            && !isWorksheetOutlineIndexHidden(sheet.rowGroups, row)
          )
        )
      ),
    };
  },

  resolveRangeChartData(this: WorkbookKernelContext, source: Extract<ChartDataSource, { kind: "range" }>, dataOptions: ChartDataOptions | undefined): ResolvedChartData | null {
    const options = this.createChartDataResolverOptions(source.sheetId, dataOptions);
    return options ? resolveRangeChartData(source, options) : null;
  },

  resolveTableChartData(this: WorkbookKernelContext, source: Extract<ChartDataSource, { kind: "table" }>, dataOptions: ChartDataOptions | undefined): ResolvedChartData | null {
    const table = this.state.tables[source.tableId];
    if (!table) return null;
    const options = this.createChartDataResolverOptions(table.sheetId, dataOptions);
    return options ? resolveTableChartData(source, table, options) : null;
  },

  resolveNamedRangeChartData(this: WorkbookKernelContext, source: Extract<ChartDataSource, { kind: "namedRange" }>, dataOptions: ChartDataOptions | undefined, worksheetId?: string): ResolvedChartData | null {
    const namedRange = resolveNamedRange(this.state.namedRanges, source.name, worksheetId, source.scope);
    if (!namedRange || namedRange.referenceError || namedRange.refersTo) return null;
    const options = this.createChartDataResolverOptions(namedRange.sheetId, dataOptions);
    return options ? resolveNamedRangeChartData(source, namedRange, options) : null;
  },

  resolvePivotTableResultChartData(this: WorkbookKernelContext, source: Extract<ChartDataSource, { kind: "pivotTableResult" }>, dataOptions: ChartDataOptions | undefined): ResolvedChartData | null {
    const state = this.pivotOrchestrator.getResultState(source.pivotTableId);
    if (!state?.region) return null;
    const options = this.createChartDataResolverOptions(
      state.region.sheetId,
      dataOptions,
    );
    return options
      ? resolvePivotTableResultChartData(source, state.region.range, options)
      : null;
  },

  resolveChartSeriesRangeValues(
    this: WorkbookKernelContext,
    reference: ChartRangeReference | undefined,
    dataOptions: ChartDataOptions | undefined,
    includedIndexes?: readonly number[],
  ): Pick<ResolvedChartSeries, "valueCells" | "values"> | null {
    if (!reference) return null;
    const options = this.createChartDataResolverOptions(reference.sheetId, dataOptions);
    return options ? resolveChartRangeValues(reference, options, includedIndexes) : null;
  },

  applyChartConfiguration(
    this: WorkbookKernelContext,
    data: ResolvedChartData,
    chart: ChartSheetObjectSpec,
    dataOptions: ChartDataOptions | undefined = chart.dataOptions,
    worksheetId?: string,
    durableDataOverride?: ResolvedChartData,
  ): ResolvedChartData {
    const visibilityExclusionsEnabled = (
      dataOptions?.includeFilteredRows === false
      || dataOptions?.includeHiddenColumns === false
      || dataOptions?.includeHiddenRows === false
    );
    const unfilteredDataOptions: ChartDataOptions = {
      ...dataOptions,
      includeFilteredRows: true,
      includeHiddenColumns: true,
      includeHiddenRows: true,
    };
    const durableSourceData = durableDataOverride ?? (!chart.pivotChart
      && visibilityExclusionsEnabled
      ? (() => {
          switch (data.source.kind) {
            case "range":
              return this.resolveRangeChartData(data.source, unfilteredDataOptions);
            case "table":
              return this.resolveTableChartData(data.source, unfilteredDataOptions);
            case "namedRange":
              return this.resolveNamedRangeChartData(
                data.source,
                unfilteredDataOptions,
                worksheetId,
              );
            case "pivotTableResult":
              return this.resolvePivotTableResultChartData(
                data.source,
                unfilteredDataOptions,
              );
          }
        })() ?? data
      : data);
    const sourceSheetId = (() => {
      switch (data.source.kind) {
        case "range":
          return data.source.sheetId;
        case "table":
          return this.state.tables[data.source.tableId]?.sheetId;
        case "namedRange":
          return resolveNamedRange(
            this.state.namedRanges,
            data.source.name,
            worksheetId,
            data.source.scope,
          )?.sheetId;
        case "pivotTableResult":
          return this.pivotOrchestrator.getResultState(
            data.source.pivotTableId,
          )?.region?.sheetId;
      }
    })();
    const sourceResolverOptions = sourceSheetId
      ? this.createChartDataResolverOptions(sourceSheetId, dataOptions)
      : null;
    const sourcePositionResolverOptions = sourceResolverOptions
      && durableSourceData.mapping
      ? {
          getCellData: sourceResolverOptions.getCellData,
          ...(durableSourceData.mapping.orientation === "columns"
            && sourceResolverOptions.includeRow
            ? { includeRow: sourceResolverOptions.includeRow }
            : {}),
          ...(durableSourceData.mapping.orientation === "rows"
            && sourceResolverOptions.includeColumn
            ? { includeColumn: sourceResolverOptions.includeColumn }
            : {}),
        }
      : sourceResolverOptions;
    const addSourceCellsToVisibilityMask = (
      visibility: ChartVisibilityState,
      cells: readonly { col: number; row: number }[],
      options: ResolveRangeChartDataOptions | null = sourceResolverOptions,
    ) => {
      if (options && !areChartCellsFixedAxesIncluded(cells, options)) {
        visibility.fixedAxesIncluded = false;
      }
      const includedIndexes = options
        ? resolveChartCellsIncludedIndexes(
            cells,
            createChartCellsPositionResolverOptions(cells, options),
          )
        : cells.map((_, index) => index);
      mergeChartVisibilityMask(
        visibility.masksByLength,
        cells.length,
        includedIndexes,
      );
    };
    const addRangeToVisibilityMask = (
      visibility: ChartVisibilityState,
      reference: ChartRangeReference | undefined,
    ): boolean => {
      const length = getChartRangeLogicalLength(reference);
      if (!reference || length === null) return false;
      const options = this.createChartDataResolverOptions(
        reference.sheetId,
        dataOptions,
      );
      if (!options) return false;
      if (!areChartRangeFixedAxesIncluded(reference, options)) {
        visibility.fixedAxesIncluded = false;
      }
      const includedIndexes = resolveChartRangeIncludedIndexes(
        reference,
        createChartRangePositionResolverOptions(reference, options),
      );
      if (includedIndexes) {
        mergeChartVisibilityMask(
          visibility.masksByLength,
          length,
          includedIndexes,
        );
      }
      return includedIndexes !== null;
    };
    const allVisibilitySeriesSpecs: NonNullable<ChartSheetObjectSpec["series"]> = chart.series
      ?? durableSourceData.series.map((_, sourceIndex) => ({ sourceIndex }));
    // Pie charts have a single durable series. Ignore unsupported extra specs
    // here as well as in the final projection so their visibility cannot alter
    // the visible categories of the represented series.
    const visibilitySeriesSpecs = chart.type === "pie"
      ? allVisibilitySeriesSpecs.slice(0, 1)
      : allVisibilitySeriesSpecs;
    const isScatterSeriesSpec = (spec: ChartSeriesSpec): boolean => (
      (spec.chartType ?? chart.type) === "scatter"
    );
    const sharedVisibility: ChartVisibilityState = {
      fixedAxesIncluded: true,
      masksByLength: new Map<number, number[]>(),
    };
    const explicitCategoryVisibility: ChartVisibilityState = {
      fixedAxesIncluded: true,
      masksByLength: new Map<number, number[]>(),
    };
    // Non-Pivot Bubble charts never reach this generic resolver. Retain the
    // existing PivotChart source-mask behavior for unsupported Bubble roles.
    const hasExplicitPivotBubbleRoleMappings = chart.pivotChart
      && chart.type === "bubble"
      && visibilitySeriesSpecs.some((spec) => (
        spec.valuesSource || spec.xValuesSource || spec.bubbleSizeSource
      ));
    const sourcePositionCells = durableSourceData.series[0]?.valueCells;
    if (sourcePositionCells && !hasExplicitPivotBubbleRoleMappings) {
      addSourceCellsToVisibilityMask(
        sharedVisibility,
        sourcePositionCells,
        sourcePositionResolverOptions,
      );
    }
    addRangeToVisibilityMask(sharedVisibility, chart.categorySource);
    addRangeToVisibilityMask(explicitCategoryVisibility, chart.categorySource);
    const visibilityMasksBySeries = !chart.pivotChart
      ? visibilitySeriesSpecs.map((spec) => {
          const isFullyExplicitScatter = isScatterSeriesSpec(spec)
            && spec.valuesSource !== undefined
            && spec.xValuesSource !== undefined;
          // Fully explicit Scatter X/Y roles own their point visibility. The
          // chart's generic source may be only an authoring placeholder and
          // must not remove points from unrelated ranges. An explicitly
          // configured category range remains a shared label constraint.
          const seedVisibility = isFullyExplicitScatter
            ? explicitCategoryVisibility
            : sharedVisibility;
          const visibility = {
            fixedAxesIncluded: seedVisibility.fixedAxesIncluded,
            masksByLength: new Map(seedVisibility.masksByLength),
            sourceResolved: false,
          };
          if (spec.sourceIndex !== undefined) {
            const sourceSeries = durableSourceData.series[spec.sourceIndex];
            visibility.sourceResolved = sourceSeries !== undefined;
            const sourceValueCells = sourceSeries?.valueCells;
            if (sourceValueCells) {
              addSourceCellsToVisibilityMask(visibility, sourceValueCells);
            }
          } else {
            visibility.sourceResolved = addRangeToVisibilityMask(
              visibility,
              spec.valuesSource,
            );
          }
          addRangeToVisibilityMask(visibility, spec.xValuesSource);
          addRangeToVisibilityMask(visibility, spec.bubbleSizeSource);
          return visibility;
        })
      : [];
    // Category positions are shared across configured series. Intersect only
    // exclusions along each range's varying axis so offset ranges stay aligned.
    const visibilityMasksByLength = new Map(sharedVisibility.masksByLength);
    for (const [seriesIndex, visibility] of visibilityMasksBySeries.entries()) {
      // Scatter X/Y pairs are independent per series. Their role-local
      // exclusions must not remove the same logical position from another
      // Scatter series (which may live on a different sheet). Categorical
      // series retain the established shared-category intersection.
      if (isScatterSeriesSpec(visibilitySeriesSpecs[seriesIndex]!)) continue;
      if (!visibility.fixedAxesIncluded || !visibility.sourceResolved) continue;
      for (const [length, includedIndexes] of visibility.masksByLength) {
        mergeChartVisibilityMask(
          visibilityMasksByLength,
          length,
          includedIndexes,
        );
      }
    }
    const getIncludedIndexes = (
      reference: ChartRangeReference | undefined,
      seriesIndex?: number,
    ) => {
      const length = getChartRangeLogicalLength(reference);
      const seriesVisibility = seriesIndex === undefined
        ? undefined
        : visibilityMasksBySeries[seriesIndex];
      const masksByLength = seriesVisibility && seriesIndex !== undefined
        && isScatterSeriesSpec(visibilitySeriesSpecs[seriesIndex]!)
        ? seriesVisibility.masksByLength
        : visibilityMasksByLength;
      return length === null
        ? undefined
        : masksByLength.get(length);
    };
    const getAlignedScatterIndexes = (
      spec: ChartSeriesSpec,
      seriesIndex: number,
      yLength: number,
    ): number[] | undefined => {
      if (!isScatterSeriesSpec(spec) || !spec.xValuesSource) return undefined;
      const xLength = getChartRangeLogicalLength(spec.xValuesSource);
      if (xLength === null) return [];
      const visibility = visibilityMasksBySeries[seriesIndex];
      if (!visibility) return [];
      const yIndexes = visibility.masksByLength.get(yLength)
        ?? Array.from({ length: yLength }, (_, index) => index);
      const xIndexes = visibility.masksByLength.get(xLength)
        ?? Array.from({ length: xLength }, (_, index) => index);
      const xIndexSet = new Set(xIndexes);
      return yIndexes.filter((index) => index < xLength && xIndexSet.has(index));
    };
    const sourceSeries = data.series.map((series, sourceIndex) => ({
      ...series,
      sourceIndex,
    }));
    const configuredSeries = chart.pivotChart
      ? sourceSeries.map((source, sourceIndex) => {
          const semanticSpecIndex = source.semanticKey
            ? chart.series?.findIndex((candidate) => (
                candidate.semanticKey === source.semanticKey
              )) ?? -1
            : -1;
          const legacySpecIndex = semanticSpecIndex < 0
            ? chart.series?.findIndex((candidate) => (
                candidate.semanticKey === undefined
                && candidate.sourceIndex === sourceIndex
                && !candidate.valuesSource
                && !candidate.xValuesSource
                && !candidate.bubbleSizeSource
                && !candidate.nameSource
              )) ?? -1
            : -1;
          const presentationIndex = semanticSpecIndex >= 0
            ? semanticSpecIndex
            : legacySpecIndex >= 0 ? legacySpecIndex : undefined;
          const spec = presentationIndex === undefined
            ? undefined
            : chart.series?.[presentationIndex];
          const legacyStyle = chart.seriesStyles?.[presentationIndex ?? sourceIndex];
          const color = spec?.color
            ?? spec?.style?.color
            ?? spec?.style?.fill?.color
            ?? spec?.style?.line?.color
            ?? legacyStyle?.color
            ?? legacyStyle?.fill?.color
            ?? legacyStyle?.line?.color;
          return {
            ...source,
            ...(presentationIndex !== undefined ? { presentationIndex } : {}),
            ...(spec?.axisGroup ? { axisGroup: spec.axisGroup } : {}),
            ...(spec?.chartType ? { chartType: spec.chartType } : {}),
            ...(color ? { color } : {}),
            ...(spec?.name ? { name: spec.name } : {}),
          };
        })
      : chart.series
      ? chart.series.flatMap((spec, seriesIndex) => {
          const visibility = visibilityMasksBySeries[seriesIndex];
          if (visibility && (
            !visibility.fixedAxesIncluded
            || !visibility.sourceResolved
          )) {
            return [];
          }
          let source: ResolvedChartSeries | undefined;
          if (spec.sourceIndex !== undefined) {
            const durableSource = durableSourceData.series[spec.sourceIndex];
            const alignedScatterIndexes = durableSource
              ? getAlignedScatterIndexes(spec, seriesIndex, durableSource.values.length)
              : undefined;
            const includedIndexes = durableSource
              ? (alignedScatterIndexes
                  ?? (isScatterSeriesSpec(spec)
                    ? visibility?.masksByLength.get(durableSource.values.length)
                    : visibilityMasksByLength.get(durableSource.values.length)))
              : undefined;
            source = durableSource && includedIndexes
              ? {
                  ...filterResolvedChartSeriesByIndexes(
                    durableSource,
                    includedIndexes,
                  ),
                  sourceIndex: spec.sourceIndex,
                }
              : sourceSeries[spec.sourceIndex];
          } else if (spec.valuesSource) {
            const yLength = getChartRangeLogicalLength(spec.valuesSource);
            const alignedScatterIndexes = yLength === null
              ? undefined
              : getAlignedScatterIndexes(spec, seriesIndex, yLength);
            const includedIndexes = alignedScatterIndexes
              ?? getIncludedIndexes(spec.valuesSource, seriesIndex);
            const values = this.resolveChartSeriesRangeValues(
              spec.valuesSource,
              dataOptions,
              includedIndexes,
            );
            if (values) {
              source = {
                name: `Series ${seriesIndex + 1}`,
                ...(isScatterSeriesSpec(spec) && includedIndexes
                  ? { pointIndexes: [...includedIndexes] }
                  : {}),
                ...values,
              };
            }
          }
          if (!source) return [];
          const label = spec.nameSource && this.state.sheets[spec.nameSource.sheetId]
            ? resolveChartCellLabel(spec.nameSource, source.name, {
                getCellData: (row, col) => this.getCellData(spec.nameSource!.sheetId, row, col),
              })
            : source.label;
          const xValues = this.resolveChartSeriesRangeValues(
            spec.xValuesSource,
            dataOptions,
            source?.pointIndexes
              ?? getIncludedIndexes(spec.xValuesSource, seriesIndex),
          );
          const bubbleSizes = this.resolveChartSeriesRangeValues(
            spec.bubbleSizeSource,
            dataOptions,
            getIncludedIndexes(spec.bubbleSizeSource, seriesIndex),
          );
          const color = spec.color
            ?? spec.style?.color
            ?? spec.style?.fill?.color
            ?? spec.style?.line?.color;
          return [{
            ...source,
            presentationIndex: seriesIndex,
            ...(spec.axisGroup ? { axisGroup: spec.axisGroup } : {}),
            ...(bubbleSizes
              ? {
                  bubbleSizeCells: bubbleSizes.valueCells,
                  bubbleSizes: bubbleSizes.values,
                }
              : {}),
            ...(spec.chartType ? { chartType: spec.chartType } : {}),
            ...(color ? { color } : {}),
            ...(label ? { label } : {}),
            name: spec.name ?? label?.text ?? source.name,
            ...(xValues
              ? {
                  xValueCells: xValues.valueCells,
                  xValues: xValues.values,
                }
              : {}),
          }];
        })
      : (visibilityExclusionsEnabled ? durableSourceData.series : sourceSeries)
        .flatMap((source, sourceIndex) => {
          const visibility = visibilityMasksBySeries[sourceIndex];
          if (visibility && (
            !visibility.fixedAxesIncluded
            || !visibility.sourceResolved
          )) {
            return [];
          }
          const includedIndexes = visibilityMasksByLength.get(source.values.length);
          const resolvedSource = includedIndexes
            ? filterResolvedChartSeriesByIndexes(source, includedIndexes)
            : source;
          const style = chart.seriesStyles?.[sourceIndex];
          const color = style?.color ?? style?.fill?.color ?? style?.line?.color;
          return [{
            ...resolvedSource,
            sourceIndex,
            ...(color ? { color } : {}),
          }];
        });
    const series = chart.type === "pie"
      ? configuredSeries.slice(0, 1)
      : configuredSeries;

    const durableCategoryLabels = durableSourceData.categoryLabels ?? [];
    const sourceCategoryIndexes = visibilityMasksByLength.get(
      durableSourceData.categories.length,
    );
    // Preserve the prior PivotChart category fallback. Non-Pivot Bubble
    // category cardinality is owned by resolveBubbleChart.
    const explicitPivotBubblePointCount = chart.pivotChart
      && chart.type === "bubble"
      && chart.series?.some((spec) => (
        spec.valuesSource && spec.xValuesSource && spec.bubbleSizeSource
      ))
      ? series.reduce((count, item) => Math.max(
          count,
          item.values.length,
          item.xValues?.length ?? 0,
          item.bubbleSizes?.length ?? 0,
        ), 0)
      : 0;
    let categoryLabels = explicitPivotBubblePointCount > 0
      ? Array.from({ length: explicitPivotBubblePointCount }, (_, index) => ({
          fallback: `${index + 1}`,
          kind: "fallback" as const,
          text: `${index + 1}`,
        }))
      : sourceCategoryIndexes
        ? sourceCategoryIndexes.flatMap((index) => (
            durableCategoryLabels[index] ? [durableCategoryLabels[index]!] : []
          ))
        : data.categoryLabels ?? [];
    if (
      !chart.pivotChart
      && chart.categorySource
      && this.state.sheets[chart.categorySource.sheetId]
    ) {
      const categoryOptions = this.createChartDataResolverOptions(
        chart.categorySource.sheetId,
        dataOptions,
      );
      const resolvedLabels = categoryOptions
        ? resolveChartRangeLabels(
            chart.categorySource,
            categoryOptions,
            getIncludedIndexes(chart.categorySource),
          )
        : null;
      if (resolvedLabels && resolvedLabels.length > 0) {
        // Truncate or pad the override to the category count so a label range
        // of any 1-D length is usable.
        categoryLabels = Array.from({ length: categoryLabels.length }, (_, index) => (
          resolvedLabels[index] ?? {
            fallback: `${index + 1}`,
            kind: "fallback" as const,
            text: `${index + 1}`,
          }
        ));
      }
    }

    const projectedSourceLessCategories = durableDataOverride !== undefined
      && sourceCategoryIndexes !== undefined;
    return {
      ...data,
      categories: projectedSourceLessCategories
        ? categoryLabels.map((label) => label.text)
        : categoryLabels.length > 0
          ? categoryLabels.map((label) => label.text)
          : data.categories,
      categoryIndexes: sourceCategoryIndexes
        ? [...sourceCategoryIndexes]
        : Array.from(
            { length: categoryLabels.length > 0 ? categoryLabels.length : data.categories.length },
            (_, index) => index,
          ),
      categoryLabels,
      mapping: durableSourceData.mapping
        ? {
            ...durableSourceData.mapping,
            categoryLabels,
            bubbleSizeCells: series.map((item) => item.bubbleSizeCells ?? []),
            seriesLabels: series.flatMap((item) => item.label ? [item.label] : []),
            valueCells: series.map((item) => item.valueCells ?? []),
            xValueCells: series.map((item) => item.xValueCells ?? []),
          }
        : undefined,
      series,
    };
  },

  getPivotMemberDisplayOptions(this: WorkbookKernelContext): {
    dateOrderPreference: DateOrderPreference;
    decimalSeparator: string;
    locale: string | undefined;
    thousandsSeparator: string;
  } {
    return {
      dateOrderPreference: this.dateOrderPreference,
      decimalSeparator: this.decimalSeparator,
      locale: this.locale,
      thousandsSeparator: this.thousandsSeparator,
    };
  },

  isValidPivotChartConfiguration(this: WorkbookKernelContext, current: SheetObject, chart: ChartSheetObjectSpec): boolean {
    if (current.kind !== "chart") return false;
    const source = chart.source;
    if (!source || source.kind !== "pivotTableResult" || chart.categorySource) {
      return false;
    }
    const currentSource = current.chart?.source;
    if (
      current.chart?.pivotChart
      && (
        currentSource?.kind !== "pivotTableResult"
        || currentSource.pivotTableId !== source.pivotTableId
        || currentSource.orientation !== source.orientation
      )
    ) {
      return false;
    }
    if (!chart.series) return true;
    const series = chart.series;
    const semanticKeys = new Set<string>();
    let previousLegacySourceIndex = -1;
    return series.every((item) => {
      if (
        item.sourceIndex === undefined
        || item.valuesSource
        || item.xValuesSource
        || item.bubbleSizeSource
        || item.nameSource
      ) {
        return false;
      }
      if (item.semanticKey) {
        if (semanticKeys.has(item.semanticKey)) return false;
        semanticKeys.add(item.semanticKey);
        return true;
      }
      if (item.sourceIndex <= previousLegacySourceIndex) return false;
      previousLegacySourceIndex = item.sourceIndex;
      return true;
    });
  },

  getPivotSlicerFieldMembers(this: WorkbookKernelContext, pivotTableId: string, fieldId: string): {
    fieldKind: PivotSourceFieldKind;
    fieldName: string;
    members: Array<{ count: number; key: string; value: CellValue }>;
  } | null {
    const state = this.pivotOrchestrator.getResultState(pivotTableId);
    const field = state?.sourceFields?.find((candidate) => (
      candidate.id === fieldId
      && !candidate.dateGrouping
      && !candidate.numericGrouping
      && !candidate.manualGrouping
    ));
    if (!field || !state?.sourceMembers) return null;

    return {
      fieldKind: field.kind ?? "blank",
      fieldName: field.name,
      members: state.sourceMembers
        .filter((member) => member.fieldId === fieldId)
        .map((member) => ({
          count: member.count,
          key: createPivotCellValueKey(member.value, this.numericBackend),
          value: clonePivotCellValue(member.value),
        })),
    };
  },

  withPivotSlicerFilter(this: WorkbookKernelContext, definition: PivotDefinition, object: Extract<SheetObject, { kind: "slicer" }>, selectedMemberKeys: readonly string[] | undefined, members: readonly { key: string; value: CellValue }[]): PivotDefinition {
    const filters = definition.filters.filter((filter) => (
      filter.kind !== "slicerItems" || filter.slicerId !== object.id
    ));
    if (!selectedMemberKeys) return { ...definition, filters };

    const selectedKeySet = new Set(selectedMemberKeys);
    const filter: PivotSlicerItemFilter = {
      id: `pivot-slicer-filter:${object.id}`,
      kind: "slicerItems",
      slicerId: object.id,
      fieldId: object.slicer.fieldId,
      mode: "include",
      items: members
        .filter((member) => selectedKeySet.has(member.key))
        .map((member) => clonePivotCellValue(member.value)),
    };
    return {
      ...definition,
      filters: [...filters, filter],
    };
  },

  withConnectedPivotSlicerFilters(this: WorkbookKernelContext, pivotTable: SpreadsheetPivotTable, definition: PivotDefinition): PivotDefinition {
    let filters: PivotFilter[] = definition.filters.filter((filter) => (
      filter.kind !== "slicerItems"
    ));
    const slicers = Object.values(this.state.sheetObjects)
      .filter((object): object is Extract<SheetObject, { kind: "slicer" }> => (
        object.kind === "slicer"
        && object.slicer.sourceId === pivotTable.sourceId
        && object.slicer.pivotTableIds.includes(pivotTable.id)
      ))
      .sort((left, right) => left.id.localeCompare(right.id));

    for (const slicer of slicers) {
      const selectedMemberKeys = slicer.slicer.selectedMemberKeys;
      if (!selectedMemberKeys) continue;
      const sourceMembers = this.getPivotSlicerFieldMembers(
        pivotTable.id,
        slicer.slicer.fieldId,
      );
      const selectedKeySet = new Set(selectedMemberKeys);
      let items = sourceMembers?.members
        .filter((member) => selectedKeySet.has(member.key))
        .map((member) => clonePivotCellValue(member.value));
      if (items?.length !== selectedMemberKeys.length) {
        const current = pivotTable.definition.filters.find(
          (filter): filter is PivotSlicerItemFilter => (
            filter.kind === "slicerItems" && filter.slicerId === slicer.id
          ),
        );
        items = current?.items.map(clonePivotCellValue);
      }
      if (!items || items.length === 0) continue;
      filters = [
        ...filters,
        {
          id: `pivot-slicer-filter:${slicer.id}`,
          kind: "slicerItems",
          slicerId: slicer.id,
          fieldId: slicer.slicer.fieldId,
          mode: "include",
          items,
        },
      ];
    }
    return { ...definition, filters };
  },
};

export type ObjectsMethods = typeof objectsMethods;

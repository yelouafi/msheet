import {importNumberFormat, exportNumberFormat} from "./xlsx-codec-number-formats";
import {recognizeFixedPivotStyle, fixedPivotStyleName} from "./xlsx-pivot-style";
import { cellKey, parseKey } from "@msheet/core/cell-address";
import { numberBackend, numericToApproxNumber } from "@msheet/core/numeric";
import { DEFAULT_COLS, DEFAULT_ROWS } from "@msheet/core/spreadsheet-defaults";
import type { CellValue, SpreadsheetTable, Worksheet } from "@msheet/core/types";
import {
  normalizePivotDefinition,
  PIVOT_DEFINITION_SCHEMA_VERSION,
  computePivotResult,
  computePivotTabularLayout,
  createPersistedPivotDefinition,
  getPivotDateGroupingMemberDisplayValue,
  getPivotManualGroupingMemberId,
  isSupportedPivotDateGroupingLevels,
  materializePivotDateGroupings,
  materializePivotManualGroupings,
  materializePivotNumericGroupings,
  resolvePivotSource,
  type NormalizedPivotDefinition,
  type PivotDateGroupingLevel,
  type PivotFilter,
  type PivotManualGroupingRule,
  type PivotMeasure,
  type PivotNumericGroupingRule,
  type PivotResult,
  type PivotSource,
  type PivotRegionSource,
  type PivotTabularLayout,
  type ResolvedPivotSource,
} from "@msheet/pivot";
import type {XlsxBridgePivotTableV6, XlsxBridgeDocument} from "./xlsx-bridge-document";
import {
  XlsxWorkbookFormatError,
  type XlsxCoreCellValue,
  type XlsxCorePivotCacheRecord,
  type XlsxCorePivotTableRecord,
  type XlsxCoreWorkbookRecord,
} from "@msheet/xlsx";
import {
  cellValueToCore,
  coreValueToCellValue,
  serialToIso,
} from "./xlsx-codec-cells-styles";
import {
  MAX_XLSX_COLUMNS,
  MAX_XLSX_ROWS,
  WarningBag,
} from "./xlsx-codec-shared";
export function corePivotsToState(
  source: XlsxCoreWorkbookRecord,
  sheetOrder: readonly string[],
  sheets: Record<string, Worksheet>,
  tables: Record<string, SpreadsheetTable>,
  warnings: WarningBag,
): {
  pivotSources: Record<string, PivotSource>;
  pivotTables: Record<string, XlsxBridgePivotTableV6>;
} {
  const pivotSources: Record<string, PivotSource> = {};
  const pivotTables: Record<string, XlsxBridgePivotTableV6> = {};
  const fieldIdsByCacheId = new Map<number, readonly (string | undefined)[]>();
  const cachesById = new Map<number, XlsxCorePivotCacheRecord>();
  const tablesByName = new Map(
    Object.values(tables).map((table) => [table.name.normalize("NFC").toLowerCase(), table]),
  );

  for (const cache of source.pivotCaches ?? []) {
    cachesById.set(cache.cacheId, cache);
    if (!cache.source) continue;
    const sourceId = `xlsx-pivot-source-${cache.cacheId}`;
    const sourceFields = cache.fields.filter((field) => field.databaseField !== false);
    if (cache.source.kind === "range") {
      const sheetId = sheetOrder[cache.source.sheetIndex];
      const width = cache.source.range.end.col - cache.source.range.start.col + 1;
      if (!sheetId || width !== sourceFields.length) {
        throw new XlsxWorkbookFormatError(
          "invalid-file",
          `PivotCache ${cache.cacheId} field metadata does not match its worksheet source.`,
        );
      }
      const sourceFieldIds = sourceFields.map((_, index) => `${sourceId}:field:${index + 1}`);
      let sourceFieldIndex = 0;
      const fieldIds: Array<string | undefined> = cache.fields.map((field) => (
        field.databaseField === false ? undefined : sourceFieldIds[sourceFieldIndex++]
      ));
      cache.fields.forEach((field, index) => {
        if (fieldIds[index] || field.grouping?.baseFieldIndex === undefined) return;
        fieldIds[index] = fieldIds[field.grouping.baseFieldIndex];
      });
      pivotSources[sourceId] = {
        id: sourceId,
        kind: "range",
        revision: 1,
        refreshPolicy: "manual",
        sheetId,
        range: cache.source.range,
        fieldIds: sourceFieldIds,
      };
      fieldIdsByCacheId.set(cache.cacheId, fieldIds);
      continue;
    }

    const table = tablesByName.get(cache.source.tableName.normalize("NFC").toLowerCase());
    if (!table) {
      warnings.add(
        "pivot-tables",
        `PivotCache ${cache.cacheId} uses a named source that is not an imported worksheet table.`,
      );
      continue;
    }
    if (table.columns.length !== sourceFields.length) {
      throw new XlsxWorkbookFormatError(
        "invalid-file",
        `PivotCache ${cache.cacheId} field metadata does not match its table source.`,
      );
    }
    pivotSources[sourceId] = {
      id: sourceId,
      kind: "table",
      revision: 1,
      refreshPolicy: "manual",
      tableId: table.id,
    };
    let sourceFieldIndex = 0;
    const fieldIds: Array<string | undefined> = cache.fields.map((field) => (
      field.databaseField === false
        ? undefined
        : table.columns[sourceFieldIndex++]?.id
    ));
    cache.fields.forEach((field, index) => {
      if (fieldIds[index] || field.grouping?.baseFieldIndex === undefined) return;
      fieldIds[index] = fieldIds[field.grouping.baseFieldIndex];
    });
    fieldIdsByCacheId.set(cache.cacheId, fieldIds);
  }

  const fieldIdAt = (
    pivot: XlsxCorePivotTableRecord,
    fieldIds: readonly (string | undefined)[],
    index: number,
  ): string => {
    const fieldId = fieldIds[index];
    if (!fieldId) {
      throw new XlsxWorkbookFormatError(
        "invalid-file",
        `PivotTable ${JSON.stringify(pivot.name)} references a missing source field.`,
      );
    }
    return fieldId;
  };

  source.sheets.forEach((sourceSheet, sheetIndex) => {
    const sheetId = sheetOrder[sheetIndex];
    const sheet = sheetId ? sheets[sheetId] : undefined;
    if (!sheetId || !sheet) return;
    (sourceSheet.pivotTables ?? []).forEach((pivot, pivotIndex) => {
      if (!pivot.name.trim()) {
        warnings.add("pivot-tables", `PivotTable ${JSON.stringify(pivot.name)} has an invalid decoded name and was not imported.`, sourceSheet.name);
        return;
      }
      const cache = cachesById.get(pivot.cacheId);
      const sourceId = `xlsx-pivot-source-${pivot.cacheId}`;
      const fieldIds = fieldIdsByCacheId.get(pivot.cacheId);
      if (!cache || !pivotSources[sourceId] || !fieldIds) {
        warnings.add(
          "pivot-tables",
          `PivotTable ${JSON.stringify(pivot.name)} uses an unsupported PivotCache source and was not imported.`,
          sourceSheet.name,
        );
        return;
      }
      if (pivot.fieldCount !== cache.fields.length) {
        throw new XlsxWorkbookFormatError(
          "invalid-file",
          `PivotTable ${JSON.stringify(pivot.name)} field metadata does not match its PivotCache.`,
        );
      }
      if (pivot.unsupportedSemantics || pivot.dataFields.length !== pivot.dataFieldCount) {
        warnings.add(
          "pivot-tables",
          `PivotTable ${JSON.stringify(pivot.name)} contains unsupported semantic filters or measures and was not imported.`,
          sourceSheet.name,
        );
        return;
      }

      const groupingBody = (fieldIndex: number) => {
        const grouping = cache.fields[fieldIndex]?.grouping;
        return grouping?.range || grouping?.discreteItemIndexes ? grouping : undefined;
      };
      const groupedFieldIndexes = new Set([
        ...pivot.rowFieldIndexes,
        ...pivot.columnFieldIndexes,
      ].filter((fieldIndex) => groupingBody(fieldIndex)));
      if (
        pivot.reportFieldIndexes.some((fieldIndex) => groupingBody(fieldIndex))
        || pivot.filters.some((filter) => (
          (filter.kind === "report" || filter.kind === "axis")
          && groupedFieldIndexes.has(filter.fieldIndex)
        ))
        || pivot.dataFields.some((field) => (
          cache.fields[field.fieldIndex]?.databaseField === false
        ))
      ) {
        warnings.add(
          "pivot-tables",
          `PivotTable ${JSON.stringify(pivot.name)} filters or aggregates a grouped cache field in a form that is not imported yet.`,
          sourceSheet.name,
        );
        return;
      }

      const dateLevelsByFieldId = new Map<string, PivotDateGroupingLevel[]>();
      const numericGroupings: PivotNumericGroupingRule[] = [];
      const manualGroupings: PivotManualGroupingRule[] = [];
      let groupingUnsupported = false;
      for (const fieldIndex of groupedFieldIndexes) {
        const field = cache.fields[fieldIndex]!;
        const grouping = groupingBody(fieldIndex)!;
        const baseFieldIndex = grouping.baseFieldIndex;
        if (baseFieldIndex === undefined) {
          groupingUnsupported = true;
          break;
        }
        const baseFieldId = fieldIdAt(pivot, fieldIds, baseFieldIndex);
        if (grouping.range?.groupBy === "range") {
          if (numericGroupings.some((rule) => rule.fieldId === baseFieldId)) {
            groupingUnsupported = true;
            break;
          }
          numericGroupings.push({
            fieldId: baseFieldId,
            start: { kind: "number", value: grouping.range.startNumber! },
            end: { kind: "number", value: grouping.range.endNumber! },
            step: { kind: "number", value: grouping.range.interval! },
          });
          continue;
        }
        if (grouping.range) {
          const level: PivotDateGroupingLevel = grouping.range.groupBy === "years"
            ? "year"
            : grouping.range.groupBy === "quarters"
              ? "quarter"
              : grouping.range.groupBy === "months" ? "month" : "day";
          const levels = dateLevelsByFieldId.get(baseFieldId) ?? [];
          levels.push(level);
          dateLevelsByFieldId.set(baseFieldId, levels);
          continue;
        }

        const baseField = cache.fields[baseFieldIndex];
        const mapping = grouping.discreteItemIndexes;
        if (!baseField || !mapping) {
          groupingUnsupported = true;
          break;
        }
        const itemsByGroupIndex = new Map<number, CellValue[]>();
        mapping.forEach((groupItemIndex, baseItemIndex) => {
          const item = baseField.sharedItems[baseItemIndex];
          if (!item) return;
          const items = itemsByGroupIndex.get(groupItemIndex) ?? [];
          items.push(coreValueToCellValue(
            item.value,
            warnings,
            sourceSheet.name,
            source.dateSystem,
            false,
          ));
          itemsByGroupIndex.set(groupItemIndex, items);
        });
        const groups = [...itemsByGroupIndex]
          .filter(([, items]) => items.length >= 2)
          .map(([groupItemIndex, items], groupIndex) => {
            const nameValue = coreValueToCellValue(
              grouping.groupItems[groupItemIndex]?.value,
              warnings,
              sourceSheet.name,
              source.dateSystem,
              false,
            );
            return typeof nameValue === "string" && nameValue.trim()
              ? {
                  id: `xlsx-pivot-table-${sheetIndex + 1}-${pivotIndex + 1}:manual-group:${groupIndex + 1}`,
                  name: nameValue,
                  items,
                }
              : null;
          });
        if (groups.length === 0 || groups.some((group) => group === null)) {
          groupingUnsupported = true;
          break;
        }
        manualGroupings.push({
          fieldId: baseFieldId,
          fieldName: field.name,
          groups: groups.filter((group) => group !== null),
        });
      }
      const dateGroupings = [...dateLevelsByFieldId].map(([fieldId, levels]) => ({
        fieldId,
        levels,
      }));
      if (
        dateGroupings.some((rule) => !isSupportedPivotDateGroupingLevels(rule.levels))
        || new Set([
          ...dateGroupings.map((rule) => rule.fieldId),
          ...numericGroupings.map((rule) => rule.fieldId),
          ...manualGroupings.map((rule) => rule.fieldId),
        ]).size !== dateGroupings.length + numericGroupings.length + manualGroupings.length
      ) groupingUnsupported = true;

      const collapseAxisFields = (indexes: readonly number[]): string[] => {
        const result: string[] = [];
        for (const index of indexes) {
          const fieldId = fieldIdAt(pivot, fieldIds, index);
          if (result[result.length - 1] !== fieldId) result.push(fieldId);
        }
        if (new Set(result).size !== result.length) groupingUnsupported = true;
        return result;
      };
      const rowFieldIds = collapseAxisFields(pivot.rowFieldIndexes);
      const columnFieldIds = collapseAxisFields(pivot.columnFieldIndexes);
      if (groupingUnsupported) {
        warnings.add(
          "pivot-tables",
          `PivotTable ${JSON.stringify(pivot.name)} uses a grouped-field hierarchy outside the supported date, numeric, and manual subset.`,
          sourceSheet.name,
        );
        return;
      }

      const pivotTableId = `xlsx-pivot-table-${sheetIndex + 1}-${pivotIndex + 1}`;
      const measures: PivotMeasure[] = pivot.dataFields.map((dataField, measureIndex) => ({
        id: `${pivotTableId}:measure:${measureIndex + 1}`,
        sourceFieldId: fieldIdAt(pivot, fieldIds, dataField.fieldIndex),
        caption: dataField.name,
        summarizeBy: dataField.aggregation,
        ...(dataField.displayFormat ? { displayFormat: importNumberFormat(dataField.displayFormat, dataField.numberFormatId) } : {}),
        valueCalculation: { kind: dataField.valueCalculation ?? "normal" },
      }));
      if (measures.length === 0) {
        warnings.add(
          "pivot-tables",
          `PivotTable ${JSON.stringify(pivot.name)} has no supported measures and was not imported.`,
          sourceSheet.name,
        );
        return;
      }

      const coreFilters = [
        ...pivot.reportFieldIndexes.map((fieldIndex) => (
          pivot.filters.find((filter) => filter.kind === "report" && filter.fieldIndex === fieldIndex)
          ?? { kind: "report" as const, fieldIndex, mode: "exclude" as const, sharedItemIndexes: [] }
        )),
        ...pivot.filters.filter((filter) => filter.kind !== "report"),
      ];
      const filters: PivotFilter[] = coreFilters.map((filter, filterIndex) => {
        const id = `${pivotTableId}:filter:${filterIndex + 1}`;
        const fieldId = fieldIdAt(pivot, fieldIds, filter.fieldIndex);
        if (filter.kind === "label") {
          return {
            id,
            kind: "label",
            fieldId,
            operator: filter.operator,
            value: filter.value,
          };
        }
        if (filter.kind === "value") {
          const measure = measures[filter.measureIndex];
          if (!measure) {
            throw new XlsxWorkbookFormatError(
              "invalid-file",
              `PivotTable ${JSON.stringify(pivot.name)} value filter references a missing measure.`,
            );
          }
          return {
            id,
            kind: "value",
            fieldId,
            measureId: measure.id,
            operator: filter.operator,
            value: { kind: "number", value: filter.value },
            ...(filter.secondValue !== undefined
              ? { secondValue: { kind: "number" as const, value: filter.secondValue } }
              : {}),
          };
        }
        if (filter.kind === "rank") {
          const measure = measures[filter.measureIndex];
          if (!measure) {
            throw new XlsxWorkbookFormatError(
              "invalid-file",
              `PivotTable ${JSON.stringify(pivot.name)} rank filter references a missing measure.`,
            );
          }
          return {
            id,
            kind: "rank",
            fieldId,
            measureId: measure.id,
            direction: filter.direction,
            count: filter.count,
          };
        }
        const cacheField = cache.fields[filter.fieldIndex];
        if (!cacheField) {
          throw new XlsxWorkbookFormatError(
            "invalid-file",
            `PivotTable ${JSON.stringify(pivot.name)} filter references a missing cache field.`,
          );
        }
        const items = filter.sharedItemIndexes.map((itemIndex) => {
          const item = cacheField.sharedItems[itemIndex];
          if (!item) {
            throw new XlsxWorkbookFormatError(
              "invalid-file",
              `PivotTable ${JSON.stringify(pivot.name)} filter references a missing shared item.`,
            );
          }
          return coreValueToCellValue(
            item.value,
            warnings,
            sourceSheet.name,
            source.dateSystem,
            false,
          );
        });
        return filter.kind === "report"
          ? {
              id,
              kind: "items" as const,
              fieldId,
              mode: filter.mode,
              items,
            }
          : {
              id,
              kind: "axisItems" as const,
              fieldId,
              mode: filter.mode,
              items,
            };
      });

      const {name: styleName, ...style} = pivot.style;
      if (styleName && source.customTableStyles?.some(item => item.name === styleName)) {
        const recognized = recognizeFixedPivotStyle(source, styleName);
        if (recognized === undefined) {
          style.styleId = styleName.startsWith("PivotStyleMedium") ? "mediumGreen" : "lightGreen";
          warnings.add("pivot-tables", "An Excel PivotTable style was approximated with a supported-model style preset.", sourceSheet.name);
        } else style.styleId = recognized;
      }
      const definition = createPersistedPivotDefinition({
        rowFieldIds,
        columnFieldIds,
        filters,
        measures,
        grandTotalMode: pivot.grandTotalMode,
        subtotals: [...new Set(pivot.subtotalFieldIndexes.map((index) => (
          fieldIdAt(pivot, fieldIds, index)
        )))].map((fieldId) => ({ fieldId, mode: "automatic" as const })),
        reportLayout: pivot.reportLayout,
        repeatItemLabels: false,
        dateGroupings,
        numericGroupings,
        manualGroupings,
        showItemsWithNoDataFieldIds: [...new Set(pivot.showItemsWithNoDataFieldIndexes.map((index) => (
          fieldIdAt(pivot, fieldIds, index)
        )))],
        sort: [...new Map(pivot.sort.map((rule) => [
          fieldIdAt(pivot, fieldIds, rule.fieldIndex),
          {
            fieldId: fieldIdAt(pivot, fieldIds, rule.fieldIndex),
            direction: rule.direction,
            by: rule.by.kind === "value"
              ? {
                  kind: "value" as const,
                  measureId: measures[rule.by.measureIndex]!.id,
                }
              : { kind: "label" as const },
          },
        ])).values()],
        style,
      });
      pivotTables[pivotTableId] = {
        id: pivotTableId,
        name: pivot.name,
        sourceId,
        sheetId,
        anchor: { ...pivot.location.start },
        definition,
        resultRevision: 1,
      };

      for (const key of Object.keys(sheet.cells)) {
        const cell = parseKey(key);
        if (
          cell.row >= pivot.location.start.row
          && cell.row <= pivot.location.end.row
          && cell.col >= pivot.location.start.col
          && cell.col <= pivot.location.end.col
        ) delete sheet.cells[key];
      }
      for (const [key, merge] of Object.entries(sheet.merges)) {
        if (
          merge.start.row <= pivot.location.end.row
          && merge.end.row >= pivot.location.start.row
          && merge.start.col <= pivot.location.end.col
          && merge.end.col >= pivot.location.start.col
        ) delete sheet.merges[key];
      }
    });
  });
  const usedSourceIds = new Set(
    Object.values(pivotTables).map((pivotTable) => pivotTable.sourceId),
  );
  for (const sourceId of Object.keys(pivotSources)) {
    if (!usedSourceIds.has(sourceId)) delete pivotSources[sourceId];
  }
  return { pivotSources, pivotTables };
}


export interface CorePivotMaterializedCell {
  row: number;
  col: number;
  value: CellValue;
  displayFormat?: string;
}


interface CorePivotExportProjection {
  pivotCaches: XlsxCorePivotCacheRecord[];
  pivotTablesBySheet: Map<string, XlsxCorePivotTableRecord[]>;
  materializedCellsBySheet: Map<string, CorePivotMaterializedCell[]>;
  preparedById: Map<string, PreparedPivotExport>;
}


type ExportResolvedPivotSource = ResolvedPivotSource<PivotSource | PivotRegionSource>;
/** Already-calculated report data supplied by a validated runtime document. */
export interface XlsxPivotExportCapture {
  source: ExportResolvedPivotSource;
  definition: NormalizedPivotDefinition;
  result: PivotResult;
  layout: PivotTabularLayout;
  locale: string;
}

export interface PreparedPivotExport {
  id: string;
  pivotTable: {
    id: string;
    name: string;
    sourceId: string;
    sheetId: string;
    anchor: {row: number; col: number};
    definition: NormalizedPivotDefinition;
  };
  resolvedSource: ExportResolvedPivotSource;
  effectiveFields: ResolvedPivotSource["fields"];
  effectiveRecords: ResolvedPivotSource["records"];
  effectiveDefinition: NormalizedPivotDefinition;
  cacheKey: string;
  layout: PivotTabularLayout;
  result: PivotResult;
  semanticExportSupported: boolean;
}


const CORE_PIVOT_NUMBER_FORMATS = new Set([
  "General",
  "0",
  "0.00",
  "#,##0",
  "#,##0.00",
  "0%",
  "0.00%",
  "0.00E+00",
  "# ?/?",
  "# ??/??",
  "h:mm",
  "h:mm:ss",
  "@",
]);


export function pivotCoreValue(value: CellValue | undefined): XlsxCoreCellValue | undefined {
  return cellValueToCore(value ?? null);
}


function pivotCoreValueKey(value: XlsxCoreCellValue | undefined): string {
  return value ? `${value.kind}:${JSON.stringify(value.value)}` : "blank";
}


function pivotGroupingCacheKey(
  sourceId: string,
  definition: NormalizedPivotDefinition,
): string {
  return `${sourceId}\u0000${JSON.stringify({
    date: definition.dateGroupings,
    numeric: definition.numericGroupings,
    manual: definition.manualGroupings.map((rule) => ({
      fieldId: rule.fieldId,
      fieldName: rule.fieldName,
      groups: rule.groups.map((group) => ({
        id: group.id,
        name: group.name,
        items: group.items.map((item) => pivotCoreValueKey(pivotCoreValue(item))),
      })),
    })),
  })}`;
}


function isSemanticPivotExportSupported(
  definition: NormalizedPivotDefinition,
  resolvedSource: ExportResolvedPivotSource,
): boolean {
  const sourceFieldIds = new Set(resolvedSource.fields.map((field) => field.id));
  const rowFieldIds = new Set(definition.rowFieldIds);
  const columnFieldIds = new Set(definition.columnFieldIds);
  const axisFieldIds = new Set([...rowFieldIds, ...columnFieldIds]);
  const measureIds = new Set(definition.measures.map((measure) => measure.id));
  const groupedFieldIds = new Set([
    ...definition.dateGroupings.map((rule) => rule.fieldId),
    ...definition.numericGroupings.map((rule) => rule.fieldId),
    ...definition.manualGroupings.map((rule) => rule.fieldId),
  ]);
  return definition.measures.length > 0
    && definition.collapsedRowMemberIds.length === 0
    && definition.collapsedColumnMemberIds.length === 0
    && definition.dateGroupings.every((rule) => (
      axisFieldIds.has(rule.fieldId)
      && isSupportedPivotDateGroupingLevels(rule.levels)
    ))
    && definition.numericGroupings.every((rule) => axisFieldIds.has(rule.fieldId))
    && definition.manualGroupings.every((rule) => axisFieldIds.has(rule.fieldId))
    && definition.rowFieldIds.every((fieldId) => sourceFieldIds.has(fieldId))
    && definition.columnFieldIds.every((fieldId) => (
      sourceFieldIds.has(fieldId) && !rowFieldIds.has(fieldId)
    ))
    && definition.measures.every((measure) => (
      sourceFieldIds.has(measure.sourceFieldId)
      && (
        !measure.valueCalculation
        || measure.valueCalculation.kind === "normal"
        || measure.valueCalculation.kind === "percentOfGrandTotal"
        || measure.valueCalculation.kind === "percentOfRowTotal"
        || measure.valueCalculation.kind === "percentOfColumnTotal"
      )
    ))
    && definition.filters.every((filter) => (
      sourceFieldIds.has(filter.fieldId)
      && (
        (filter.kind === "items" && !axisFieldIds.has(filter.fieldId))
        || (
          filter.kind === "axisItems"
          && axisFieldIds.has(filter.fieldId)
          && !groupedFieldIds.has(filter.fieldId)
        )
        || (filter.kind === "label" && axisFieldIds.has(filter.fieldId))
        || (
          (filter.kind === "value" || filter.kind === "rank")
          && axisFieldIds.has(filter.fieldId)
          && measureIds.has(filter.measureId)
        )
      )
    ))
    && definition.subtotals.every((subtotal) => axisFieldIds.has(subtotal.fieldId))
    && definition.showItemsWithNoDataFieldIds.every((fieldId) => axisFieldIds.has(fieldId))
    && definition.sort.every((sort) => (
      axisFieldIds.has(sort.fieldId)
      && (sort.by.kind === "label" || measureIds.has(sort.by.measureId))
    ));
}


export function statePivotsToCore(
  state: XlsxBridgeDocument,
  warnings: WarningBag,
  captures?: ReadonlyMap<string, XlsxPivotExportCapture>,
): CorePivotExportProjection {
  const materializedCellsBySheet = new Map<string, CorePivotMaterializedCell[]>();
  const pivotTablesBySheet = new Map<string, XlsxCorePivotTableRecord[]>();
  const prepared: PreparedPivotExport[] = [];
  const retainedCacheKeys = new Map<string, string>();
  const resolvedSources = new Map<string, ResolvedPivotSource | null>();
  const sheetIndexById = new Map(state.sheetOrder.map((sheetId, index) => [sheetId, index]));
  const grid = {
    rows: Math.max(
      DEFAULT_ROWS,
      state.config?.rows ?? 0,
      ...Object.values(state.sheets).map((sheet) => sheet.gridRows ?? 0),
    ),
    cols: Math.max(
      DEFAULT_COLS,
      state.config?.cols ?? 0,
      ...Object.values(state.sheets).map((sheet) => sheet.gridCols ?? 0),
    ),
  };
  const resolveSource = (sourceId: string): ResolvedPivotSource | null => {
    if (resolvedSources.has(sourceId)) return resolvedSources.get(sourceId) ?? null;
    const source = state.pivotSources?.[sourceId];
    if (!source) {
      resolvedSources.set(sourceId, null);
      return null;
    }
    try {
      const resolved = resolvePivotSource(source, {
        grid,
        hasSheet: (sheetId) => !!state.sheets[sheetId],
        getTable: (tableId) => state.tables?.[tableId],
        getCellData: (sheetId, row, col) => state.sheets[sheetId]?.cells[cellKey(row, col)],
      });
      resolvedSources.set(sourceId, resolved);
      return resolved;
    } catch {
      resolvedSources.set(sourceId, null);
      return null;
    }
  };
  const orderedPivotTables = Object.entries(state.pivotTables ?? {})
    .map(([id, persisted]) => {
      if (persisted.definition.schemaVersion !== PIVOT_DEFINITION_SCHEMA_VERSION) {
        throw new Error(`Unsupported persisted PivotDefinition schema version: ${String(persisted.definition.schemaVersion)}.`);
      }
      return {id, pivotTable: {
        id: persisted.id, name: persisted.name, sourceId: persisted.sourceId, sheetId: persisted.sheetId,
        anchor: {...persisted.anchor}, definition: normalizePivotDefinition(persisted.definition),
      }};
    })
    .sort((left, right) => (
      (sheetIndexById.get(left.pivotTable.sheetId) ?? Number.MAX_SAFE_INTEGER)
      - (sheetIndexById.get(right.pivotTable.sheetId) ?? Number.MAX_SAFE_INTEGER)
      || left.pivotTable.anchor.row - right.pivotTable.anchor.row
      || left.pivotTable.anchor.col - right.pivotTable.anchor.col
      || left.id.localeCompare(right.id)
    ));
  for (const candidate of orderedPivotTables) {
    const destinationSheet = state.sheets[candidate.pivotTable.sheetId];
    const capture = captures?.get(candidate.id);
    if (captures && !capture) throw new XlsxWorkbookFormatError("invalid-file", `Missing retained Pivot export data for ${candidate.id}.`);
    const resolvedSource = capture?.source ?? resolveSource(candidate.pivotTable.sourceId);
    if (capture) candidate.pivotTable.definition = capture.definition;
    if (!destinationSheet || !resolvedSource) {
      warnings.add(
        "pivot-tables",
        `PivotTable ${JSON.stringify(candidate.pivotTable.name)} has a missing or invalid source and was not exported.`,
        destinationSheet?.name,
      );
      continue;
    }
    let layout: PivotTabularLayout;
    let result: PivotResult;
    let effectiveFields: ResolvedPivotSource["fields"];
    let effectiveRecords: ResolvedPivotSource["records"];
    let effectiveDefinition: NormalizedPivotDefinition;
    try {
      result = capture?.result ?? computePivotResult({
        fields: resolvedSource.fields,
        records: resolvedSource.records,
        definition: candidate.pivotTable.definition,
        ...(state.locale ? { locale: state.locale } : {}),
      });
      layout = capture?.layout ?? computePivotTabularLayout({
        fields: resolvedSource.fields,
        definition: candidate.pivotTable.definition,
        result,
      });
      let grouped = materializePivotDateGroupings(
        resolvedSource,
        candidate.pivotTable.definition,
        numberBackend,
        capture?.locale ?? state.locale,
      );
      grouped = materializePivotNumericGroupings(
        grouped,
        grouped.definition,
        numberBackend,
      );
      grouped = materializePivotManualGroupings(
        grouped,
        grouped.definition,
        numberBackend,
      );
      effectiveFields = grouped.fields;
      effectiveRecords = grouped.records;
      effectiveDefinition = grouped.definition;
    } catch {
      warnings.add(
        "pivot-tables",
        `PivotTable ${JSON.stringify(candidate.pivotTable.name)} could not be recomputed for export.`,
        destinationSheet.name,
      );
      continue;
    }
    const endRow = candidate.pivotTable.anchor.row + layout.height - 1;
    const endCol = candidate.pivotTable.anchor.col + layout.width - 1;
    if (
      candidate.pivotTable.anchor.row < 0
      || candidate.pivotTable.anchor.col < 0
      || endRow >= MAX_XLSX_ROWS
      || endCol >= MAX_XLSX_COLUMNS
    ) {
      warnings.add(
        "pivot-tables",
        `PivotTable ${JSON.stringify(candidate.pivotTable.name)} is outside the XLSX grid and was not exported.`,
        destinationSheet.name,
      );
      continue;
    }
    const materialized = materializedCellsBySheet.get(candidate.pivotTable.sheetId) ?? [];
    for (const cell of layout.cells) {
      if (cell.value === null && !cell.displayFormat) continue;
      materialized.push({
        row: candidate.pivotTable.anchor.row + cell.offset.row,
        col: candidate.pivotTable.anchor.col + cell.offset.col,
        value: cell.value,
        ...(cell.displayFormat ? { displayFormat: cell.displayFormat } : {}),
      });
    }
    materializedCellsBySheet.set(candidate.pivotTable.sheetId, materialized);
    const semanticExportSupported = resolvedSource.source.kind !== "region"
      && (resolvedSource.source.kind === "range" ? sheetIndexById.has(resolvedSource.source.sheetId) : !!state.tables?.[resolvedSource.source.tableId])
      && isSemanticPivotExportSupported(
      candidate.pivotTable.definition,
      resolvedSource,
    );
    if (!semanticExportSupported) {
      warnings.add(
        "pivot-tables",
        `PivotTable ${JSON.stringify(candidate.pivotTable.name)} uses semantics outside the supported export subset and was exported as materialized cells.`,
        destinationSheet.name,
      );
    } else if (candidate.pivotTable.definition.repeatItemLabels) {
      warnings.add(
        "pivot-tables",
        "Repeated PivotTable item labels are materialized but normalize to Excel's default label layout in the semantic definition.",
        destinationSheet.name,
      );
    }
    let cacheKey = pivotGroupingCacheKey(candidate.pivotTable.sourceId, candidate.pivotTable.definition);
    if (capture) {
      // Sharing is based on the retained cache inputs, not report identity or
      // current worksheet values. Grouping output also includes locale effects.
      const source = resolvedSource.source;
      const location = source.kind === "range" ? [source.kind, source.sheetId, source.range.start.row, source.range.start.col, source.range.end.row, source.range.end.col]
        : source.kind === "table" ? [source.kind, source.tableId] : source;
      const records = (fields: ResolvedPivotSource["fields"], rows: ResolvedPivotSource["records"]) =>
        rows.map(row => fields.map(field => pivotCoreValueKey(pivotCoreValue(row[field.id]))));
      const signature = JSON.stringify([cacheKey, location, resolvedSource.fields, records(resolvedSource.fields, resolvedSource.records),
        effectiveFields, records(effectiveFields, effectiveRecords)]);
      let retainedKey = retainedCacheKeys.get(signature);
      if (retainedKey === undefined) {
        retainedKey = `retained:${retainedCacheKeys.size}`;
        retainedCacheKeys.set(signature, retainedKey);
      }
      cacheKey = retainedKey;
    }
    prepared.push({
      ...candidate,
      resolvedSource,
      effectiveFields,
      effectiveRecords,
      effectiveDefinition,
      cacheKey,
      layout,
      result,
      semanticExportSupported,
    });
  }

  const supportedCacheKeys = [...new Set(
    prepared
      .filter((candidate) => candidate.semanticExportSupported)
      .map((candidate) => candidate.cacheKey),
  )].sort();
  const cacheByKey = new Map<string, {
    cache: XlsxCorePivotCacheRecord;
    fieldIndexById: Map<string, number>;
    sharedItemIndexByField: readonly ReadonlyMap<string, number>[];
  }>();
  const pivotCaches = supportedCacheKeys.map((cacheKey, cacheIndex) => {
    const representative = prepared.find((candidate) => (
      candidate.semanticExportSupported && candidate.cacheKey === cacheKey
    ))!;
    const source = representative.resolvedSource.source;
    if (source.kind === "region") throw new XlsxWorkbookFormatError("invalid-file", "Disjoint Pivot sources cannot form an XLSX cache.");
    const connected = prepared.filter((candidate) => (
      candidate.semanticExportSupported && candidate.cacheKey === cacheKey
    ));
    const extraItemsByField = new Map<string, CellValue[]>();
    for (const candidate of connected) {
      for (const filter of candidate.effectiveDefinition.filters) {
        if (filter.kind !== "items" && filter.kind !== "axisItems") continue;
        const extras = extraItemsByField.get(filter.fieldId) ?? [];
        extras.push(...filter.items);
        extraItemsByField.set(filter.fieldId, extras);
      }
    }
    const resolved = representative.resolvedSource;
    const effectiveFields = representative.effectiveFields;
    const effectiveRecords = representative.effectiveRecords;
    const fieldIndexById = new Map(effectiveFields.map((field, index) => [field.id, index]));
    const coreValueForField = (
      field: ResolvedPivotSource["fields"][number],
      value: CellValue | undefined,
    ): XlsxCoreCellValue | undefined => {
      let normalized = value;
      if (field.dateGrouping) {
        normalized = getPivotDateGroupingMemberDisplayValue(field, value ?? null);
      }
      if (field.manualGrouping) {
        const groupId = getPivotManualGroupingMemberId(value ?? null);
        const group = groupId
          ? field.manualGrouping.groups.find((candidate) => candidate.id === groupId)
          : undefined;
        if (group) normalized = group.name;
      }
      if (
        (field.kind === "date" || field.kind === "date-time")
        && normalized
        && typeof normalized === "object"
        && "kind" in normalized
        && normalized.kind === "number"
      ) {
        return { kind: "date", value: serialToIso(numericToApproxNumber(normalized)) };
      }
      return pivotCoreValue(normalized);
    };
    const sharedItemIndexByField: Array<Map<string, number>> = [];
    const fields: XlsxCorePivotCacheRecord["fields"][number][] = [];
    for (const [effectiveFieldIndex, field] of effectiveFields.entries()) {
      const byKey = new Map<string, number>();
      const sharedItems: Array<{ value?: XlsxCoreCellValue }> = [];
      const add = (value: CellValue | undefined) => {
        const core = coreValueForField(field, value);
        const key = pivotCoreValueKey(core);
        if (byKey.has(key)) return;
        byKey.set(key, sharedItems.length);
        sharedItems.push(core ? { value: core } : {});
      };
      for (const record of effectiveRecords) add(record[field.id]);
      for (const value of extraItemsByField.get(field.id) ?? []) add(value);
      sharedItemIndexByField.push(byKey);
      const generated = effectiveFieldIndex >= resolved.fields.length;
      let grouping: XlsxCorePivotCacheRecord["fields"][number]["grouping"];
      if (field.dateGrouping) {
        const baseFieldIndex = fieldIndexById.get(field.dateGrouping.sourceFieldId)!;
        const siblingIndexes = effectiveFields.flatMap((candidate, index) => (
          candidate.dateGrouping?.sourceFieldId === field.dateGrouping!.sourceFieldId
            ? [index]
            : []
        ));
        const siblingPosition = siblingIndexes.indexOf(effectiveFieldIndex);
        const sourceValues = resolved.records
          .map((record) => record[field.dateGrouping!.sourceFieldId])
          .filter((value): value is Extract<CellValue, { kind: "number" }> => (
            !!value && typeof value === "object" && "kind" in value && value.kind === "number"
          ))
          .map((value) => numericToApproxNumber(value));
        const groupBy = field.dateGrouping.level === "year"
          ? "years" as const
          : field.dateGrouping.level === "quarter"
            ? "quarters" as const
            : field.dateGrouping.level === "month" ? "months" as const : "days" as const;
        grouping = {
          baseFieldIndex,
          ...(siblingPosition > 0
            ? { parentFieldIndex: siblingIndexes[siblingPosition - 1] }
            : {}),
          range: {
            groupBy,
            autoStart: true,
            autoEnd: true,
            ...(sourceValues.length > 0
              ? {
                  startDate: serialToIso(Math.min(...sourceValues)),
                  endDate: serialToIso(Math.max(...sourceValues)),
                }
              : {}),
            ...(groupBy === "days" ? { interval: 1 } : {}),
          },
          groupItems: sharedItems,
        };
      } else if (field.numericGrouping) {
        grouping = {
          baseFieldIndex: fieldIndexById.get(field.numericGrouping.sourceFieldId)!,
          range: {
            groupBy: "range",
            autoStart: false,
            autoEnd: false,
            startNumber: numericToApproxNumber(field.numericGrouping.start),
            endNumber: numericToApproxNumber(field.numericGrouping.end),
            interval: numericToApproxNumber(field.numericGrouping.step),
          },
          groupItems: sharedItems,
        };
      } else if (field.manualGrouping) {
        const baseFieldIndex = fieldIndexById.get(field.manualGrouping.sourceFieldId)!;
        const baseField = effectiveFields[baseFieldIndex]!;
        const baseSharedItems = fields[baseFieldIndex]!.sharedItems;
        const manualRule = representative.pivotTable.definition.manualGroupings.find((rule) => (
          rule.fieldId === field.manualGrouping!.sourceFieldId
        ))!;
        const groupNameByBaseItemKey = new Map(manualRule.groups.flatMap((group) => (
          group.items.map((item) => [
            pivotCoreValueKey(coreValueForField(baseField, item)),
            group.name,
          ] as const)
        )));
        grouping = {
          baseFieldIndex,
          discreteItemIndexes: baseSharedItems.map((item) => {
            const itemKey = pivotCoreValueKey(item.value);
            const groupedName = groupNameByBaseItemKey.get(itemKey);
            const targetKey = groupedName === undefined
              ? itemKey
              : pivotCoreValueKey({ kind: "string", value: groupedName });
            const targetIndex = byKey.get(targetKey);
            if (targetIndex === undefined) {
              throw new XlsxWorkbookFormatError(
                "invalid-file",
                "A manual PivotTable grouping item is missing from its grouped cache field.",
              );
            }
            return targetIndex;
          }),
          groupItems: sharedItems,
        };
      }
      fields.push({
        name: field.name,
        ...(generated ? { databaseField: false } : {}),
        sharedItems,
        ...(grouping ? { grouping } : {}),
      });
      if (generated && grouping?.baseFieldIndex !== undefined) {
        const baseField = fields[grouping.baseFieldIndex]!;
        fields[grouping.baseFieldIndex] = {
          ...baseField,
          grouping: {
            parentFieldIndex: effectiveFieldIndex,
            groupItems: [],
          },
        };
      }
    }
    const cache: XlsxCorePivotCacheRecord = {
      cacheId: cacheIndex + 1,
      source: source.kind === "range"
        ? {
            kind: "range",
            sheetIndex: sheetIndexById.get(source.sheetId)!,
            range: { start: { ...source.range.start }, end: { ...source.range.end } },
          }
        : {
            kind: "table",
            tableName: state.tables?.[source.tableId]?.name ?? "",
          },
      fields,
      refreshOnLoad: !captures?.has(representative.id),
      records: resolved.records.map((record) => (
        resolved.fields.map((field) => coreValueForField(field, record[field.id]))
      )),
    };
    cacheByKey.set(cacheKey, {
      cache,
      fieldIndexById,
      sharedItemIndexByField,
    });
    return cache;
  });

  for (const candidate of prepared) {
    if (!candidate.semanticExportSupported) continue;
    const projection = cacheByKey.get(candidate.cacheKey)!;
    const definition = candidate.effectiveDefinition;
    const measureIndexById = new Map(
      definition.measures.map((measure, index) => [measure.id, index]),
    );
    const fieldIndex = (fieldId: string): number => {
      const index = projection.fieldIndexById.get(fieldId);
      if (index === undefined) {
        throw new XlsxWorkbookFormatError("invalid-file", "A PivotTable field is missing from its source.");
      }
      return index;
    };
    const filters = definition.filters.map((filter) => {
      const index = fieldIndex(filter.fieldId);
      if (filter.kind === "label") {
        return {
          kind: "label" as const,
          fieldIndex: index,
          operator: filter.operator,
          value: filter.value,
        };
      }
      if (filter.kind === "value" || filter.kind === "rank") {
        const measureIndex = measureIndexById.get(filter.measureId);
        if (measureIndex === undefined) {
          throw new XlsxWorkbookFormatError(
            "invalid-file",
            "A PivotTable filter references a missing measure.",
          );
        }
        return filter.kind === "value"
          ? {
              kind: "value" as const,
              fieldIndex: index,
              measureIndex,
              operator: filter.operator,
              value: numericToApproxNumber(filter.value),
              ...(filter.secondValue !== undefined
                ? { secondValue: numericToApproxNumber(filter.secondValue) }
                : {}),
            }
          : {
              kind: "rank" as const,
              fieldIndex: index,
              measureIndex,
              direction: filter.direction,
              count: filter.count,
            };
      }
      if (filter.kind !== "items" && filter.kind !== "axisItems") {
        throw new XlsxWorkbookFormatError("invalid-file", "An unsupported PivotTable filter reached export.");
      }
      const sharedItems = projection.sharedItemIndexByField[index]!;
      return {
        kind: filter.kind === "items" ? "report" as const : "axis" as const,
        fieldIndex: index,
        mode: filter.mode,
        sharedItemIndexes: filter.items.map((item) => {
          const sharedIndex = sharedItems.get(pivotCoreValueKey(pivotCoreValue(item)));
          if (sharedIndex === undefined) {
            throw new XlsxWorkbookFormatError("invalid-file", "A PivotTable filter item is missing from its cache.");
          }
          return sharedIndex;
        }),
      };
    });
    const sheetPivotTables = pivotTablesBySheet.get(candidate.pivotTable.sheetId) ?? [];
    sheetPivotTables.push({
      name: candidate.pivotTable.name,
      cacheId: projection.cache.cacheId,
      fieldCount: candidate.effectiveFields.length,
      dataFieldCount: definition.measures.length,
      location: {
        start: { ...candidate.pivotTable.anchor },
        end: {
          row: candidate.pivotTable.anchor.row + candidate.layout.height - 1,
          col: candidate.pivotTable.anchor.col + candidate.layout.width - 1,
        },
      },
      rowFieldIndexes: definition.rowFieldIds.map(fieldIndex),
      columnFieldIndexes: definition.columnFieldIds.map(fieldIndex),
      reportFieldIndexes: definition.filters
        .filter((filter) => filter.kind === "items")
        .map((filter) => fieldIndex(filter.fieldId)),
      filters,
      dataFields: definition.measures.map((measure) => {
        const numberFormat = exportNumberFormat(measure.displayFormat);
        const displayFormat = numberFormat.numberFormatId !== undefined
          || (measure.displayFormat && CORE_PIVOT_NUMBER_FORMATS.has(measure.displayFormat))
          ? numberFormat.numberFormat
          : undefined;
        if (measure.displayFormat && !displayFormat) {
          warnings.add(
            "pivot-tables",
            "A custom PivotTable measure format is preserved in materialized cells but uses General in the semantic definition.",
            state.sheets[candidate.pivotTable.sheetId]?.name,
          );
        }
        return {
          fieldIndex: fieldIndex(measure.sourceFieldId),
          name: measure.caption,
          aggregation: measure.summarizeBy,
          ...(displayFormat ? { displayFormat, ...(numberFormat.numberFormatId !== undefined ? {numberFormatId: numberFormat.numberFormatId} : {}) } : {}),
          valueCalculation: measure.valueCalculation?.kind === "percentOfGrandTotal"
            ? "percentOfGrandTotal"
            : measure.valueCalculation?.kind === "percentOfRowTotal"
              ? "percentOfRowTotal"
              : measure.valueCalculation?.kind === "percentOfColumnTotal"
                ? "percentOfColumnTotal"
                : "normal",
        };
      }),
      grandTotalMode: definition.grandTotalMode,
      subtotalFieldIndexes: definition.subtotals
        .filter((subtotal) => subtotal.mode === "automatic")
        .map((subtotal) => fieldIndex(subtotal.fieldId)),
      reportLayout: definition.reportLayout,
      showItemsWithNoDataFieldIndexes: definition.showItemsWithNoDataFieldIds.map(fieldIndex),
      sort: definition.sort.map((sort) => ({
        fieldIndex: fieldIndex(sort.fieldId),
        direction: sort.direction,
        by: sort.by.kind === "value"
          ? {
              kind: "value" as const,
              measureIndex: measureIndexById.get(sort.by.measureId)!,
            }
          : { kind: "label" as const },
      })),
      style: { ...definition.style, name: fixedPivotStyleName(definition.style.styleId) },
    });
    pivotTablesBySheet.set(candidate.pivotTable.sheetId, sheetPivotTables);
  }
  return {
    pivotCaches,
    pivotTablesBySheet,
    materializedCellsBySheet,
    preparedById: new Map(prepared.map((candidate) => [candidate.id, candidate])),
  };
}

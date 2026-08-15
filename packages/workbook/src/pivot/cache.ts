import type { CellRange } from "@msheet/core/types";
import type { PivotTableSourceSnapshot } from "./drill-through";
import { clonePivotSource } from "./report";
import type {
  PivotSource,
  PivotSourceId,
  ResolvedPivotSource,
} from "./source";
import { createPivotTableSourceSnapshot } from "./source-snapshot";
import { clonePivotCellValue } from "./value";

/**
 * Runtime-only cache of one resolved local PivotSource revision.
 *
 * The durable source descriptor owns identity, revision, and refresh policy.
 * This cache owns the raw schema and records consumed by every PivotTable on
 * that source revision. Report definitions, grouping, filters, and layouts
 * remain independently owned by each PivotTable.
 */
export interface PivotSourceCacheState {
  sourceId: PivotSourceId;
  sourceRevision: number;
  resolvedSource: ResolvedPivotSource;
  sourceSnapshot: PivotTableSourceSnapshot;
}

export function createPivotSourceCacheState(
  resolvedSource: ResolvedPivotSource,
): PivotSourceCacheState {
  const cachedSource = cloneResolvedPivotSource(resolvedSource);
  return {
    sourceId: cachedSource.source.id,
    sourceRevision: cachedSource.source.revision,
    resolvedSource: cachedSource,
    sourceSnapshot: createPivotTableSourceSnapshot(cachedSource),
  };
}

export function isPivotSourceCacheCurrent(
  cache: PivotSourceCacheState,
  source: PivotSource,
): boolean {
  return cache.sourceId === source.id
    && cache.sourceRevision === source.revision
    && haveSamePivotSourceBinding(cache.resolvedSource.source, source);
}

function cloneResolvedPivotSource(
  source: ResolvedPivotSource,
): ResolvedPivotSource {
  return {
    source: clonePivotSource(source.source),
    sheetId: source.sheetId,
    fields: source.fields.map((field) => ({ ...field })),
    records: source.records.map((record) => Object.fromEntries(
      Object.entries(record).map(([fieldId, value]) => [
        fieldId,
        value === undefined ? undefined : clonePivotCellValue(value),
      ]),
    )),
    sourceRows: [...source.sourceRows],
    headerRow: source.headerRow,
    dataRange: cloneRange(source.dataRange),
  };
}

function haveSamePivotSourceBinding(
  left: PivotSource,
  right: PivotSource,
): boolean {
  return JSON.stringify(normalizePivotSourceBinding(left))
    === JSON.stringify(normalizePivotSourceBinding(right));
}

function normalizePivotSourceBinding(source: PivotSource): object {
  if (source.kind === "range") {
    return {
      kind: source.kind,
      id: source.id,
      sheetId: source.sheetId,
      range: {
        start: { ...source.range.start },
        end: { ...source.range.end },
      },
      fieldIds: [...source.fieldIds],
    };
  }
  return {
    kind: source.kind,
    id: source.id,
    tableId: source.tableId,
  };
}

function cloneRange(range: CellRange | null): CellRange | null {
  return range
    ? {
        start: { ...range.start },
        end: { ...range.end },
      }
    : null;
}

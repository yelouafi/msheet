import { doBoundsIntersect, normalizeBounds } from "@msheet/core/bounds";
import type { CellRange } from "@msheet/core/types";
import { getSpreadsheetTableBounds } from "@msheet/core/tables";
import type { SpreadsheetDocumentState } from "../document-state";
import type { PivotTableSourceSnapshot } from "./drill-through";
import {
  clonePivotSource,
  cloneSpreadsheetPivotTable,
  type PivotTableResultState,
  type SpreadsheetPivotTable,
} from "./report";
import type {
  PivotSource,
  PivotSourceId,
  ResolvedPivotSource,
} from "./source";
import {
  createPivotTableSourceSnapshot,
  haveSamePivotTableSourceSnapshot,
} from "./source-snapshot";

export interface PivotSourceDirtiness {
  all?: boolean;
  cellKeys?: ReadonlySet<string>;
  ranges?: readonly {
    sheetId: string;
    range: CellRange;
  }[];
  tableIds?: ReadonlySet<string>;
}

export interface PivotRefreshSourcePlan {
  nextSources: Map<PivotSourceId, PivotSource>;
  pivotTables: SpreadsheetPivotTable[];
  resolvedSources: Map<PivotSourceId, ResolvedPivotSource>;
  sourceSnapshots: Map<PivotSourceId, PivotTableSourceSnapshot>;
}

export type PivotRefreshSourcePlanResult =
  | { ok: true; plan: PivotRefreshSourcePlan }
  | {
      ok: false;
      sourceId: PivotSourceId;
      pivotTableIds: readonly string[];
      cause: unknown;
    };

interface PivotRefreshPlannerContext {
  document: SpreadsheetDocumentState;
  resultStates: ReadonlyMap<string, PivotTableResultState>;
  sourceSnapshots: ReadonlyMap<string, PivotTableSourceSnapshot>;
  resolveSource(source: PivotSource): ResolvedPivotSource;
}

export function getRefreshOrderedPivotTables(
  document: SpreadsheetDocumentState,
): SpreadsheetPivotTable[] {
  const sheetOrder = new Map(
    document.sheetOrder.map((sheetId, index) => [sheetId, index]),
  );
  return Object.values(document.pivotTables).sort((left, right) => (
    (sheetOrder.get(left.sheetId) ?? Number.MAX_SAFE_INTEGER)
      - (sheetOrder.get(right.sheetId) ?? Number.MAX_SAFE_INTEGER)
    || left.anchor.row - right.anchor.row
    || left.anchor.col - right.anchor.col
    || left.id.localeCompare(right.id)
  ));
}

export function getAutomaticPivotRefreshSourceIds(
  context: PivotRefreshPlannerContext,
): Set<PivotSourceId> {
  const sourceIds = new Set<PivotSourceId>();
  const pivotTables = getRefreshOrderedPivotTables(context.document);
  for (const source of Object.values(context.document.pivotSources)) {
    if (source.refreshPolicy !== "onSourceChange") continue;
    const dependentPivotTables = pivotTables.filter(
      (candidate) => candidate.sourceId === source.id,
    );
    if (dependentPivotTables.length === 0) continue;
    try {
      const currentSnapshot = createPivotTableSourceSnapshot(
        context.resolveSource(source),
      );
      if (dependentPivotTables.some((pivotTable) => {
        const previousSnapshot = context.sourceSnapshots.get(pivotTable.id);
        const resultState = context.resultStates.get(pivotTable.id);
        return !previousSnapshot
          || resultState?.sourceRevision !== source.revision
          || !haveSamePivotTableSourceSnapshot(
            currentSnapshot,
            previousSnapshot,
          );
      })) {
        sourceIds.add(source.id);
      }
    } catch {
      sourceIds.add(source.id);
    }
  }
  return sourceIds;
}

export function getDirtyAutomaticPivotRefreshSourceIds(
  document: SpreadsheetDocumentState,
  dirtiness: PivotSourceDirtiness,
): Set<PivotSourceId> {
  return new Set(
    Object.values(document.pivotSources)
      .filter((source) => (
        source.refreshPolicy === "onSourceChange"
        && pivotSourceDependsOnDirtiness(document, source, dirtiness)
      ))
      .map((source) => source.id),
  );
}

export function preparePivotRefreshSourcePlan(
  context: PivotRefreshPlannerContext,
  sourceIds: ReadonlySet<PivotSourceId>,
  skipUnchangedSources: boolean,
): PivotRefreshSourcePlanResult {
  const allPivotTables = getRefreshOrderedPivotTables(context.document);
  const nextSources = new Map<PivotSourceId, PivotSource>();
  const resolvedSources = new Map<PivotSourceId, ResolvedPivotSource>();

  for (const sourceId of [...sourceIds].sort()) {
    const source = context.document.pivotSources[sourceId];
    if (!source) continue;
    const dependentPivotTables = allPivotTables.filter(
      (pivotTable) => pivotTable.sourceId === sourceId,
    );
    if (dependentPivotTables.length === 0) continue;
    const nextSource = {
      ...clonePivotSource(source),
      revision: source.revision + 1,
    };
    let resolvedSource: ResolvedPivotSource;
    try {
      resolvedSource = context.resolveSource(nextSource);
    } catch (cause) {
      return {
        ok: false,
        sourceId,
        pivotTableIds: dependentPivotTables.map((pivotTable) => pivotTable.id),
        cause,
      };
    }

    if (skipUnchangedSources) {
      const currentSnapshot = createPivotTableSourceSnapshot(resolvedSource);
      const changed = dependentPivotTables.some((pivotTable) => {
        const previousSnapshot = context.sourceSnapshots.get(pivotTable.id);
        const resultState = context.resultStates.get(pivotTable.id);
        return !previousSnapshot
          || resultState?.sourceRevision !== source.revision
          || !haveSamePivotTableSourceSnapshot(
            currentSnapshot,
            previousSnapshot,
          );
      });
      if (!changed) continue;
    }

    nextSources.set(sourceId, nextSource);
    resolvedSources.set(sourceId, resolvedSource);
  }

  const pivotTables = allPivotTables
    .filter((pivotTable) => nextSources.has(pivotTable.sourceId))
    .map(cloneSpreadsheetPivotTable);
  const sourceSnapshots = new Map(
    [...resolvedSources].map(([sourceId, resolvedSource]) => [
      sourceId,
      createPivotTableSourceSnapshot(resolvedSource),
    ]),
  );
  return {
    ok: true,
    plan: {
      nextSources,
      pivotTables,
      resolvedSources,
      sourceSnapshots,
    },
  };
}

function pivotSourceDependsOnDirtiness(
  document: SpreadsheetDocumentState,
  source: PivotSource,
  dirtiness: PivotSourceDirtiness,
): boolean {
  if (dirtiness.all) return true;
  if (source.kind === "table" && dirtiness.tableIds?.has(source.tableId)) {
    return true;
  }

  const dependency = source.kind === "range"
    ? {
        sheetId: source.sheetId,
        bounds: normalizeBounds(source.range),
      }
    : (() => {
        const table = document.tables[source.tableId];
        return table
          ? {
              sheetId: table.sheetId,
              bounds: getSpreadsheetTableBounds(table),
            }
          : null;
      })();
  if (!dependency) return false;

  for (const dirtyRange of dirtiness.ranges ?? []) {
    if (
      dirtyRange.sheetId === dependency.sheetId
      && doBoundsIntersect(
        dependency.bounds,
        normalizeBounds(dirtyRange.range),
      )
    ) {
      return true;
    }
  }
  const prefix = `${dependency.sheetId}!`;
  for (const key of dirtiness.cellKeys ?? []) {
    if (!key.startsWith(prefix)) continue;
    const [rowText, colText] = key.slice(prefix.length).split(",");
    const row = Number(rowText);
    const col = Number(colText);
    if (
      Number.isInteger(row)
      && Number.isInteger(col)
      && row >= dependency.bounds.topLeft.row
      && row <= dependency.bounds.bottomRight.row
      && col >= dependency.bounds.topLeft.col
      && col <= dependency.bounds.bottomRight.col
    ) {
      return true;
    }
  }
  return false;
}

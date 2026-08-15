import { normalizeBounds } from "@msheet/core/bounds";
import { sheetCellKey } from "@msheet/core/cell-address";
import type {
  PivotGeneratedRegion,
  PivotRefreshError,
  PivotSourceId,
  PivotTableId,
  PivotTableResultState,
  ResolvedPivotSource,
} from "./index";

export interface PivotDependencyPreflightOptions {
  excludeActivePivotTableIds?: ReadonlySet<PivotTableId>;
}

export interface PivotDependencyPreflightInput {
  resolvedSource: ResolvedPivotSource;
  regions: readonly (PivotGeneratedRegion | null)[];
  context: {
    pivotTableId?: PivotTableId;
    sourceId: PivotSourceId;
  };
  resultStates: ReadonlyMap<PivotTableId, PivotTableResultState>;
  formulaGraph: ReadonlyMap<string, ReadonlySet<string>>;
  options?: PivotDependencyPreflightOptions;
}

export function preflightPivotDependencyCycle(
  input: PivotDependencyPreflightInput,
): PivotRefreshError | null {
  const {
    resolvedSource,
    regions,
    context,
    resultStates,
    formulaGraph,
    options = {},
  } = input;
  const generatedCellKeys = new Set<string>();
  const activeRegions = Array.from(resultStates.entries())
    .filter(([pivotTableId]) => (
      !options.excludeActivePivotTableIds?.has(pivotTableId)
    ))
    .map(([, state]) => state.region);
  for (const region of [...activeRegions, ...regions]) {
    if (!region) continue;
    const bounds = normalizeBounds(region.range);
    for (let row = bounds.topLeft.row; row <= bounds.bottomRight.row; row += 1) {
      for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
        generatedCellKeys.add(sheetCellKey(region.sheetId, row, col));
      }
    }
  }
  if (generatedCellKeys.size === 0) return null;

  const sourceRows = new Set(resolvedSource.sourceRows);
  if (
    resolvedSource.source.kind === "range"
    && resolvedSource.headerRow !== null
  ) {
    sourceRows.add(resolvedSource.headerRow);
  }
  for (const row of sourceRows) {
    for (const field of resolvedSource.fields) {
      const sourceCellKey = sheetCellKey(
        resolvedSource.sheetId,
        row,
        field.sourceColumn,
      );
      if (formulaDependsOnAnyCell(
        sourceCellKey,
        generatedCellKeys,
        formulaGraph,
      )) {
        return {
          code: "dependencyCycle",
          message: "PivotTable sources cannot contain formulas that depend on PivotTable output.",
          ...context,
        };
      }
    }
  }
  return null;
}

function formulaDependsOnAnyCell(
  formulaCellKey: string,
  targetCellKeys: ReadonlySet<string>,
  formulaGraph: ReadonlyMap<string, ReadonlySet<string>>,
): boolean {
  if (!formulaGraph.has(formulaCellKey)) return false;
  const pending = [formulaCellKey];
  const visited = new Set<string>();
  while (pending.length > 0) {
    const current = pending.pop()!;
    if (visited.has(current)) continue;
    visited.add(current);
    for (const dependency of formulaGraph.get(current) ?? []) {
      if (targetCellKeys.has(dependency)) return true;
      if (formulaGraph.has(dependency)) {
        pending.push(dependency);
      }
    }
  }
  return false;
}

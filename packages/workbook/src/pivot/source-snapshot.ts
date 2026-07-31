import { clonePivotCellValue } from "./value";
import { clonePivotSource } from "./report";
import type { PivotTableSourceSnapshot } from "./drill-through";
import type { PivotSource, ResolvedPivotSource } from "./source";

/** Creates the immutable source lineage published with a PivotTable result. */
export function createPivotTableSourceSnapshot(
  source: ResolvedPivotSource,
): PivotTableSourceSnapshot {
  return {
    sheetId: source.sheetId,
    fields: source.fields.map((field) => ({ ...field })),
    records: source.records.map((record) => Object.fromEntries(
      Object.entries(record).map(([fieldId, value]) => [
        fieldId,
        value === undefined ? undefined : clonePivotCellValue(value),
      ]),
    )),
    sourceRows: [...source.sourceRows],
  };
}

export function clonePivotTableSourceSnapshot(
  source: PivotTableSourceSnapshot,
): PivotTableSourceSnapshot {
  return {
    sheetId: source.sheetId,
    fields: source.fields.map((field) => ({ ...field })),
    records: source.records.map((record) => Object.fromEntries(
      Object.entries(record).map(([fieldId, value]) => [
        fieldId,
        value === undefined ? undefined : clonePivotCellValue(value),
      ]),
    )),
    sourceRows: [...source.sourceRows],
  };
}

export function haveSamePivotSourceDependencies(
  left: PivotSource,
  right: PivotSource,
): boolean {
  const leftSnapshot = clonePivotSource(left);
  const rightSnapshot = clonePivotSource(right);
  leftSnapshot.revision = 0;
  rightSnapshot.revision = 0;
  return JSON.stringify(leftSnapshot) === JSON.stringify(rightSnapshot);
}

export function haveSameResolvedPivotSourceDependencies(
  left: ResolvedPivotSource,
  right: ResolvedPivotSource,
): boolean {
  return haveSamePivotSourceDependencies(left.source, right.source)
    && JSON.stringify({
      ...left,
      source: undefined,
    }) === JSON.stringify({
      ...right,
      source: undefined,
    });
}

export function haveSamePivotTableSourceSnapshot(
  left: PivotTableSourceSnapshot,
  right: PivotTableSourceSnapshot,
): boolean {
  return JSON.stringify(left) === JSON.stringify(right);
}

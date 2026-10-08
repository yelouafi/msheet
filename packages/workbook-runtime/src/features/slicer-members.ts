import {numberBackend, type NumericBackend} from "@msheet/core/numeric";
import { createPivotCellValueKey, type PivotSourceFieldKind } from "@msheet/pivot";
import { ownData, type Immutable } from "../internal/owned-data";
import { restoreValue, type StoredValue } from "../model/value";
import type { CalculationBudget } from "../model/calculation-limits";

export interface SlicerMemberSnapshot {readonly key: string; readonly value: Immutable<StoredValue>; readonly count: number; readonly selected: boolean}
export interface SlicerMembersSnapshot {
  readonly pivotId: string; readonly fieldName: string; readonly fieldKind: PivotSourceFieldKind;
  readonly displayFormat?: string;
  readonly selectionActive: boolean; readonly members: readonly SlicerMemberSnapshot[];
}

/** Members come from a retained source capture, before report filters. A read
 * never recaptures current cells or refreshes a manually retained report. */
export function readSlicerMembers(input: {
  readonly pivotId: string; readonly field: {readonly id: string; readonly name: string; readonly kind?: PivotSourceFieldKind; readonly displayFormat?: string};
  readonly records: readonly Readonly<Record<string, Immutable<StoredValue> | undefined>>[];
  readonly selectedMemberKeys: readonly string[] | undefined;
}, budget: CalculationBudget, numericBackend: NumericBackend = numberBackend): Immutable<SlicerMembersSnapshot> {
  budget.charge("maxMaterializedCells", input.selectedMemberKeys?.length ?? 0);
  const selected = input.selectedMemberKeys === undefined ? undefined : new Set(input.selectedMemberKeys);
  const members = new Map<string, {key: string; value: Immutable<StoredValue>; count: number; selected: boolean}>();
  for (const record of input.records) {
    budget.charge("maxCellReads", 1);
    const value = Object.hasOwn(record, input.field.id) ? record[input.field.id] ?? null : null;
    budget.charge("maxExpressionSteps", 1 + (typeof value === "string" ? value.length : 0));
    const key = createPivotCellValueKey(restoreValue(value), numericBackend), previous = members.get(key);
    if (previous) previous.count++;
    else {budget.charge("maxMaterializedCells", 1); members.set(key, {key, value, count: 1, selected: selected === undefined || selected.has(key)});}
  }
  budget.charge("maxMaterializedCells", members.size);
  return ownData({pivotId: input.pivotId, fieldName: input.field.name, fieldKind: input.field.kind ?? "blank",
    ...(input.field.displayFormat === undefined ? {} : {displayFormat: input.field.displayFormat}),
    selectionActive: selected !== undefined, members: [...members.values()]});
}

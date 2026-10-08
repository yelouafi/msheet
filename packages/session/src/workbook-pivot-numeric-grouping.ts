import {ownData} from "@msheet/core/owned-data";
import {numericToApproxNumber, isNumericValue, resolveNumericSeparators} from "@msheet/core/numeric";
import type {WorkbookSessionSnapshot} from "./workbook-session";
import {getWorkbookPivotEditorReadModel} from "./workbook-pivot-editor";

/** Resolve defaults only when the grouping controls are opened, from retained
 * source members so manually refreshed reports keep their current semantics. */
function derive(snapshot: WorkbookSessionSnapshot, pivotId: string, fieldId: string) {
  const editor = getWorkbookPivotEditorReadModel(snapshot, pivotId);
  const grouping = editor?.areas.flatMap(area => area.items).find(item => item.fieldId === fieldId && item.numericGrouping)?.numericGrouping;
  if (!grouping) return null;
  if (editor!.report.definition.numericGroupings.some(rule => rule.fieldId === fieldId)) return grouping;
  const data = snapshot.workbook.pivotMembers(pivotId, fieldId, "source");
  if (!data) return null;
  let minimum = Infinity, maximum = -Infinity;
  for (const member of data.members) {
    if (!isNumericValue(member.value)) continue;
    const value = numericToApproxNumber(member.value);
    if (!Number.isFinite(value)) continue;
    minimum = Math.min(minimum, value); maximum = Math.max(maximum, value);
  }
  const start = Number.isFinite(minimum) ? minimum : 0;
  const end = maximum > start ? maximum : start + Math.max(1, Math.abs(start) * Number.EPSILON);
  const rawStep = end / 10 - start / 10;
  const magnitude = 10 ** Math.floor(Math.log10(rawStep));
  const normalized = rawStep / magnitude;
  const step = (normalized <= 1 ? 1 : normalized <= 2 ? 2 : normalized <= 5 ? 5 : 10) * magnitude;
  const input = (value: number) => Number.isFinite(value) ? String(value).replace(".", resolveNumericSeparators(snapshot.workbook.settings).decimalSeparator) : "";
  return ownData({...grouping, start: input(start), end: input(end), step: input(step > 0 ? step : Number.MIN_VALUE)});
}
const cache = new WeakMap<WorkbookSessionSnapshot, Map<string, ReturnType<typeof derive>>>();
export function getWorkbookPivotNumericGroupingReadModel(snapshot: WorkbookSessionSnapshot, pivotId: string, fieldId: string) {
  let models = cache.get(snapshot); if (!models) {models = new Map(); cache.set(snapshot, models);}
  const key = JSON.stringify([pivotId, fieldId]);
  if (!models.has(key)) models.set(key, derive(snapshot, pivotId, fieldId));
  return models.get(key) ?? null;
}

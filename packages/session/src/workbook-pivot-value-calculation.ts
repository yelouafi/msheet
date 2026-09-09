import {ownData} from "@msheet/core/owned-data";
import {SpreadsheetError} from "@msheet/core/errors";
import {
  formatPivotMemberValue,
  getPivotDateGroupingFieldId,
  getPivotNumericGroupingFieldId,
  getPivotManualGroupingFieldId,
} from "@msheet/pivot";
import {numberBackend} from "@msheet/core/numeric";
import {getWorkbookPivotEditorReadModel, type WorkbookPivotEditorCommand} from "./workbook-pivot-editor";
import type {WorkbookSessionSnapshot} from "./workbook-session";
import type {WorkbookPivotMeasurePatch} from "./workbook-pivot-measure";
type Calculation = NonNullable<WorkbookPivotMeasurePatch["valueCalculation"]>;
const kinds = ["normal", "percentOfGrandTotal", "percentOfRowTotal", "percentOfColumnTotal", "percentOfParentRowTotal", "percentOfParentColumnTotal",
  "differenceFrom", "percentDifferenceFrom", "runningTotal", "percentRunningTotal", "rankSmallestToLargest", "rankLargestToSmallest"] as const;
const requiresField = (kind: Calculation["kind"]) => ["differenceFrom", "percentDifferenceFrom", "runningTotal", "percentRunningTotal", "rankSmallestToLargest", "rankLargestToSmallest"].includes(kind);
/** Open value editors request member data explicitly; the toolbar/field list stays lightweight. */
function derive(snapshot: WorkbookSessionSnapshot, pivotId: string, measureId: string) {
  const model = getWorkbookPivotEditorReadModel(snapshot, pivotId), measure = model?.measures.find(item => item.id === measureId);
  if (!model || !measure) return null;
  const definition = model.report.definition;
  const effectiveIds = new Map<string, string[]>();
  const fieldIds = [...definition.rowFieldIds, ...definition.columnFieldIds].flatMap(id => {
    const date = definition.dateGroupings.find(rule => rule.fieldId === id);
    const ids = date ? date.levels.map(level => getPivotDateGroupingFieldId(id, level))
      : definition.numericGroupings.some(rule => rule.fieldId === id) ? [getPivotNumericGroupingFieldId(id)]
      : definition.manualGroupings.some(rule => rule.fieldId === id) ? [getPivotManualGroupingFieldId(id)] : [id];
    effectiveIds.set(id, ids); return ids;
  });
  const fields = new Map(model.retained?.fields.map(field => [field.id, field]));
  const value: Calculation = model.retained?.effectiveMeasures.find(item => item.id === measureId)?.valueCalculation ?? measure.valueCalculation ?? {kind: "normal"};
  const baseFieldId = "baseFieldId" in value ? fieldIds.includes(value.baseFieldId) ? value.baseFieldId
    : effectiveIds.get(value.baseFieldId)?.at(-1) ?? value.baseFieldId : fieldIds[0];
  const command = (valueCalculation: Calculation): WorkbookPivotEditorCommand | null => measure.target ? {...measure.target, patch: {valueCalculation}} : null;
  const forKind = (kind: Calculation["kind"], fieldId = baseFieldId): Calculation | null => {
    if (!requiresField(kind)) return {kind} as Calculation;
    if (!fieldId || !fieldIds.includes(fieldId)) return null;
    if (kind === "differenceFrom" || kind === "percentDifferenceFrom") return {kind, baseFieldId: fieldId,
      baseItem: "baseItem" in value && fieldId === baseFieldId ? value.baseItem : {kind: "previous"}};
    return {kind, baseFieldId: fieldId} as Calculation;
  };
  const needsItem = value.kind === "differenceFrom" || value.kind === "percentDifferenceFrom";
  const captured = needsItem && baseFieldId ? snapshot.workbook.pivotMembers(pivotId, baseFieldId) : null;
  const sameValue = (left: unknown, right: unknown) => JSON.stringify(left) === JSON.stringify(right);
  const items = captured?.members.map((member, index) => {
    const raw = member.value, cellValue = raw && typeof raw === "object" && raw.kind === "error" ? new SpreadsheetError(raw.type, raw.message) : raw;
    const settings = snapshot.workbook.settings;
    return {key: `item-${index}`, label: raw === null ? null : formatPivotMemberValue(cellValue, numberBackend, captured.field, {locale: captured.locale, dateOrderPreference: settings.dateOrderPreference, decimalSeparator: settings.decimalSeparator, thousandsSeparator: settings.thousandsSeparator}),
      selected: "baseItem" in value && value.baseItem.kind === "item" && sameValue(value.baseItem.value, raw),
      command: needsItem ? command({kind: value.kind, baseFieldId: baseFieldId!, baseItem: {kind: "item", value: raw}}) : null};
  }) ?? [];
  const relative = (["previous", "next"] as const).map(kind => ({key: kind, label: null,
    selected: "baseItem" in value && value.baseItem.kind === kind,
    command: needsItem ? command({kind: value.kind, baseFieldId: baseFieldId!, baseItem: {kind}}) : null}));
  return ownData({kind: value.kind, needsField: requiresField(value.kind), needsItem,
    kinds: kinds.map(kind => {const next = forKind(kind); return {kind, command: next ? command(next) : null};}),
    baseFieldId, fields: fieldIds.map(id => {const next = forKind(value.kind, id); return {id, label: fields.get(id)?.name ?? id, command: next ? command(next) : null};}),
    items: [...relative, ...items], selectedItemKey: [...relative, ...items].find(item => item.selected)?.key ?? "",
  });
}

const cache = new WeakMap<WorkbookSessionSnapshot, Map<string, ReturnType<typeof derive>>>();
export function getWorkbookPivotValueCalculationReadModel(snapshot: WorkbookSessionSnapshot, pivotId: string, measureId: string) {
  let models = cache.get(snapshot);
  if (!models) {models = new Map(); cache.set(snapshot, models);}
  const key = JSON.stringify([pivotId, measureId]);
  if (!models.has(key)) models.set(key, derive(snapshot, pivotId, measureId));
  return models.get(key) ?? null;
}

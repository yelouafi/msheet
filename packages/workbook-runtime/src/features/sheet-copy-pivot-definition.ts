import { getPivotDateGroupingFieldId, getPivotManualGroupingFieldId, getPivotNumericGroupingFieldId, remapPivotMemberFieldIds } from "@msheet/pivot";
import type { NormalizedPivotDefinition } from "@msheet/core/pivot-definition";
import { ownData, type Immutable } from "../internal/owned-data";
import type { StoredDomain } from "../model/value";
import type { CalculationBudget } from "../model/calculation-limits";

/** sourceFields must describe this report's source only. An external shared
 * source uses an empty map, even if another copied source reuses its field IDs. */
export function copySheetPivotDefinition(definition: Immutable<StoredDomain<NormalizedPivotDefinition>>, pivotId: string,
  sourceFields: Readonly<Record<string, string>>, objects: Readonly<Record<string, string>>, budget: CalculationBudget) {
  if (!pivotId) throw new TypeError("Missing copied Pivot report identity.");
  const fields: Record<string, string> = Object.create(null), targets = new Map<string, string>();
  let maximumFieldLength = 1;
  const reserve = (from: string, to: string) => {
    budget.charge("maxExpressionSteps", 1 + from.length + to.length);
    if (!from || !to || Object.hasOwn(fields, from) && fields[from] !== to || targets.has(to) && targets.get(to) !== from)
      throw new TypeError("Conflicting copied Pivot field identities.");
    budget.charge("maxMaterializedCells", 2);
    fields[from] = to; targets.set(to, from);
    maximumFieldLength = Math.max(maximumFieldLength, to.length);
  };
  for (const [from, to] of Object.entries(sourceFields)) reserve(from, to);
  const field = (id: string) => {
    budget.charge("maxExpressionSteps", 1 + id.length);
    return Object.hasOwn(fields, id) ? fields[id]! : id;
  };
  for (const grouping of definition.dateGroupings) for (const level of grouping.levels)
    reserve(getPivotDateGroupingFieldId(grouping.fieldId, level), getPivotDateGroupingFieldId(field(grouping.fieldId), level));
  for (const grouping of definition.numericGroupings)
    reserve(getPivotNumericGroupingFieldId(grouping.fieldId), getPivotNumericGroupingFieldId(field(grouping.fieldId)));
  for (const grouping of definition.manualGroupings)
    reserve(getPivotManualGroupingFieldId(grouping.fieldId), getPivotManualGroupingFieldId(field(grouping.fieldId)));
  const list = <T, R>(values: readonly T[], convert: (value: T, index: number) => R): R[] => {
    budget.charge("maxMaterializedCells", values.length);
    return values.map(convert);
  };
  const member = (id: string) => {
    budget.charge("maxExpressionSteps", id.length * (maximumFieldLength + 2));
    return remapPivotMemberFieldIds(id, fields);
  };
  const result: Immutable<StoredDomain<NormalizedPivotDefinition>> = ownData({...definition,
    rowFieldIds: list(definition.rowFieldIds, field), columnFieldIds: list(definition.columnFieldIds, field),
    collapsedRowMemberIds: list(definition.collapsedRowMemberIds, member), collapsedColumnMemberIds: list(definition.collapsedColumnMemberIds, member),
    showItemsWithNoDataFieldIds: list(definition.showItemsWithNoDataFieldIds, field),
    filters: list(definition.filters, (filter, index) => {
      const slicerId = filter.kind === "slicerItems"
        ? Object.hasOwn(objects, filter.slicerId) ? objects[filter.slicerId]! : filter.slicerId : undefined;
      return {...filter, id: slicerId === undefined ? `${pivotId}:filter:${index + 1}` : `pivot-slicer-filter:${slicerId}`,
        fieldId: field(filter.fieldId), ...(slicerId === undefined ? {} : {slicerId})};
    }),
    measures: list(definition.measures, measure => ({...measure, sourceFieldId: field(measure.sourceFieldId),
      ...(measure.valueCalculation && "baseFieldId" in measure.valueCalculation
        ? {valueCalculation: {...measure.valueCalculation, baseFieldId: field(measure.valueCalculation.baseFieldId)}} : {})})),
    subtotals: list(definition.subtotals, rule => ({...rule, fieldId: field(rule.fieldId)})),
    sort: list(definition.sort, rule => ({...rule, fieldId: field(rule.fieldId)})),
    dateGroupings: list(definition.dateGroupings, rule => ({...rule, fieldId: field(rule.fieldId)})),
    numericGroupings: list(definition.numericGroupings, rule => ({...rule, fieldId: field(rule.fieldId)})),
    manualGroupings: list(definition.manualGroupings, rule => ({...rule, fieldId: field(rule.fieldId)})),
  });
  return ownData({definition: result, fields});
}

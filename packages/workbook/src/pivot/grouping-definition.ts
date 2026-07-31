import {
  isPivotBaseFieldValueCalculation,
  type PivotDefinition,
  type PivotFieldId,
  type PivotValueCalculation,
} from "./types";

export function replacePivotValueCalculationBaseFieldIds(
  definition: PivotDefinition,
  replacementIdByFieldId: ReadonlyMap<PivotFieldId, PivotFieldId>,
): void {
  definition.measures = definition.measures.map((measure) => {
    const valueCalculation = measure.valueCalculation;
    if (!isPivotBaseFieldValueCalculation(valueCalculation)) return measure;
    const baseFieldId = replacementIdByFieldId.get(
      valueCalculation.baseFieldId,
    );
    return baseFieldId
      ? {
          ...measure,
          valueCalculation: {
            ...cloneBaseFieldValueCalculation(valueCalculation),
            baseFieldId,
          },
        }
      : measure;
  });
}

function cloneBaseFieldValueCalculation(
  value: PivotValueCalculation,
): PivotValueCalculation {
  return value.kind === "differenceFrom"
      || value.kind === "percentDifferenceFrom"
    ? {
        ...value,
        baseItem: value.baseItem.kind === "item"
          ? { kind: "item", value: value.baseItem.value }
          : { ...value.baseItem },
      }
    : { ...value };
}

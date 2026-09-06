import {
  isPivotBaseFieldValueCalculation,
  isPivotBaseItemValueCalculation,
  type PivotDefinition,
  type PivotFieldId,
  type PivotValueCalculation,
} from "./types";
import type { CellValue } from "@msheet/core/types";
import { clonePivotCellValue } from "./value";

export interface PivotGroupingFieldReplacement {
  fieldId: PivotFieldId;
  getEffectiveMemberValue(value: CellValue): CellValue | undefined;
}

export function replacePivotValueCalculationBaseFields(
  definition: PivotDefinition,
  replacementByFieldId: ReadonlyMap<
    PivotFieldId,
    PivotGroupingFieldReplacement
  >,
): void {
  definition.measures = definition.measures.map((measure) => {
    const valueCalculation = measure.valueCalculation;
    if (!isPivotBaseFieldValueCalculation(valueCalculation)) return measure;
    const replacement = replacementByFieldId.get(
      valueCalculation.baseFieldId,
    );
    if (!replacement) return measure;

    const nextValueCalculation = cloneBaseFieldValueCalculation(
      valueCalculation,
    );
    if (!isPivotBaseFieldValueCalculation(nextValueCalculation)) return measure;
    nextValueCalculation.baseFieldId = replacement.fieldId;
    if (
      isPivotBaseItemValueCalculation(nextValueCalculation)
      && nextValueCalculation.baseItem.kind === "item"
    ) {
      const effectiveValue = replacement.getEffectiveMemberValue(
        nextValueCalculation.baseItem.value,
      );
      if (effectiveValue === undefined) {
        const { valueCalculation: _valueCalculation, ...baseMeasure } = measure;
        return baseMeasure;
      }
      nextValueCalculation.baseItem = {
        kind: "item",
        value: clonePivotCellValue(effectiveValue),
      };
    }
    return {
      ...measure,
      valueCalculation: nextValueCalculation,
    };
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
          ? {
              kind: "item",
              value: clonePivotCellValue(value.baseItem.value),
            }
          : { ...value.baseItem },
      }
    : { ...value };
}

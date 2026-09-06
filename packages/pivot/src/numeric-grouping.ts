import {
  isNumericValue,
  type NumericBackend,
  type NumericValue,
} from "@msheet/core/numeric";
import type { CellValue } from "@msheet/core/types";
import { replacePivotValueCalculationBaseFields } from "./grouping-definition";
import { normalizePivotDefinition as clonePivotDefinition } from "./definition";
import type { ResolvedPivotSource } from "./source";
import {
  PivotComputationError,
  type NormalizedPivotDefinition,
  type PivotDefinition,
  type PivotFieldId,
  type PivotNumericGroupingRule,
  type PivotRecord,
  type PivotSourceField,
} from "./types";
import {
  clonePivotCellValue,
  createPivotCellValueKey,
} from "./value";

type PivotGroupingSource = Pick<ResolvedPivotSource, "fields" | "records">;

export interface MaterializedPivotNumericGroupings {
  definition: NormalizedPivotDefinition;
  fields: ResolvedPivotSource["fields"];
  records: readonly PivotRecord[];
}

export function getPivotNumericGroupingFieldId(
  sourceFieldId: PivotFieldId,
): PivotFieldId {
  return `${sourceFieldId}:numeric-group`;
}

export function materializePivotNumericGroupings(
  source: PivotGroupingSource,
  definition: PivotDefinition,
  numericBackend: NumericBackend,
): MaterializedPivotNumericGroupings {
  const rules = definition.numericGroupings ?? [];
  if (rules.length === 0) {
    return {
      definition: clonePivotDefinition(definition),
      fields: source.fields.map(cloneResolvedPivotField),
      records: source.records.map((record) => ({ ...record })),
    };
  }

  const fieldById = new Map(source.fields.map((field) => [field.id, field]));
  const axisFieldIds = new Set([
    ...definition.rowFieldIds,
    ...definition.columnFieldIds,
  ]);
  const groupedFieldIds = new Set<PivotFieldId>();
  for (const rule of rules) {
    validatePivotNumericGroupingRule(
      rule,
      fieldById,
      axisFieldIds,
      groupedFieldIds,
      numericBackend,
    );
  }

  const existingFieldIds = new Set(source.fields.map((field) => field.id));
  const groupedFields = rules.map((rule) => {
    const sourceField = fieldById.get(rule.fieldId)!;
    const id = getPivotNumericGroupingFieldId(rule.fieldId);
    if (existingFieldIds.has(id)) {
      throw new PivotComputationError(
        "invalidDefinition",
        `Pivot numeric grouping field "${id}" conflicts with the source schema.`,
      );
    }
    existingFieldIds.add(id);
    return {
      ...sourceField,
      id,
      kind: "text" as const,
      name: `${sourceField.name} Groups`,
      numericGrouping: {
        sourceFieldId: rule.fieldId,
        start: { ...rule.start },
        end: { ...rule.end },
        step: { ...rule.step },
      },
    };
  });

  const records = source.records.map((record): PivotRecord => {
    const materialized: Record<PivotFieldId, CellValue> = {};
    for (const [fieldId, value] of Object.entries(record)) {
      materialized[fieldId] = value ?? null;
    }
    for (const rule of rules) {
      const value = record[rule.fieldId] ?? null;
      materialized[getPivotNumericGroupingFieldId(rule.fieldId)] =
        isNumericValue(value)
          ? getPivotNumericGroupingMemberValue(
              value,
              rule,
              numericBackend,
            )
          : null;
    }
    return materialized;
  });

  const replacementIdByFieldId = new Map(
    rules.map((rule) => [
      rule.fieldId,
      getPivotNumericGroupingFieldId(rule.fieldId),
    ]),
  );
  const effectiveDefinition = clonePivotDefinition(definition);
  effectiveDefinition.rowFieldIds = replaceGroupedAxisFields(
    effectiveDefinition.rowFieldIds,
    replacementIdByFieldId,
  );
  effectiveDefinition.columnFieldIds = replaceGroupedAxisFields(
    effectiveDefinition.columnFieldIds,
    replacementIdByFieldId,
  );
  effectiveDefinition.filters = effectiveDefinition.filters.map((filter) => {
    if (filter.kind === "items" || filter.kind === "slicerItems") return filter;
    const replacementId = replacementIdByFieldId.get(filter.fieldId);
    if (!replacementId) return filter;
    if (filter.kind !== "axisItems") {
      return { ...filter, fieldId: replacementId };
    }
    const rule = rules.find((candidate) => candidate.fieldId === filter.fieldId)!;
    const itemByKey = new Map<string, CellValue>();
    for (const item of filter.items) {
      const value = isNumericValue(item)
        ? getPivotNumericGroupingMemberValue(item, rule, numericBackend)
        : null;
      itemByKey.set(createPivotCellValueKey(value, numericBackend), value);
    }
    return {
      ...filter,
      fieldId: replacementId,
      items: [...itemByKey.values()].map(clonePivotCellValue),
    };
  });
  effectiveDefinition.sort = effectiveDefinition.sort.map((rule) => {
    const replacementId = replacementIdByFieldId.get(rule.fieldId);
    return replacementId ? { ...rule, fieldId: replacementId } : rule;
  });
  effectiveDefinition.subtotals = effectiveDefinition.subtotals.map((rule) => {
    const replacementId = replacementIdByFieldId.get(rule.fieldId);
    return replacementId ? { ...rule, fieldId: replacementId } : rule;
  });
  effectiveDefinition.showItemsWithNoDataFieldIds =
    effectiveDefinition.showItemsWithNoDataFieldIds.map(
      (fieldId) => replacementIdByFieldId.get(fieldId) ?? fieldId,
    );
  replacePivotValueCalculationBaseFields(
    effectiveDefinition,
    new Map(rules.map((rule) => [
      rule.fieldId,
      {
        fieldId: getPivotNumericGroupingFieldId(rule.fieldId),
        getEffectiveMemberValue: (value: CellValue) => (
          isNumericValue(value)
            ? getPivotNumericGroupingMemberValue(value, rule, numericBackend)
            : value === null ? null : undefined
        ),
      },
    ])),
  );

  return {
    definition: effectiveDefinition,
    fields: [
      ...source.fields.map(cloneResolvedPivotField),
      ...groupedFields,
    ],
    records,
  };
}

export function comparePivotNumericGroupingValues(
  field: Pick<PivotSourceField, "numericGrouping">,
  left: CellValue,
  right: CellValue,
  numericBackend: NumericBackend,
): number {
  if (
    !field.numericGrouping
    || typeof left !== "string"
    || typeof right !== "string"
  ) {
    return 0;
  }
  const leftRank = getPivotNumericGroupingSortRank(left, numericBackend);
  const rightRank = getPivotNumericGroupingSortRank(right, numericBackend);
  if (leftRank.kind !== rightRank.kind) {
    return leftRank.kind - rightRank.kind;
  }
  return leftRank.value && rightRank.value
    ? numericBackend.compare(leftRank.value, rightRank.value)
    : 0;
}

function validatePivotNumericGroupingRule(
  rule: PivotNumericGroupingRule,
  fieldById: ReadonlyMap<PivotFieldId, ResolvedPivotSource["fields"][number]>,
  axisFieldIds: ReadonlySet<PivotFieldId>,
  groupedFieldIds: Set<PivotFieldId>,
  numericBackend: NumericBackend,
): void {
  if (
    typeof rule.fieldId !== "string"
    || rule.fieldId.length === 0
    || !isFiniteNumericValue(rule.start, numericBackend)
    || !isFiniteNumericValue(rule.end, numericBackend)
    || !isFiniteNumericValue(rule.step, numericBackend)
    || numericBackend.compare(rule.start, rule.end) >= 0
    || numericBackend.compare(
      rule.step,
      numericBackend.fromNumber(0),
    ) <= 0
  ) {
    throw new PivotComputationError(
      "invalidDefinition",
      "Pivot numeric grouping settings are invalid.",
    );
  }
  if (groupedFieldIds.has(rule.fieldId)) {
    throw new PivotComputationError(
      "invalidDefinition",
      `Pivot numeric grouping field "${rule.fieldId}" is duplicated.`,
    );
  }
  groupedFieldIds.add(rule.fieldId);
  const field = fieldById.get(rule.fieldId);
  if (!field) {
    throw new PivotComputationError(
      "unknownField",
      `Pivot numeric grouping field "${rule.fieldId}" does not exist.`,
    );
  }
  if (field.kind !== "number") {
    throw new PivotComputationError(
      "invalidDefinition",
      `Pivot field "${rule.fieldId}" is not a number field.`,
    );
  }
  if (!axisFieldIds.has(rule.fieldId)) {
    throw new PivotComputationError(
      "invalidDefinition",
      `Pivot numeric grouping field "${rule.fieldId}" is not placed on an axis.`,
    );
  }
}

function getPivotNumericGroupingMemberValue(
  value: NumericValue,
  rule: PivotNumericGroupingRule,
  numericBackend: NumericBackend,
): string {
  if (numericBackend.compare(value, rule.start) < 0) {
    return `<${numericBackend.toCanonicalString(rule.start)}`;
  }
  if (numericBackend.compare(value, rule.end) > 0) {
    return `>${numericBackend.toCanonicalString(rule.end)}`;
  }

  const span = numericBackend.div(
    numericBackend.sub(rule.end, rule.start),
    rule.step,
  );
  const bucketCount = Math.max(
    1,
    Math.ceil(numericBackend.toApproxNumber(span)),
  );
  const offset = numericBackend.div(
    numericBackend.sub(value, rule.start),
    rule.step,
  );
  const bucketIndex = Math.min(
    bucketCount - 1,
    Math.max(0, Math.floor(numericBackend.toApproxNumber(offset))),
  );
  const lower = numericBackend.add(
    rule.start,
    numericBackend.mul(rule.step, numericBackend.fromNumber(bucketIndex)),
  );
  const candidateUpper = numericBackend.add(lower, rule.step);
  const isFinalBucket = bucketIndex === bucketCount - 1;
  const upper = isFinalBucket
    && numericBackend.compare(candidateUpper, rule.end) > 0
    ? rule.end
    : candidateUpper;
  return `${numericBackend.toCanonicalString(lower)}–${
    isFinalBucket ? "" : "<"
  }${numericBackend.toCanonicalString(upper)}`;
}

function getPivotNumericGroupingSortRank(
  value: string,
  numericBackend: NumericBackend,
): {
  kind: 0 | 1 | 2;
  value: NumericValue | null;
} {
  if (value.startsWith("<")) return { kind: 0, value: null };
  if (value.startsWith(">")) return { kind: 2, value: null };
  const lower = numericBackend.parseFormulaLiteral(
    value.split("–", 1)[0] ?? "",
  );
  return { kind: 1, value: lower };
}

function replaceGroupedAxisFields(
  fieldIds: readonly PivotFieldId[],
  replacementIdByFieldId: ReadonlyMap<PivotFieldId, PivotFieldId>,
): readonly PivotFieldId[] {
  return fieldIds.map(
    (fieldId) => replacementIdByFieldId.get(fieldId) ?? fieldId,
  );
}

function isFiniteNumericValue(
  value: unknown,
  numericBackend: NumericBackend,
): value is NumericValue {
  return isNumericValue(value)
    && Number.isFinite(numericBackend.toApproxNumber(value));
}

function cloneResolvedPivotField(
  field: ResolvedPivotSource["fields"][number],
): ResolvedPivotSource["fields"][number] {
  return {
    ...field,
    ...(field.dateGrouping
      ? {
          dateGrouping: {
            ...field.dateGrouping,
            ...(field.dateGrouping.memberLabels
              ? { memberLabels: [...field.dateGrouping.memberLabels] }
              : {}),
          },
        }
      : {}),
    ...(field.numericGrouping
      ? {
          numericGrouping: {
            sourceFieldId: field.numericGrouping.sourceFieldId,
            start: { ...field.numericGrouping.start },
            end: { ...field.numericGrouping.end },
            step: { ...field.numericGrouping.step },
          },
        }
      : {}),
  };
}

import type { NumericBackend } from "@msheet/core/numeric";
import type { CellValue } from "@msheet/core/types";
import { replacePivotValueCalculationBaseFields } from "./grouping-definition";
import { normalizePivotDefinition as clonePivotDefinition } from "./definition";
import type { ResolvedPivotSource } from "./source";
import {
  PivotComputationError,
  type NormalizedPivotDefinition,
  type PivotDefinition,
  type PivotFieldId,
  type PivotManualGroupingRule,
  type PivotRecord,
} from "./types";
import {
  clonePivotCellValue,
  createPivotCellValueKey,
} from "./value";

type PivotGroupingSource = Pick<ResolvedPivotSource, "fields" | "records">;
const MANUAL_GROUP_MEMBER_PREFIX = "\u0000pivot-manual-group:";

export interface MaterializedPivotManualGroupings {
  definition: NormalizedPivotDefinition;
  fields: ResolvedPivotSource["fields"];
  records: readonly PivotRecord[];
}

export function getPivotManualGroupingFieldId(
  sourceFieldId: PivotFieldId,
): PivotFieldId {
  return `${sourceFieldId}:manual-group`;
}

export function getPivotManualGroupingMemberValue(groupId: string): string {
  return `${MANUAL_GROUP_MEMBER_PREFIX}${groupId}`;
}

export function getPivotManualGroupingMemberId(
  value: CellValue,
): string | null {
  return typeof value === "string" && value.startsWith(MANUAL_GROUP_MEMBER_PREFIX)
    ? value.slice(MANUAL_GROUP_MEMBER_PREFIX.length)
    : null;
}

export function materializePivotManualGroupings(
  source: PivotGroupingSource,
  definition: PivotDefinition,
  numericBackend: NumericBackend,
): MaterializedPivotManualGroupings {
  const rules = definition.manualGroupings ?? [];
  if (rules.length === 0) {
    return {
      definition: clonePivotDefinition(definition),
      fields: source.fields.map(cloneResolvedPivotField),
      records: source.records.map(clonePivotRecord),
    };
  }

  const fieldById = new Map(source.fields.map((field) => [field.id, field]));
  const axisFieldIds = new Set([
    ...definition.rowFieldIds,
    ...definition.columnFieldIds,
  ]);
  const groupedFieldIds = new Set<PivotFieldId>();
  const memberKeysByFieldId = createMemberKeysByFieldId(source, numericBackend);
  for (const rule of rules) {
    validatePivotManualGroupingRule(
      rule,
      fieldById,
      axisFieldIds,
      groupedFieldIds,
      memberKeysByFieldId.get(rule.fieldId) ?? new Set(),
      definition,
      numericBackend,
    );
  }

  const existingFieldIds = new Set(source.fields.map((field) => field.id));
  const groupedFields = rules.map((rule) => {
    const sourceField = fieldById.get(rule.fieldId)!;
    const id = getPivotManualGroupingFieldId(rule.fieldId);
    if (existingFieldIds.has(id)) {
      throw new PivotComputationError(
        "invalidDefinition",
        `Pivot manual grouping field "${id}" conflicts with the source schema.`,
      );
    }
    existingFieldIds.add(id);
    return {
      ...sourceField,
      id,
      kind: sourceField.kind === "text" ? "text" as const : "mixed" as const,
      name: rule.fieldName.trim(),
      manualGrouping: {
        sourceFieldId: rule.fieldId,
        groups: rule.groups.map((group) => ({
          id: group.id,
          name: group.name.trim(),
        })),
      },
    };
  });

  const groupValueByItemKeyByFieldId = new Map(
    rules.map((rule) => [
      rule.fieldId,
      new Map(rule.groups.flatMap((group) => (
        group.items.map((item) => [
          createPivotCellValueKey(item, numericBackend),
          getPivotManualGroupingMemberValue(group.id),
        ] as const)
      ))),
    ]),
  );
  const records = source.records.map((record): PivotRecord => {
    const materialized = clonePivotRecord(record);
    for (const rule of rules) {
      const value = record[rule.fieldId] ?? null;
      materialized[getPivotManualGroupingFieldId(rule.fieldId)] =
        groupValueByItemKeyByFieldId
          .get(rule.fieldId)
          ?.get(createPivotCellValueKey(value, numericBackend))
        ?? clonePivotCellValue(value);
    }
    return materialized;
  });

  const replacementIdByFieldId = new Map(
    rules.map((rule) => [
      rule.fieldId,
      getPivotManualGroupingFieldId(rule.fieldId),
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
    const groupedValueByItemKey = groupValueByItemKeyByFieldId.get(
      filter.fieldId,
    );
    const itemByKey = new Map<string, CellValue>();
    for (const item of filter.items) {
      const value = groupedValueByItemKey?.get(
        createPivotCellValueKey(item, numericBackend),
      ) ?? clonePivotCellValue(item);
      itemByKey.set(createPivotCellValueKey(value, numericBackend), value);
    }
    return {
      ...filter,
      fieldId: replacementId,
      items: [...itemByKey.values()],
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
        fieldId: getPivotManualGroupingFieldId(rule.fieldId),
        getEffectiveMemberValue: (value: CellValue) => (
          groupValueByItemKeyByFieldId
            .get(rule.fieldId)
            ?.get(createPivotCellValueKey(value, numericBackend))
          ?? clonePivotCellValue(value)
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

function validatePivotManualGroupingRule(
  rule: PivotManualGroupingRule,
  fieldById: ReadonlyMap<PivotFieldId, ResolvedPivotSource["fields"][number]>,
  axisFieldIds: ReadonlySet<PivotFieldId>,
  groupedFieldIds: Set<PivotFieldId>,
  sourceMemberKeys: ReadonlySet<string>,
  definition: PivotDefinition,
  numericBackend: NumericBackend,
): void {
  if (
    typeof rule.fieldId !== "string"
    || rule.fieldId.length === 0
    || typeof rule.fieldName !== "string"
    || rule.fieldName.trim().length === 0
    || rule.fieldName.trim().length > 255
    || !Array.isArray(rule.groups)
    || rule.groups.length === 0
  ) {
    throw new PivotComputationError(
      "invalidDefinition",
      "Pivot manual grouping settings are invalid.",
    );
  }
  if (groupedFieldIds.has(rule.fieldId)) {
    throw new PivotComputationError(
      "invalidDefinition",
      `Pivot manual grouping field "${rule.fieldId}" is duplicated.`,
    );
  }
  groupedFieldIds.add(rule.fieldId);
  if (!fieldById.has(rule.fieldId)) {
    throw new PivotComputationError(
      "unknownField",
      `Pivot manual grouping field "${rule.fieldId}" does not exist.`,
    );
  }
  if (!axisFieldIds.has(rule.fieldId)) {
    throw new PivotComputationError(
      "invalidDefinition",
      `Pivot manual grouping field "${rule.fieldId}" is not placed on an axis.`,
    );
  }
  if (
    definition.dateGroupings?.some((candidate) => (
      candidate.fieldId === rule.fieldId
    ))
    || definition.numericGroupings?.some((candidate) => (
      candidate.fieldId === rule.fieldId
    ))
  ) {
    throw new PivotComputationError(
      "invalidDefinition",
      `Pivot field "${rule.fieldId}" cannot combine manual and automatic grouping.`,
    );
  }

  const groupIds = new Set<string>();
  const groupNames = new Set<string>();
  const groupedItemKeys = new Set<string>();
  for (const group of rule.groups) {
    const name = group.name.trim();
    if (
      typeof group.id !== "string"
      || group.id.length === 0
      || name.length === 0
      || name.length > 255
      || !Array.isArray(group.items)
      || group.items.length < 2
      || groupIds.has(group.id)
      || groupNames.has(name)
    ) {
      throw new PivotComputationError(
        "invalidDefinition",
        `Pivot manual group "${group.id}" is invalid.`,
      );
    }
    groupIds.add(group.id);
    groupNames.add(name);
    for (const item of group.items) {
      const itemKey = createPivotCellValueKey(item, numericBackend);
      if (groupedItemKeys.has(itemKey)) {
        throw new PivotComputationError(
          "invalidDefinition",
          `Pivot manual group "${group.id}" contains a repeated item.`,
        );
      }
      groupedItemKeys.add(itemKey);
    }
  }

  for (const group of rule.groups) {
    const groupNameKey = createPivotCellValueKey(
      group.name.trim(),
      numericBackend,
    );
    if (sourceMemberKeys.has(groupNameKey) && !groupedItemKeys.has(groupNameKey)) {
      throw new PivotComputationError(
        "invalidDefinition",
        `Pivot manual group name "${group.name}" conflicts with an ungrouped item.`,
      );
    }
  }
}

function createMemberKeysByFieldId(
  source: PivotGroupingSource,
  numericBackend: NumericBackend,
): ReadonlyMap<PivotFieldId, ReadonlySet<string>> {
  const result = new Map<PivotFieldId, Set<string>>();
  for (const field of source.fields) result.set(field.id, new Set());
  for (const record of source.records) {
    for (const field of source.fields) {
      result.get(field.id)!.add(
        createPivotCellValueKey(record[field.id] ?? null, numericBackend),
      );
    }
  }
  return result;
}

function replaceGroupedAxisFields(
  fieldIds: readonly PivotFieldId[],
  replacementIdByFieldId: ReadonlyMap<PivotFieldId, PivotFieldId>,
): readonly PivotFieldId[] {
  return fieldIds.map(
    (fieldId) => replacementIdByFieldId.get(fieldId) ?? fieldId,
  );
}

function clonePivotRecord(record: PivotRecord): Record<PivotFieldId, CellValue> {
  return Object.fromEntries(
    Object.entries(record).map(([fieldId, value]) => [
      fieldId,
      clonePivotCellValue(value ?? null),
    ]),
  );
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
    ...(field.manualGrouping
      ? {
          manualGrouping: {
            sourceFieldId: field.manualGrouping.sourceFieldId,
            groups: field.manualGrouping.groups.map((group) => ({
              ...group,
            })),
          },
        }
      : {}),
  };
}

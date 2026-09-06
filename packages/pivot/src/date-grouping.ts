import {
  isNumericValue,
  type NumericBackend,
} from "@msheet/core/numeric";
import { getSerialDateParts } from "@msheet/core/temporal";
import type { CellValue } from "@msheet/core/types";
import { replacePivotValueCalculationBaseFields } from "./grouping-definition";
import { normalizePivotDefinition as clonePivotDefinition } from "./definition";
import type { ResolvedPivotSource } from "./source";
import {
  PivotComputationError,
  type NormalizedPivotDefinition,
  type PivotDateGroupingLevel,
  type PivotDateGroupingRule,
  type PivotDefinition,
  type PivotFieldId,
  type PivotRecord,
  type PivotSourceField,
} from "./types";
import {
  clonePivotCellValue,
  createPivotCellValueKey,
} from "./value";

export const SUPPORTED_PIVOT_DATE_GROUPING_LEVELS:
readonly (readonly PivotDateGroupingLevel[])[] = [
  ["year"],
  ["quarter"],
  ["month"],
  ["day"],
  ["year", "quarter"],
  ["year", "month"],
  ["quarter", "month"],
  ["year", "quarter", "month"],
  ["year", "month", "day"],
  ["year", "quarter", "month", "day"],
];

export interface MaterializedPivotDateGroupings {
  definition: NormalizedPivotDefinition;
  fields: ResolvedPivotSource["fields"];
  records: readonly PivotRecord[];
}

type PivotGroupingSource = Pick<ResolvedPivotSource, "fields" | "records">;

const pivotMonthLabelsByLocale = new Map<string, readonly string[]>();
const DATE_MONTH_MEMBER_PREFIX = "\u0000pivot-date-month:";

export function isSupportedPivotDateGroupingLevels(
  levels: readonly unknown[],
): levels is readonly PivotDateGroupingLevel[] {
  return SUPPORTED_PIVOT_DATE_GROUPING_LEVELS.some((supported) => (
    supported.length === levels.length
    && supported.every((level, index) => level === levels[index])
  ));
}

export function getPivotDateGroupingFieldId(
  sourceFieldId: PivotFieldId,
  level: PivotDateGroupingLevel,
): PivotFieldId {
  return `${sourceFieldId}:date-group:${level}`;
}

export function getPivotDateGroupingMonthMemberValue(month: number): string {
  return `${DATE_MONTH_MEMBER_PREFIX}${pad2(month)}`;
}

export function materializePivotDateGroupings(
  resolvedSource: PivotGroupingSource,
  definition: PivotDefinition,
  numericBackend: NumericBackend,
  locale?: string,
): MaterializedPivotDateGroupings {
  const rules = definition.dateGroupings ?? [];
  if (rules.length === 0) {
    return {
      definition: clonePivotDefinition(definition),
      fields: resolvedSource.fields.map(cloneResolvedPivotField),
      records: resolvedSource.records.map((record) => ({ ...record })),
    };
  }

  const fieldById = new Map(
    resolvedSource.fields.map((field) => [field.id, field]),
  );
  const axisFieldIds = new Set([
    ...definition.rowFieldIds,
    ...definition.columnFieldIds,
  ]);
  const groupedFieldIds = new Set<PivotFieldId>();
  const replacementIdsByFieldId = new Map<PivotFieldId, readonly PivotFieldId[]>();
  for (const rule of rules) {
    validatePivotDateGroupingRule(
      rule,
      fieldById,
      axisFieldIds,
      groupedFieldIds,
    );
    replacementIdsByFieldId.set(
      rule.fieldId,
      rule.levels.map((level) => (
        getPivotDateGroupingFieldId(rule.fieldId, level)
      )),
    );
  }

  const monthLabels = rules.some((rule) => rule.levels.includes("month"))
    ? getPivotMonthLabels(locale)
    : null;
  const existingFieldIds = new Set(resolvedSource.fields.map((field) => field.id));
  const groupedFields = rules.flatMap((rule) => {
    const sourceField = fieldById.get(rule.fieldId)!;
    return rule.levels.map((level) => {
      const id = getPivotDateGroupingFieldId(rule.fieldId, level);
      if (existingFieldIds.has(id)) {
        throw new PivotComputationError(
          "invalidDefinition",
          `Pivot date grouping field "${id}" conflicts with the source schema.`,
        );
      }
      existingFieldIds.add(id);
      return {
        ...sourceField,
        id,
        kind: "text" as const,
        name: getPivotDateGroupingFieldName(level),
        dateGrouping: {
          sourceFieldId: rule.fieldId,
          level,
          ...(level === "month" && monthLabels
            ? { memberLabels: [...monthLabels] }
            : {}),
        },
      };
    });
  });

  const records = resolvedSource.records.map((record): PivotRecord => {
    const materialized: Record<PivotFieldId, CellValue> = {};
    for (const [fieldId, value] of Object.entries(record)) {
      materialized[fieldId] = value ?? null;
    }
    for (const rule of rules) {
      const value = record[rule.fieldId] ?? null;
      const parts = isNumericValue(value)
        ? getSerialDateParts(numericBackend.toApproxNumber(value))
        : null;
      for (const level of rule.levels) {
        materialized[getPivotDateGroupingFieldId(rule.fieldId, level)] =
          parts
            ? getPivotDateGroupingMemberValue(
                level,
                parts,
                rule.levels,
              )
            : null;
      }
    }
    return materialized;
  });

  const effectiveDefinition = clonePivotDefinition(definition);
  effectiveDefinition.rowFieldIds = replaceGroupedAxisFields(
    effectiveDefinition.rowFieldIds,
    replacementIdsByFieldId,
  );
  effectiveDefinition.columnFieldIds = replaceGroupedAxisFields(
    effectiveDefinition.columnFieldIds,
    replacementIdsByFieldId,
  );
  effectiveDefinition.filters = effectiveDefinition.filters.map((filter) => {
    if (filter.kind === "items" || filter.kind === "slicerItems") return filter;
    const replacementIds = replacementIdsByFieldId.get(filter.fieldId);
    if (!replacementIds) return filter;
    const replacementId = replacementIds[replacementIds.length - 1]!;
    if (filter.kind !== "axisItems") {
      return { ...filter, fieldId: replacementId };
    }
    const rule = rules.find((candidate) => candidate.fieldId === filter.fieldId)!;
    const level = rule.levels[rule.levels.length - 1]!;
    const itemByKey = new Map<string, CellValue>();
    for (const item of filter.items) {
      const parts = isNumericValue(item)
        ? getSerialDateParts(numericBackend.toApproxNumber(item))
        : null;
      const value = parts
        ? getPivotDateGroupingMemberValue(level, parts, rule.levels)
        : null;
      itemByKey.set(createPivotCellValueKey(value, numericBackend), value);
    }
    return {
      ...filter,
      fieldId: replacementId,
      items: [...itemByKey.values()].map(clonePivotCellValue),
    };
  });
  effectiveDefinition.sort = (effectiveDefinition.sort ?? []).map((rule) => {
    const replacementIds = replacementIdsByFieldId.get(rule.fieldId);
    return replacementIds
      ? { ...rule, fieldId: replacementIds[replacementIds.length - 1]! }
      : rule;
  });
  effectiveDefinition.subtotals = (effectiveDefinition.subtotals ?? []).map(
    (rule) => {
      const replacementIds = replacementIdsByFieldId.get(rule.fieldId);
      return replacementIds
        ? { ...rule, fieldId: replacementIds[0]! }
        : rule;
    },
  );
  effectiveDefinition.showItemsWithNoDataFieldIds = [
    ...(effectiveDefinition.showItemsWithNoDataFieldIds ?? []),
  ].flatMap((fieldId) => replacementIdsByFieldId.get(fieldId) ?? [fieldId]);
  replacePivotValueCalculationBaseFields(
    effectiveDefinition,
    new Map(
      [...replacementIdsByFieldId].map(([fieldId, replacementIds]) => [
        fieldId,
        {
          fieldId: replacementIds[replacementIds.length - 1]!,
          getEffectiveMemberValue: (value: CellValue) => {
            if (value === null) return null;
            if (!isNumericValue(value)) return undefined;
            const rule = rules.find((candidate) => (
              candidate.fieldId === fieldId
            ))!;
            const level = rule.levels[rule.levels.length - 1]!;
            return getPivotDateGroupingMemberValue(
              level,
              getSerialDateParts(numericBackend.toApproxNumber(value)),
              rule.levels,
            );
          },
        },
      ]),
    ),
  );

  return {
    definition: effectiveDefinition,
    fields: [
      ...resolvedSource.fields.map(cloneResolvedPivotField),
      ...groupedFields,
    ],
    records,
  };
}

export function comparePivotDateGroupingValues(
  field: Pick<PivotSourceField, "dateGrouping">,
  left: CellValue,
  right: CellValue,
  _locale?: string,
): number {
  const level = field.dateGrouping?.level;
  if (!level || typeof left !== "string" || typeof right !== "string") return 0;
  return getPivotDateGroupingSortRank(level, left)
    - getPivotDateGroupingSortRank(level, right);
}

export function getPivotDateGroupingMemberDisplayValue(
  field: Pick<PivotSourceField, "dateGrouping">,
  value: CellValue,
): CellValue {
  if (
    field.dateGrouping?.level !== "month"
    || typeof value !== "string"
    || !value.startsWith(DATE_MONTH_MEMBER_PREFIX)
  ) {
    return value;
  }
  const month = Number(value.slice(DATE_MONTH_MEMBER_PREFIX.length));
  return field.dateGrouping.memberLabels?.[month - 1] ?? String(month);
}

function validatePivotDateGroupingRule(
  rule: PivotDateGroupingRule,
  fieldById: ReadonlyMap<PivotFieldId, ResolvedPivotSource["fields"][number]>,
  axisFieldIds: ReadonlySet<PivotFieldId>,
  groupedFieldIds: Set<PivotFieldId>,
): void {
  if (
    typeof rule.fieldId !== "string"
    || rule.fieldId.length === 0
    || !Array.isArray(rule.levels)
    || !isSupportedPivotDateGroupingLevels(rule.levels)
  ) {
    throw new PivotComputationError(
      "invalidDefinition",
      "Pivot date grouping settings are invalid.",
    );
  }
  if (groupedFieldIds.has(rule.fieldId)) {
    throw new PivotComputationError(
      "invalidDefinition",
      `Pivot date grouping field "${rule.fieldId}" is duplicated.`,
    );
  }
  groupedFieldIds.add(rule.fieldId);
  const field = fieldById.get(rule.fieldId);
  if (!field) {
    throw new PivotComputationError(
      "unknownField",
      `Pivot date grouping field "${rule.fieldId}" does not exist.`,
    );
  }
  if (field.kind !== "date" && field.kind !== "date-time") {
    throw new PivotComputationError(
      "invalidDefinition",
      `Pivot field "${rule.fieldId}" is not a date or date-time field.`,
    );
  }
  if (!axisFieldIds.has(rule.fieldId)) {
    throw new PivotComputationError(
      "invalidDefinition",
      `Pivot date grouping field "${rule.fieldId}" is not placed on an axis.`,
    );
  }
}

function replaceGroupedAxisFields(
  fieldIds: readonly PivotFieldId[],
  replacementIdsByFieldId: ReadonlyMap<PivotFieldId, readonly PivotFieldId[]>,
): readonly PivotFieldId[] {
  return fieldIds.flatMap((fieldId) => (
    replacementIdsByFieldId.get(fieldId) ?? [fieldId]
  ));
}

function getPivotDateGroupingFieldName(
  level: PivotDateGroupingLevel,
): string {
  switch (level) {
    case "year":
      return "Years";
    case "quarter":
      return "Quarters";
    case "month":
      return "Months";
    case "day":
      return "Days";
  }
}

function getPivotDateGroupingMemberValue(
  level: PivotDateGroupingLevel,
  parts: ReturnType<typeof getSerialDateParts>,
  levels: readonly PivotDateGroupingLevel[],
): string {
  switch (level) {
    case "year":
      return String(parts.year);
    case "quarter":
      return `Q${Math.ceil(parts.month / 3)}`;
    case "month":
      return getPivotDateGroupingMonthMemberValue(parts.month);
    case "day":
      return levels.length === 1
        ? `${parts.year}-${pad2(parts.month)}-${pad2(parts.day)}`
        : String(parts.day);
  }
}

function getPivotDateGroupingSortRank(
  level: PivotDateGroupingLevel,
  value: string,
): number {
  switch (level) {
    case "year":
      return Number(value);
    case "quarter":
      return Number(value.slice(1));
    case "month":
      return Number(value.slice(DATE_MONTH_MEMBER_PREFIX.length));
    case "day":
      return /^\d+$/.test(value)
        ? Number(value)
        : Number(value.replace(/-/g, ""));
  }
}

function getPivotMonthLabels(locale?: string): readonly string[] {
  const key = locale ?? "";
  const cached = pivotMonthLabelsByLocale.get(key);
  if (cached) return cached;
  const formatter = new Intl.DateTimeFormat(locale, {
    month: "long",
    timeZone: "UTC",
  });
  const labels = Array.from({ length: 12 }, (_, index) => (
    formatter.format(new Date(Date.UTC(2020, index, 1)))
  ));
  pivotMonthLabelsByLocale.set(key, labels);
  return labels;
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

function pad2(value: number): string {
  return String(value).padStart(2, "0");
}

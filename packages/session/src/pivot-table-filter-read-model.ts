import {
  isNumericValue,
  type NumericBackend,
} from "@msheet/core/numeric";
import { formatTemporalInput } from "@msheet/core/temporal";
import type { CellValue } from "@msheet/core/types";
import type {
  PivotAxisItemFilter,
  PivotItemFilter,
  PivotSourceMember,
  PivotSourceFieldKind,
  ResolvedPivotSource,
  ResolvedPivotSourceField,
  SpreadsheetPivotTable,
} from "@msheet/workbook";
import type { SpreadsheetPivotTableFieldCommand } from "./pivot-table-session";

export interface SpreadsheetPivotTableFilterMemberReadModel {
  key: string;
  label: string;
  count: number;
  isBlank: boolean;
}

export interface SpreadsheetPivotTableFilterReadModel {
  isActive: boolean;
  members: readonly SpreadsheetPivotTableFilterMemberReadModel[];
  selectedMemberKeys: readonly string[];
  applyCommand: Extract<
    SpreadsheetPivotTableFieldCommand,
    { kind: "setPivotTableFilterSelection" }
  >;
  clearCommand: Extract<
    SpreadsheetPivotTableFieldCommand,
    { kind: "clearPivotTableFilter" }
  >;
}

export interface SpreadsheetPivotTableAxisItemFilterReadModel {
  isActive: boolean;
  members: readonly SpreadsheetPivotTableFilterMemberReadModel[];
  selectedMemberKeys: readonly string[];
  applyCommand: Extract<
    SpreadsheetPivotTableFieldCommand,
    { kind: "setPivotTableFieldItemFilterSelection" }
  >;
  clearCommand: Extract<
    SpreadsheetPivotTableFieldCommand,
    { kind: "clearPivotTableFieldItemFilter" }
  >;
}

export interface PivotFilterMember
  extends SpreadsheetPivotTableFilterMemberReadModel {
  value: CellValue;
}

export interface PivotFilterMemberFormatOptions {
  dateOrderPreference?: Parameters<typeof formatTemporalInput>[3];
  locale?: string;
}

export function createPivotTableFilterReadModel(
  pivotTable: SpreadsheetPivotTable,
  filter: PivotItemFilter,
  resolved: ResolvedPivotSource,
  numericBackend: NumericBackend,
  formatOptions?: PivotFilterMemberFormatOptions,
): SpreadsheetPivotTableFilterReadModel {
  const members = createPivotFilterMembers(
    resolved,
    filter.fieldId,
    numericBackend,
    formatOptions,
  );
  const selectedMemberKeys = getSelectedPivotFilterMemberKeys(
    filter,
    members,
    numericBackend,
  );
  return {
    isActive: selectedMemberKeys.length !== members.length,
    members: members.map(({ key, label, count, isBlank }) => ({
      key,
      label,
      count,
      isBlank,
    })),
    selectedMemberKeys,
    applyCommand: {
      kind: "setPivotTableFilterSelection",
      pivotTableId: pivotTable.id,
      filterId: filter.id,
      selectedMemberKeys,
    },
    clearCommand: {
      kind: "clearPivotTableFilter",
      pivotTableId: pivotTable.id,
      filterId: filter.id,
    },
  };
}

export function createPivotTableAxisItemFilterReadModel(
  pivotTable: SpreadsheetPivotTable,
  fieldId: string,
  filter: PivotAxisItemFilter | undefined,
  resolved: ResolvedPivotSource,
  numericBackend: NumericBackend,
  formatOptions?: PivotFilterMemberFormatOptions,
): SpreadsheetPivotTableAxisItemFilterReadModel {
  const members = createPivotFilterMembers(
    resolved,
    fieldId,
    numericBackend,
    formatOptions,
  );
  return createAxisItemFilterReadModel(
    pivotTable,
    fieldId,
    filter,
    members,
    numericBackend,
  );
}

export function createPivotTableAxisItemFilterReadModelFromMembers(
  pivotTable: SpreadsheetPivotTable,
  fieldId: string,
  filter: PivotAxisItemFilter | undefined,
  sourceFields: readonly ResolvedPivotSourceField[],
  sourceMembers: readonly PivotSourceMember[],
  numericBackend: NumericBackend,
  formatOptions?: PivotFilterMemberFormatOptions,
): SpreadsheetPivotTableAxisItemFilterReadModel {
  const fieldKind = sourceFields.find((field) => field.id === fieldId)?.kind
    ?? "mixed";
  const members = sourceMembers
    .filter((member) => member.fieldId === fieldId)
    .map((member): PivotFilterMember => ({
      key: createPivotFilterMemberKey(member.value, numericBackend),
      value: member.value,
      label: formatPivotFilterMemberLabel(
        member.value,
        numericBackend,
        fieldKind,
        formatOptions,
      ),
      count: member.count,
      isBlank: member.value === null,
    }));
  return createAxisItemFilterReadModel(
    pivotTable,
    fieldId,
    filter,
    members,
    numericBackend,
  );
}

function createAxisItemFilterReadModel(
  pivotTable: SpreadsheetPivotTable,
  fieldId: string,
  filter: PivotAxisItemFilter | undefined,
  members: readonly PivotFilterMember[],
  numericBackend: NumericBackend,
): SpreadsheetPivotTableAxisItemFilterReadModel {
  const selectedMemberKeys = filter
    ? getSelectedPivotFilterMemberKeys(filter, members, numericBackend)
    : members.map((member) => member.key);
  return {
    isActive: Boolean(
      filter
      && selectedMemberKeys.length !== members.length,
    ),
    members: members.map(({ key, label, count, isBlank }) => ({
      key,
      label,
      count,
      isBlank,
    })),
    selectedMemberKeys,
    applyCommand: {
      kind: "setPivotTableFieldItemFilterSelection",
      pivotTableId: pivotTable.id,
      fieldId,
      selectedMemberKeys,
    },
    clearCommand: {
      kind: "clearPivotTableFieldItemFilter",
      pivotTableId: pivotTable.id,
      fieldId,
    },
  };
}

export function createPivotFilterMembers(
  resolved: ResolvedPivotSource,
  fieldId: string,
  numericBackend: NumericBackend,
  formatOptions?: PivotFilterMemberFormatOptions,
): PivotFilterMember[] {
  const fieldKind = resolved.fields.find((field) => field.id === fieldId)?.kind
    ?? "mixed";
  const members: PivotFilterMember[] = [];
  const memberByKey = new Map<string, PivotFilterMember>();
  for (const record of resolved.records) {
    const value = record[fieldId] ?? null;
    const key = createPivotFilterMemberKey(value, numericBackend);
    const existing = memberByKey.get(key);
    if (existing) {
      existing.count += 1;
      continue;
    }
    const member: PivotFilterMember = {
      key,
      value,
      label: formatPivotFilterMemberLabel(
        value,
        numericBackend,
        fieldKind,
        formatOptions,
      ),
      count: 1,
      isBlank: value === null,
    };
    memberByKey.set(key, member);
    members.push(member);
  }
  return members;
}

export function getSelectedPivotFilterMemberKeys(
  filter: PivotItemFilter | PivotAxisItemFilter,
  members: readonly PivotFilterMember[],
  numericBackend: NumericBackend,
): string[] {
  const filterItemKeys = new Set(
    filter.items.map((item) => createPivotFilterMemberKey(item, numericBackend)),
  );
  return members
    .filter((member) => (
      filter.mode === "include"
        ? filterItemKeys.has(member.key)
        : !filterItemKeys.has(member.key)
    ))
    .map((member) => member.key);
}

function createPivotFilterMemberKey(
  value: CellValue,
  numericBackend: NumericBackend,
): string {
  if (value === null) return "blank";
  if (isNumericValue(value)) {
    return `number:${numericBackend.toCanonicalString(value)}`;
  }
  if (typeof value === "string") return `string:${value.length}:${value}`;
  if (typeof value === "boolean") {
    return `boolean:${value ? "true" : "false"}`;
  }
  return `error:${value.type}`;
}

function formatPivotFilterMemberLabel(
  value: CellValue,
  numericBackend: NumericBackend,
  fieldKind: PivotSourceFieldKind,
  formatOptions?: PivotFilterMemberFormatOptions,
): string {
  if (value === null) return "";
  if (isNumericValue(value)) {
    const numericValue = numericBackend.toApproxNumber(value);
    if (
      fieldKind === "date"
      || fieldKind === "date-time"
      || fieldKind === "time"
    ) {
      return formatTemporalInput(
        numericValue,
        fieldKind,
        formatOptions?.locale,
        formatOptions?.dateOrderPreference,
      );
    }
    return String(numericValue);
  }
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  if (typeof value === "string") return value;
  return value.toString();
}

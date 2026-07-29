import type { NumericBackend } from "@msheet/core/numeric";
import type { CellValue } from "@msheet/core/types";

export type PivotFieldId = string;
export type PivotFilterId = string;
export type PivotMeasureId = string;
export type PivotMemberId = string;

export type PivotSourceFieldKind =
  | "blank"
  | "boolean"
  | "date"
  | "date-time"
  | "mixed"
  | "number"
  | "text"
  | "time";

export interface PivotSourceField {
  id: PivotFieldId;
  name: string;
  kind?: PivotSourceFieldKind;
}

export interface PivotRecord {
  readonly [fieldId: PivotFieldId]: CellValue | undefined;
}

export type PivotAggregation =
  | "sum"
  | "count"
  | "countNumbers"
  | "average"
  | "min"
  | "max";

export interface PivotMeasure {
  id: PivotMeasureId;
  sourceFieldId: PivotFieldId;
  caption: string;
  summarizeBy: PivotAggregation;
}

export type PivotItemFilterMode = "include" | "exclude";

export interface PivotItemFilter {
  id: PivotFilterId;
  kind: "items";
  fieldId: PivotFieldId;
  mode: PivotItemFilterMode;
  items: readonly CellValue[];
}

export type PivotFilter = PivotItemFilter;

export interface PivotDefinition {
  rowFieldIds: readonly PivotFieldId[];
  columnFieldIds: readonly PivotFieldId[];
  filters: readonly PivotFilter[];
  measures: readonly PivotMeasure[];
}

export interface ComputePivotResultInput {
  fields: readonly PivotSourceField[];
  records: readonly PivotRecord[];
  definition: PivotDefinition;
  numericBackend?: NumericBackend;
}

export interface PivotMemberReference {
  fieldId: PivotFieldId;
  memberId: PivotMemberId;
  value: CellValue;
}

export interface PivotMemberNode {
  id: PivotMemberId;
  fieldId: PivotFieldId;
  value: CellValue;
  recordCount: number;
  children: readonly PivotMemberNode[];
}

export interface PivotSemanticCoordinates {
  row: readonly PivotMemberReference[];
  column: readonly PivotMemberReference[];
  measureId: PivotMeasureId;
}

export type PivotResultValueRole =
  | "value"
  | "rowGrandTotal"
  | "columnGrandTotal"
  | "grandTotal";

export interface PivotResultCell {
  value: CellValue;
  role: PivotResultValueRole;
  coordinates: PivotSemanticCoordinates;
  sourceRecordCount: number;
  nonBlankValueCount: number;
  numericValueCount: number;
}

export interface PivotResult {
  rowTree: readonly PivotMemberNode[];
  columnTree: readonly PivotMemberNode[];
  measures: readonly PivotMeasure[];
  cells: readonly PivotResultCell[];
  sourceRecordCount: number;
  includedRecordCount: number;
}

export type PivotComputationErrorCode =
  | "invalidDefinition"
  | "duplicateField"
  | "duplicateFilter"
  | "duplicateMeasure"
  | "missingMeasure"
  | "unknownField"
  | "unsupportedAggregation"
  | "unsupportedFilter";

export class PivotComputationError extends Error {
  constructor(
    public readonly code: PivotComputationErrorCode,
    message: string,
  ) {
    super(message);
    this.name = "PivotComputationError";
  }
}

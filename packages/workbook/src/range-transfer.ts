import {
  cloneConditionalFormatRule,
  cloneConditionalFormatRules,
  normalizeConditionalFormatRule,
} from "@msheet/conditional-formatting";
import { cloneBorderEdges } from "@msheet/core/borders";
import type {
  ConditionalFormatRule,
  DataValidationRule,
  Worksheet,
} from "@msheet/core/types";
import {
  cloneDataValidationRule,
  cloneDataValidationRules,
  normalizeDataValidationRule,
} from "./data-validation";
import type { SpreadsheetDocumentState } from "./document-state";
import type { DocumentSnapshot } from "./document-snapshot";
import type { WorkbookDocument } from "./workbook-kernel-shared";

/** The durable owner of a top-level Workbook field. */
export type WorkbookRangeFieldOwnership =
  | "identity"
  | "metadata"
  | "dimension"
  | "range"
  | "reference"
  | "container";

/** Operations for which every top-level field must have an explicit policy. */
export type WorkbookRangeMutationOperation =
  | "transfer"
  | "referenceMove"
  | "history";

/**
 * Closed set of decisions used by the Worksheet and document field policies.
 *
 * Some decisions only make sense for one operation. Keeping one closed union
 * makes additions intentional while the exhaustive operation record prevents
 * a field from omitting any decision.
 */
export type WorkbookRangeMutationDisposition =
  | "transfer"
  | "cell-contract"
  | "worksheet-contract"
  | "rewrite"
  | "rewrite-with-guard"
  | "guard"
  | "exclude"
  | "preserve"
  | "range-snapshot"
  | "document-snapshot";

type WorkbookRangeFieldPolicy = {
  ownership: WorkbookRangeFieldOwnership;
  operations: Record<
    WorkbookRangeMutationOperation,
    WorkbookRangeMutationDisposition
  >;
};

type WorksheetRangeFieldPolicy = {
  [Field in keyof Worksheet]-?: WorkbookRangeFieldPolicy;
};

/**
 * Canonical ownership and mutation decision for every top-level Worksheet
 * field. Adding a Worksheet field fails compilation until it is classified.
 *
 * `merges` are deliberately guarded out of range transfer. Spill metadata is
 * not a parallel Worksheet store: it travels (or does not travel) through the
 * exhaustive CellData contract owned by `cell-transfer.ts`.
 */
export const WORKBOOK_WORKSHEET_RANGE_FIELD_POLICY = {
  id: {
    ownership: "identity",
    operations: { transfer: "exclude", referenceMove: "exclude", history: "document-snapshot" },
  },
  name: {
    ownership: "identity",
    operations: { transfer: "exclude", referenceMove: "exclude", history: "document-snapshot" },
  },
  visibility: {
    ownership: "metadata",
    operations: { transfer: "exclude", referenceMove: "exclude", history: "document-snapshot" },
  },
  showGridlines: {
    ownership: "metadata",
    operations: { transfer: "exclude", referenceMove: "exclude", history: "document-snapshot" },
  },
  tabColor: {
    ownership: "metadata",
    operations: { transfer: "exclude", referenceMove: "exclude", history: "document-snapshot" },
  },
  gridRows: {
    ownership: "dimension",
    operations: { transfer: "exclude", referenceMove: "exclude", history: "range-snapshot" },
  },
  gridCols: {
    ownership: "dimension",
    operations: { transfer: "exclude", referenceMove: "exclude", history: "range-snapshot" },
  },
  cells: {
    ownership: "range",
    operations: { transfer: "cell-contract", referenceMove: "rewrite", history: "range-snapshot" },
  },
  borderEdges: {
    ownership: "range",
    operations: { transfer: "transfer", referenceMove: "exclude", history: "document-snapshot" },
  },
  merges: {
    ownership: "range",
    operations: { transfer: "guard", referenceMove: "guard", history: "document-snapshot" },
  },
  columnWidths: {
    ownership: "range",
    operations: { transfer: "transfer", referenceMove: "exclude", history: "document-snapshot" },
  },
  rowHeights: {
    ownership: "range",
    operations: { transfer: "exclude", referenceMove: "exclude", history: "document-snapshot" },
  },
  hiddenColumns: {
    ownership: "range",
    operations: { transfer: "exclude", referenceMove: "exclude", history: "document-snapshot" },
  },
  hiddenRows: {
    ownership: "range",
    operations: { transfer: "exclude", referenceMove: "exclude", history: "document-snapshot" },
  },
  filteredRows: {
    ownership: "range",
    operations: { transfer: "exclude", referenceMove: "exclude", history: "document-snapshot" },
  },
  rowGroups: {
    ownership: "reference",
    operations: { transfer: "exclude", referenceMove: "exclude", history: "document-snapshot" },
  },
  columnGroups: {
    ownership: "reference",
    operations: { transfer: "exclude", referenceMove: "exclude", history: "document-snapshot" },
  },
  frozenRows: {
    ownership: "reference",
    operations: { transfer: "exclude", referenceMove: "exclude", history: "document-snapshot" },
  },
  frozenColumns: {
    ownership: "reference",
    operations: { transfer: "exclude", referenceMove: "exclude", history: "document-snapshot" },
  },
  filters: {
    ownership: "reference",
    operations: { transfer: "exclude", referenceMove: "guard", history: "document-snapshot" },
  },
  conditionalFormats: {
    ownership: "reference",
    operations: { transfer: "transfer", referenceMove: "rewrite", history: "document-snapshot" },
  },
  dataValidationRules: {
    ownership: "reference",
    operations: { transfer: "transfer", referenceMove: "rewrite", history: "document-snapshot" },
  },
  printSettings: {
    ownership: "reference",
    operations: { transfer: "exclude", referenceMove: "exclude", history: "document-snapshot" },
  },
  protection: {
    ownership: "reference",
    operations: { transfer: "exclude", referenceMove: "exclude", history: "document-snapshot" },
  },
} as const satisfies WorksheetRangeFieldPolicy;

type DocumentRangeFieldPolicy = {
  [Field in keyof WorkbookDocument]-?: WorkbookRangeFieldPolicy;
};

/** Exhaustive policy for every canonical WorkbookDocument field. */
export const WORKBOOK_DOCUMENT_RANGE_FIELD_POLICY = {
  sheets: {
    ownership: "container",
    operations: { transfer: "worksheet-contract", referenceMove: "worksheet-contract", history: "document-snapshot" },
  },
  sheetOrder: {
    ownership: "identity",
    operations: { transfer: "exclude", referenceMove: "exclude", history: "document-snapshot" },
  },
  namedRanges: {
    ownership: "reference",
    operations: { transfer: "exclude", referenceMove: "rewrite", history: "document-snapshot" },
  },
  tables: {
    ownership: "reference",
    operations: { transfer: "exclude", referenceMove: "rewrite-with-guard", history: "document-snapshot" },
  },
  pivotSources: {
    ownership: "reference",
    operations: { transfer: "exclude", referenceMove: "rewrite", history: "document-snapshot" },
  },
  pivotTables: {
    ownership: "reference",
    operations: { transfer: "exclude", referenceMove: "exclude", history: "document-snapshot" },
  },
  sheetObjects: {
    ownership: "reference",
    operations: { transfer: "exclude", referenceMove: "rewrite", history: "document-snapshot" },
  },
  config: {
    ownership: "dimension",
    operations: { transfer: "exclude", referenceMove: "exclude", history: "document-snapshot" },
  },
  locale: {
    ownership: "metadata",
    operations: { transfer: "exclude", referenceMove: "exclude", history: "preserve" },
  },
  functionLanguage: {
    ownership: "metadata",
    operations: { transfer: "exclude", referenceMove: "exclude", history: "preserve" },
  },
  dateOrderPreference: {
    ownership: "metadata",
    operations: { transfer: "exclude", referenceMove: "exclude", history: "preserve" },
  },
  decimalSeparator: {
    ownership: "metadata",
    operations: { transfer: "exclude", referenceMove: "exclude", history: "preserve" },
  },
  thousandsSeparator: {
    ownership: "metadata",
    operations: { transfer: "exclude", referenceMove: "exclude", history: "preserve" },
  },
  currencySymbol: {
    ownership: "metadata",
    operations: { transfer: "exclude", referenceMove: "exclude", history: "preserve" },
  },
  customColors: {
    ownership: "metadata",
    operations: { transfer: "exclude", referenceMove: "exclude", history: "preserve" },
  },
} as const satisfies DocumentRangeFieldPolicy;

type AreTypesEqual<Left, Right> =
  [Left] extends [Right]
    ? [Right] extends [Left] ? true : false
    : false;

type AssertTrue<Condition extends true> = Condition;

type DocumentHistorySnapshotField = {
  [Field in keyof typeof WORKBOOK_DOCUMENT_RANGE_FIELD_POLICY]:
    typeof WORKBOOK_DOCUMENT_RANGE_FIELD_POLICY[Field]["operations"]["history"] extends "document-snapshot"
      ? Field
      : never;
}[keyof typeof WORKBOOK_DOCUMENT_RANGE_FIELD_POLICY];

type DocumentSnapshotFieldParity = AssertTrue<
  AreTypesEqual<DocumentHistorySnapshotField, keyof DocumentSnapshot>
>;

type RuntimeDocumentStateFieldParity = AssertTrue<
  AreTypesEqual<keyof SpreadsheetDocumentState, keyof DocumentSnapshot>
>;

type WorksheetField = keyof typeof WORKBOOK_WORKSHEET_RANGE_FIELD_POLICY;

type WorksheetFieldsWithDisposition<
  Operation extends WorkbookRangeMutationOperation,
  Disposition extends WorkbookRangeMutationDisposition,
> = {
  [Field in WorksheetField]:
    typeof WORKBOOK_WORKSHEET_RANGE_FIELD_POLICY[Field]["operations"][Operation] extends Disposition
      ? Field
      : never;
}[WorksheetField];

/** All Worksheet stores currently represented by a generic range transfer. */
export type WorkbookRangeTransferField = WorksheetFieldsWithDisposition<
  "transfer",
  "transfer" | "cell-contract"
>;

type WorkbookCellContractField = WorksheetFieldsWithDisposition<
  "transfer",
  "cell-contract"
>;

type WorkbookDirectRangeTransferField = WorksheetFieldsWithDisposition<
  "transfer",
  "transfer"
>;

type WorkbookRangeTransferFieldValue<
  Field extends WorkbookRangeTransferField,
  CellPayload,
> = Field extends "cells"
  ? Record<string, CellPayload | null>
  : Field extends "columnWidths"
    ? Record<number, number | null>
    : Exclude<Worksheet[Field], undefined>;

/**
 * Format-neutral transferable Worksheet stores. Cell payloads remain generic
 * so Session can add its calculated/materialized clipboard projection without
 * moving clipboard ownership into Workbook.
 */
export type WorkbookRangeTransferPayload<CellPayload> = {
  [Field in WorkbookCellContractField]-?: WorkbookRangeTransferFieldValue<
    Field,
    CellPayload
  >;
} & {
  [Field in WorkbookDirectRangeTransferField]?: WorkbookRangeTransferFieldValue<
    Field,
    CellPayload
  >;
};

/**
 * Every transferable field is a required builder input. Values may be
 * undefined so callers can preserve optional serialization, but classifying a
 * new field as transferable makes every builder call fail until it supplies
 * that field.
 */
export type WorkbookRangeTransferBuilderInput<CellPayload> = {
  [Field in WorkbookRangeTransferField]-?:
    | WorkbookRangeTransferFieldValue<Field, CellPayload>
    | undefined;
};

type RuntimeRangeTransferCloner = (
  value: unknown,
  cloneCell: (cell: unknown | null) => unknown | null,
) => unknown;

/** Runtime companion to the transfer policy; exhaustive over transfer keys. */
const WORKBOOK_RANGE_TRANSFER_FIELD_CLONERS = {
  cells: (value, cloneCell) => Object.fromEntries(
    Object.entries(value as Record<string, unknown | null>)
      .map(([key, cell]) => [key, cloneCell(cell)]),
  ),
  borderEdges: (value) => cloneBorderEdges(
    value as NonNullable<Worksheet["borderEdges"]>,
  ),
  conditionalFormats: (value) => cloneConditionalFormatRules(
    value as NonNullable<Worksheet["conditionalFormats"]>,
  ),
  dataValidationRules: (value) => cloneDataValidationRules(
    value as NonNullable<Worksheet["dataValidationRules"]>,
  ),
  columnWidths: (value) => ({
    ...(value as Record<number, number | null>),
  }),
} satisfies Record<WorkbookRangeTransferField, RuntimeRangeTransferCloner>;

const WORKBOOK_RANGE_TRANSFER_FIELDS = Object.keys(
  WORKBOOK_RANGE_TRANSFER_FIELD_CLONERS,
) as WorkbookRangeTransferField[];

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

function areRuntimeValuesEqual(left: unknown, right: unknown): boolean {
  if (Object.is(left, right)) return true;
  if (Array.isArray(left) || Array.isArray(right)) {
    return Array.isArray(left)
      && Array.isArray(right)
      && left.length === right.length
      && left.every((value, index) => areRuntimeValuesEqual(value, right[index]));
  }
  if (!isRecord(left) || !isRecord(right)) return false;
  const leftKeys = Object.keys(left);
  const rightKeys = Object.keys(right);
  return leftKeys.length === rightKeys.length
    && leftKeys.every((key) => Object.prototype.hasOwnProperty.call(right, key)
      && areRuntimeValuesEqual(left[key], right[key]));
}

function isRuntimeConditionalFormatRule(
  value: unknown,
): value is ConditionalFormatRule {
  if (!isRecord(value)) return false;
  try {
    const cloned = cloneConditionalFormatRule(value as unknown as ConditionalFormatRule);
    const normalized = normalizeConditionalFormatRule(cloned, cloned.priority);
    return normalized !== null
      && areRuntimeValuesEqual(value, cloned)
      && areRuntimeValuesEqual(cloned, normalized);
  } catch {
    return false;
  }
}

function isRuntimeDataValidationRule(
  value: unknown,
): value is DataValidationRule {
  if (!isRecord(value)) return false;
  try {
    const cloned = cloneDataValidationRule(value as unknown as DataValidationRule);
    const normalized = normalizeDataValidationRule(cloned, cloned.id);
    return normalized !== null
      && areRuntimeValuesEqual(value, cloned)
      && areRuntimeValuesEqual(cloned, normalized);
  } catch {
    return false;
  }
}

function isRuntimeBorderEdges(value: unknown): boolean {
  if (!isRecord(value)) return false;
  try {
    const hasCanonicalKeys = Object.keys(value).every((key) => {
      const match = /^[hv]:(0|[1-9]\d*):(0|[1-9]\d*)$/.exec(key);
      return Boolean(
        match
        && Number.isSafeInteger(Number(match[1]))
        && Number.isSafeInteger(Number(match[2])),
      );
    });
    if (!hasCanonicalKeys) return false;
    const cloned = cloneBorderEdges(
      value as unknown as NonNullable<Worksheet["borderEdges"]>,
    );
    // JSON omits an absent edge contribution, while the domain normalizer
    // creates an own property with value undefined. Accept both canonical
    // representations without accepting null, extra fields or changed styles.
    for (const [key, edge] of Object.entries(cloned)) {
      const original = value[key];
      if (!isRecord(original)) return false;
      for (const side of ["start", "end"] as const)
        if (!Object.prototype.hasOwnProperty.call(original, side) && edge[side] === undefined) delete edge[side];
    }
    return areRuntimeValuesEqual(value, cloned);
  } catch {
    return false;
  }
}

function isRuntimeColumnWidths(value: unknown): boolean {
  return isRecord(value) && Object.entries(value).every(([key, width]) => (
    /^(0|[1-9]\d*)$/.test(key)
    && Number.isSafeInteger(Number(key))
    && (
      width === null
      || (typeof width === "number" && Number.isFinite(width))
    )
  ));
}

/**
 * Total JavaScript-runtime guard for the stores owned by a generic range
 * transfer. Store-specific cloning and normalization stay with their owning
 * domains so Session and other hosts do not duplicate CF/DV discriminants.
 */
export function isWorkbookRangeTransferPayload<CellPayload>(
  value: unknown,
  isCell: (cell: unknown) => cell is CellPayload,
): value is WorkbookRangeTransferPayload<CellPayload> {
  try {
    if (!isRecord(value) || !isRecord(value.cells)) return false;
    if (!Object.values(value.cells).every((cell) => cell === null || isCell(cell))) {
      return false;
    }
    if (value.borderEdges !== undefined && !isRuntimeBorderEdges(value.borderEdges)) {
      return false;
    }
    if (
      value.conditionalFormats !== undefined
      && (
        !Array.isArray(value.conditionalFormats)
        || !value.conditionalFormats.every(isRuntimeConditionalFormatRule)
      )
    ) return false;
    if (
      value.dataValidationRules !== undefined
      && (
        !Array.isArray(value.dataValidationRules)
        || !value.dataValidationRules.every(isRuntimeDataValidationRule)
      )
    ) return false;
    return value.columnWidths === undefined
      || isRuntimeColumnWidths(value.columnWidths);
  } catch {
    return false;
  }
}

/** Builds the canonical envelope while omitting undefined optional stores. */
export function buildWorkbookRangeTransferPayload<CellPayload>(
  input: WorkbookRangeTransferBuilderInput<CellPayload>,
): WorkbookRangeTransferPayload<CellPayload> {
  const result: Partial<Record<WorkbookRangeTransferField, unknown>> = {};
  for (const field of WORKBOOK_RANGE_TRANSFER_FIELDS) {
    const value = input[field];
    if (value !== undefined) result[field] = value;
  }
  result.cells ??= {};
  return result as WorkbookRangeTransferPayload<CellPayload>;
}

/** Deeply clones every store enumerated by the range-transfer policy. */
export function cloneWorkbookRangeTransferPayload<CellPayload>(
  payload: WorkbookRangeTransferPayload<CellPayload>,
  cloneCell: (cell: CellPayload | null) => CellPayload | null,
): WorkbookRangeTransferPayload<CellPayload> {
  const input = {} as WorkbookRangeTransferBuilderInput<CellPayload>;
  const runtimeCloneCell = cloneCell as (
    cell: unknown | null,
  ) => unknown | null;
  for (const field of WORKBOOK_RANGE_TRANSFER_FIELDS) {
    const value = payload[field];
    input[field] = value === undefined
      ? undefined
      : WORKBOOK_RANGE_TRANSFER_FIELD_CLONERS[field](
          value,
          runtimeCloneCell,
        ) as never;
  }
  return buildWorkbookRangeTransferPayload(input);
}

export type WorkbookMutationEffect =
  | {
      kind: "worksheet-fields";
      fields: readonly (keyof Worksheet)[];
    }
  | {
      kind: "document-fields";
      fields: readonly (
        keyof SpreadsheetDocumentState
        & (DocumentSnapshotFieldParity extends true ? unknown : never)
        & (RuntimeDocumentStateFieldParity extends true ? unknown : never)
      )[];
    };

export type WorkbookMutationHistoryScope = "cell-range" | "document";

export type WorkbookRangeMutationEffectOperation =
  | "fillCopy"
  | "fillSeries"
  | "clearContent"
  | "clearFormatting"
  | "clearAll";

/**
 * Exact stores written by the current range mutators. This is deliberately a
 * runtime effect registry, not an exhaustive Worksheet-field policy: adding a
 * Worksheet store does not imply that fill or clear knows how to mutate it.
 */
const WORKBOOK_RANGE_MUTATION_EFFECT_FIELDS = {
  fillCopy: [
    "cells",
    "borderEdges",
    "conditionalFormats",
    "dataValidationRules",
  ],
  fillSeries: [
    "cells",
    "borderEdges",
    "conditionalFormats",
    "dataValidationRules",
  ],
  clearContent: ["cells"],
  clearFormatting: ["cells", "borderEdges", "conditionalFormats"],
  clearAll: [
    "cells",
    "borderEdges",
    "conditionalFormats",
    "dataValidationRules",
  ],
} as const satisfies Record<
  WorkbookRangeMutationEffectOperation,
  readonly (keyof Worksheet)[]
>;

/**
 * Returns the Worksheet stores directly written by a declared range mutation.
 * Recalculated stores are intentionally omitted: restoring their direct inputs
 * is responsible for recalculating them through the normal Workbook pipeline.
 */
export function getWorkbookRangeMutationEffect(
  operation: WorkbookRangeMutationEffectOperation,
): WorkbookMutationEffect {
  return {
    kind: "worksheet-fields",
    fields: [...WORKBOOK_RANGE_MUTATION_EFFECT_FIELDS[operation]],
  };
}

/**
 * Chooses sparse history only for a known, non-empty set of Worksheet fields
 * covered by CellRangeSnapshot. Unknown/malformed effects fail closed to the
 * full document history path.
 */
export function getWorkbookMutationHistoryScope(
  effect: unknown,
): WorkbookMutationHistoryScope {
  if (!effect || typeof effect !== "object") return "document";
  const candidate = effect as { kind?: unknown; fields?: unknown };
  if (
    candidate.kind !== "worksheet-fields"
    || !Array.isArray(candidate.fields)
    || candidate.fields.length === 0
  ) {
    return "document";
  }
  for (const field of candidate.fields) {
    if (
      typeof field !== "string"
      || !Object.prototype.hasOwnProperty.call(
        WORKBOOK_WORKSHEET_RANGE_FIELD_POLICY,
        field,
      )
    ) {
      return "document";
    }
    const policy = WORKBOOK_WORKSHEET_RANGE_FIELD_POLICY[
      field as WorksheetField
    ];
    if (policy.operations.history !== "range-snapshot") {
      return "document";
    }
  }
  return "cell-range";
}

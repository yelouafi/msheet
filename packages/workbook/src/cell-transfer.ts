import { cloneCellFormat } from "@msheet/core/cell-format";
import type {
  CellData,
  CellHyperlink,
  CellSource,
} from "@msheet/core/types";
import { clonePivotCellValue } from "./pivot/value";
import { cloneCellCommentThread } from "./threaded-comments";
import type { CellWrite, CellWriteBase } from "./workbook-kernel-shared";

export type CellDataMutationOperation =
  | "clone"
  | "copy"
  | "cut"
  | "fillCopy"
  | "fillSeries"
  | "sort"
  | "structural"
  | "clearContent"
  | "clearFormatting"
  | "clearAll"
  | "history"
  | "materialize";

export type WorkbookCellMutationDisposition =
  | "translate"
  | "copy"
  | "copy-or-recalculate"
  | "generate"
  | "recalculate"
  | "materialize"
  | "preserve"
  | "clear"
  | "exclude";

type CellDataFieldPolicy = {
  [Field in keyof CellData]-?: {
    operations: Record<CellDataMutationOperation, WorkbookCellMutationDisposition>;
    clone: (value: CellData[Field]) => CellData[Field];
    clear: () => undefined extends CellData[Field]
      ? CellData[Field] | undefined
      : CellData[Field];
  };
};

function cloneCellHyperlink(
  hyperlink: CellHyperlink | undefined,
): CellHyperlink | undefined {
  if (!hyperlink) return undefined;
  return hyperlink.kind === "range"
    ? {
        ...hyperlink,
        range: {
          start: { ...hyperlink.range.start },
          end: { ...hyperlink.range.end },
        },
      }
    : { ...hyperlink };
}

/**
 * Canonical mutation decision for every durable field owned by `CellData`.
 *
 * This mapped descriptor is deliberately exhaustive: adding a field to
 * `CellData` fails the Workbook build until its transfer behavior and clone
 * implementation are declared here. The descriptor is also the runtime
 * implementation behind every helper below, rather than documentation only.
 */
export const WORKBOOK_CELL_MUTATION_FIELD_POLICY = {
  input: {
    operations: {
      clone: "copy",
      copy: "translate",
      cut: "translate",
      fillCopy: "translate",
      fillSeries: "generate",
      sort: "translate",
      structural: "translate",
      clearContent: "clear",
      clearFormatting: "preserve",
      clearAll: "clear",
      history: "copy",
      materialize: "translate",
    },
    clone: (value) => value,
    clear: () => "",
  },
  value: {
    operations: {
      clone: "copy",
      copy: "recalculate",
      cut: "recalculate",
      fillCopy: "recalculate",
      fillSeries: "recalculate",
      sort: "copy-or-recalculate",
      structural: "copy-or-recalculate",
      clearContent: "clear",
      clearFormatting: "preserve",
      clearAll: "clear",
      history: "copy",
      materialize: "materialize",
    },
    clone: (value) => clonePivotCellValue(value),
    clear: () => null,
  },
  source: {
    operations: {
      clone: "copy",
      copy: "recalculate",
      cut: "recalculate",
      fillCopy: "recalculate",
      fillSeries: "recalculate",
      sort: "copy-or-recalculate",
      structural: "copy-or-recalculate",
      clearContent: "clear",
      clearFormatting: "preserve",
      clearAll: "clear",
      history: "copy",
      materialize: "materialize",
    },
    clone: (value) => value ? { ...value } : undefined,
    clear: () => undefined,
  },
  format: {
    operations: {
      clone: "copy",
      copy: "copy",
      cut: "copy",
      fillCopy: "copy",
      fillSeries: "copy",
      sort: "copy",
      structural: "copy",
      clearContent: "preserve",
      clearFormatting: "clear",
      clearAll: "clear",
      history: "copy",
      materialize: "copy",
    },
    clone: (value) => cloneCellFormat(value),
    clear: () => undefined,
  },
  spill: {
    operations: {
      clone: "copy",
      copy: "exclude",
      cut: "exclude",
      fillCopy: "exclude",
      fillSeries: "exclude",
      sort: "exclude",
      structural: "translate",
      clearContent: "clear",
      clearFormatting: "preserve",
      clearAll: "clear",
      history: "copy",
      materialize: "exclude",
    },
    clone: (value) => value?.kind === "child"
      ? { kind: "child", anchor: { ...value.anchor } }
      : value?.kind === "anchor"
        ? { kind: "anchor", width: value.width, height: value.height }
        : undefined,
    clear: () => undefined,
  },
  hyperlink: {
    operations: {
      clone: "copy",
      copy: "copy",
      cut: "copy",
      fillCopy: "copy",
      fillSeries: "preserve",
      sort: "copy",
      structural: "translate",
      clearContent: "clear",
      clearFormatting: "preserve",
      clearAll: "clear",
      history: "copy",
      materialize: "copy",
    },
    clone: (value) => cloneCellHyperlink(value),
    clear: () => undefined,
  },
  note: {
    operations: {
      clone: "copy",
      copy: "copy",
      cut: "copy",
      fillCopy: "copy",
      fillSeries: "preserve",
      sort: "copy",
      structural: "copy",
      clearContent: "clear",
      clearFormatting: "preserve",
      clearAll: "clear",
      history: "copy",
      materialize: "copy",
    },
    clone: (value) => value ? { ...value } : undefined,
    clear: () => undefined,
  },
  commentThread: {
    operations: {
      clone: "copy",
      copy: "copy",
      cut: "copy",
      fillCopy: "copy",
      fillSeries: "preserve",
      sort: "copy",
      structural: "copy",
      clearContent: "clear",
      clearFormatting: "preserve",
      clearAll: "clear",
      history: "copy",
      materialize: "copy",
    },
    clone: (value) => cloneCellCommentThread(value),
    clear: () => undefined,
  },
} satisfies CellDataFieldPolicy;

type CellDataField = keyof typeof WORKBOOK_CELL_MUTATION_FIELD_POLICY;

type CellDataFieldsWithDisposition<
  Operation extends CellDataMutationOperation,
  Disposition extends WorkbookCellMutationDisposition,
> = {
  [Field in CellDataField]:
    typeof WORKBOOK_CELL_MUTATION_FIELD_POLICY[Field]["operations"][Operation] extends Disposition
      ? Field
      : never;
}[CellDataField];

type WorkbookCellTransferOperation = "copy" | "cut" | "fillCopy";

export type WorkbookCellTransferField<
  Operation extends WorkbookCellTransferOperation = "copy",
> = CellDataFieldsWithDisposition<
  Operation,
  "translate" | "copy"
>;

type AreTypesEqual<Left, Right> =
  [Left] extends [Right]
    ? [Right] extends [Left] ? true : false
    : false;

type AssertTrue<Condition extends true> = Condition;

type TransferOperationFieldParity = AssertTrue<
  AreTypesEqual<WorkbookCellTransferField<"copy">, WorkbookCellTransferField<"cut">> extends true
    ? AreTypesEqual<WorkbookCellTransferField<"copy">, WorkbookCellTransferField<"fillCopy">>
    : false
>;

type FullCloneAndHistoryFieldParity = AssertTrue<
  AreTypesEqual<CellDataFieldsWithDisposition<"clone", "copy">, CellDataField> extends true
    ? AreTypesEqual<CellDataFieldsWithDisposition<"history", "copy">, CellDataField>
    : false
>;

/** Cell fields that travel during an ordinary copy/fill/clipboard transfer. */
export type WorkbookCellTransferPayload = Pick<CellData, WorkbookCellTransferField>
  & (TransferOperationFieldParity extends true ? unknown : never);

type WorkbookCellMaterializationField = CellDataFieldsWithDisposition<
  "materialize",
  "materialize"
>;

/**
 * Explicit calculated-value projection for cells that cannot be reconstructed
 * by parsing their input (for example, materialized generated Pivot output).
 */
export type WorkbookCellMaterialization = Omit<
  Pick<CellData, WorkbookCellMaterializationField>,
  "source"
> & {
  source?: Exclude<CellSource, { kind: "formula" }>;
};

export interface ApplyWorkbookCellTransferPayloadOptions {
  /** Translated/rewritten destination input. Defaults to the captured input. */
  input?: string;
}

export type WorkbookCellTransferWriteOptions =
  | {
      /** Translated/rewritten destination input. Defaults to payload.input. */
      input?: string;
      formulaMode?: "user" | "canonical";
      materialization?: undefined;
    }
  | {
      /** Destination input retained alongside the explicit calculated value. */
      input?: string;
      formulaMode?: never;
      /** Value/source projection used without parsing the payload input. */
      materialization: WorkbookCellMaterialization;
    };

type TransferCellWrite = Extract<CellWrite, { kind: "transfer" }>;

const CELL_DATA_FIELDS = Object.keys(
  WORKBOOK_CELL_MUTATION_FIELD_POLICY,
) as CellDataField[];

export interface WorkbookCellMutationSources {
  /** Durable source bundle used by copy-like dispositions. */
  source?: Partial<CellData>;
  /** Rewritten coordinate/formula projection used by translate dispositions. */
  translated?: Partial<CellData>;
  /** Newly generated input/value projection used by generate dispositions. */
  generated?: Partial<CellData>;
  /** Parsed/recalculated projection used by recalculate dispositions. */
  recalculated?: Partial<CellData>;
  /** Explicit calculated projection used by materialize dispositions. */
  materialized?: Partial<CellData>;
  /** Destination bundle used by preserve dispositions. */
  preserved?: Partial<CellData>;
}

/** Policy context carried by generated-input writes such as Fill Series. */
export interface WorkbookCellInputMutation {
  operation: "fillSeries";
  source?: CellData;
}

function hasCellDataField(
  cell: Partial<CellData> | undefined,
  field: CellDataField,
): boolean {
  return Boolean(cell && Object.prototype.hasOwnProperty.call(cell, field));
}

function getCellMutationSource(
  disposition: WorkbookCellMutationDisposition,
  field: CellDataField,
  sources: WorkbookCellMutationSources,
): CellData[typeof field] | undefined {
  const get = (source: Partial<CellData> | undefined) => (
    hasCellDataField(source, field) ? source![field] : undefined
  );
  switch (disposition) {
    case "translate":
      return hasCellDataField(sources.translated, field)
        ? get(sources.translated)
        : get(sources.source);
    case "copy":
      return get(sources.source);
    case "copy-or-recalculate":
      return hasCellDataField(sources.recalculated, field)
        ? get(sources.recalculated)
        : get(sources.source);
    case "generate":
      return get(sources.generated);
    case "recalculate":
      return get(sources.recalculated);
    case "materialize":
      return get(sources.materialized);
    case "preserve":
      return get(sources.preserved);
    case "clear":
      return WORKBOOK_CELL_MUTATION_FIELD_POLICY[field].clear() as CellData[typeof field] | undefined;
    case "exclude":
      return undefined;
  }
}

function cloneCellDataField<Field extends CellDataField>(
  field: Field,
  value: CellData[Field],
): CellData[Field] {
  const descriptor = WORKBOOK_CELL_MUTATION_FIELD_POLICY[field] as unknown as {
    clone: (candidate: CellData[Field]) => CellData[Field];
  };
  return descriptor.clone(value);
}

/**
 * Interprets one declared CellData mutation operation for every policy field.
 * Runtime mutation paths call this helper instead of independently listing
 * the fields they copy, preserve, recalculate, clear, or exclude.
 */
export function projectWorkbookCellMutation(
  operation: CellDataMutationOperation,
  sources: WorkbookCellMutationSources,
): Partial<CellData> {
  const result: Partial<CellData> = {};
  const mutableResult = result as Record<CellDataField, unknown>;
  for (const field of CELL_DATA_FIELDS) {
    const disposition = WORKBOOK_CELL_MUTATION_FIELD_POLICY[field].operations[operation];
    const value = getCellMutationSource(disposition, field, sources);
    if (value !== undefined) {
      mutableResult[field] = cloneCellDataField(field, value);
    }
  }
  return result;
}

/** Applies a generated input write through its declared CellData operation. */
export function applyWorkbookCellInputMutation(
  generated: CellData,
  preserved: CellData | undefined,
  mutation: WorkbookCellInputMutation,
): CellData {
  return projectWorkbookCellMutation(mutation.operation, {
    source: mutation.source,
    generated,
    recalculated: generated,
    preserved,
  }) as CellData;
}

function cloneSelectedCellDataFields(
  cell: CellData,
  include: (field: CellDataField) => boolean,
): Partial<CellData> {
  const result: Partial<CellData> = {};
  const mutableResult = result as Record<CellDataField, unknown>;
  for (const field of CELL_DATA_FIELDS) {
    if (!include(field)) continue;
    const value = cell[field];
    if (value !== undefined) {
      mutableResult[field] = cloneCellDataField(field, value);
    }
  }
  return result;
}

/** Deeply clones every CellData field according to the exhaustive policy. */
export function cloneWorkbookCell(cell: CellData): CellData {
  return projectWorkbookCellMutation("clone", { source: cell }) as CellData
    & (FullCloneAndHistoryFieldParity extends true ? unknown : never);
}

function areCellFieldValuesEqual(left: unknown, right: unknown): boolean {
  if (Object.is(left, right)) return true;
  if (!left || !right || typeof left !== "object" || typeof right !== "object") {
    return false;
  }
  if (Array.isArray(left) || Array.isArray(right)) {
    return Array.isArray(left)
      && Array.isArray(right)
      && left.length === right.length
      && left.every((value, index) => areCellFieldValuesEqual(value, right[index]));
  }
  const leftRecord = left as Record<string, unknown>;
  const rightRecord = right as Record<string, unknown>;
  const leftKeys = Object.keys(leftRecord).filter((key) => leftRecord[key] !== undefined);
  const rightKeys = Object.keys(rightRecord).filter((key) => rightRecord[key] !== undefined);
  return leftKeys.length === rightKeys.length
    && leftKeys.every((key) => (
      Object.prototype.hasOwnProperty.call(rightRecord, key)
      && areCellFieldValuesEqual(leftRecord[key], rightRecord[key])
    ));
}

/** Compares every CellData field enumerated by the exhaustive mutation policy. */
export function areWorkbookCellsEqual(
  left: CellData | undefined,
  right: CellData | undefined,
): boolean {
  if (left === right) return true;
  if (!left || !right) return false;
  return CELL_DATA_FIELDS.every((field) => (
    areCellFieldValuesEqual(left[field], right[field])
  ));
}

export function areWorkbookCellFormatsEqual(
  left: CellData["format"],
  right: CellData["format"],
): boolean {
  return areCellFieldValuesEqual(left, right);
}

/** Captures the canonical ordinary-transfer projection of a cell. */
export function captureWorkbookCellTransferPayload(
  cell: CellData,
): WorkbookCellTransferPayload {
  return cloneSelectedCellDataFields(cell, (field) => {
    const disposition = WORKBOOK_CELL_MUTATION_FIELD_POLICY[field].operations.copy;
    return disposition === "translate" || disposition === "copy";
  }) as WorkbookCellTransferPayload;
}

/** Deeply clones a previously captured transfer payload. */
export function cloneWorkbookCellTransferPayload(
  payload: WorkbookCellTransferPayload,
): WorkbookCellTransferPayload {
  return captureWorkbookCellTransferPayload(payload as CellData);
}

/** Deeply clones an explicit materialized-value projection. */
export function cloneWorkbookCellMaterialization(
  materialization: WorkbookCellMaterialization,
): WorkbookCellMaterialization {
  const result = cloneSelectedCellDataFields(materialization as CellData, (field) => (
    WORKBOOK_CELL_MUTATION_FIELD_POLICY[field].operations.materialize === "materialize"
  ));
  return result as WorkbookCellMaterialization;
}

/**
 * Applies copied fields to a parsed or materialized base cell. Calculated
 * value/source remain owned by the base cell and spill state is never copied.
 */
export function applyWorkbookCellTransferPayload(
  baseCell: CellData,
  payload: WorkbookCellTransferPayload,
  options: ApplyWorkbookCellTransferPayloadOptions = {},
): CellData {
  return projectWorkbookCellMutation("copy", {
    source: payload,
    translated: { input: options.input ?? payload.input },
    recalculated: baseCell,
  }) as CellData;
}

/** Creates the canonical Workbook write for a full cell-bundle transfer. */
export function createWorkbookCellTransferWrite(
  target: CellWriteBase,
  payload: WorkbookCellTransferPayload,
  options: WorkbookCellTransferWriteOptions = {},
): TransferCellWrite {
  return {
    ...target,
    kind: "transfer",
    payload: cloneWorkbookCellTransferPayload(payload),
    ...(options.input !== undefined ? { input: options.input } : {}),
    ...(options.formulaMode ? { formulaMode: options.formulaMode } : {}),
    ...(options.materialization
      ? { materialization: cloneWorkbookCellMaterialization(options.materialization) }
      : {}),
  } as TransferCellWrite;
}

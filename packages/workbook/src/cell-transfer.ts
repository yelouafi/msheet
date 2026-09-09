import { cloneCellFormat } from "@msheet/core/cell-format";
import { ErrorType } from "@msheet/core/errors";
import { normalizeCellCommentThread } from "@msheet/core/threaded-comments";
import type {
  CellCommentThread,
  CellData,
  CellFormat,
  CellFormatDataBar,
  CellFormatIconSet,
  CellHyperlink,
  CellNote,
  CellSource,
  CellValue,
  ThreadedComment,
  ThreadedCommentMention,
  ThreadedCommentPerson,
} from "@msheet/core/types";
import { clonePivotCellValue } from "./pivot/value";
import { cloneCellCommentThread } from "./threaded-comments";
import type { WorkbookReadView } from "./readonly-runtime-view";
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
  if (hyperlink.kind === "namedRange" && hyperlink.scope) return {...hyperlink, scope: {...hyperlink.scope}};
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

type RuntimeValidator<Value> = (value: unknown) => value is Value;

function isRuntimeRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

function hasOnlyRuntimeKeys(
  value: Record<string, unknown>,
  keys: Readonly<Record<string, unknown>>,
): boolean {
  return Object.keys(value).every((key) => (
    Object.prototype.hasOwnProperty.call(keys, key)
  ));
}

function areRuntimeValuesEqual(left: unknown, right: unknown): boolean {
  if (Object.is(left, right)) return true;
  if (Array.isArray(left) || Array.isArray(right)) {
    return Array.isArray(left)
      && Array.isArray(right)
      && left.length === right.length
      && left.every((entry, index) => areRuntimeValuesEqual(entry, right[index]));
  }
  if (!isRuntimeRecord(left) || !isRuntimeRecord(right)) return false;
  const leftKeys = Object.keys(left).filter((key) => left[key] !== undefined);
  const rightKeys = Object.keys(right).filter((key) => right[key] !== undefined);
  return leftKeys.length === rightKeys.length
    && leftKeys.every((key) => (
      Object.prototype.hasOwnProperty.call(right, key)
      && areRuntimeValuesEqual(left[key], right[key])
    ));
}

const CELL_FORMAT_DATA_BAR_FIELD_VALIDATORS = {
  color: (value): value is string => typeof value === "string",
  ratio: (value): value is number => typeof value === "number" && Number.isFinite(value),
  axisRatio: (value): value is number => typeof value === "number" && Number.isFinite(value),
  axisColor: (value): value is string => typeof value === "string",
  direction: (value): value is CellFormatDataBar["direction"] => (
    value === "positive" || value === "negative"
  ),
  showValue: (value): value is boolean => typeof value === "boolean",
} satisfies { [Field in keyof CellFormatDataBar]-?: RuntimeValidator<CellFormatDataBar[Field]> };

const CELL_FORMAT_ICON_SET_FIELD_VALIDATORS = {
  iconSet: (value): value is CellFormatIconSet["iconSet"] => (
    value === "3Arrows"
    || value === "3ArrowsGray"
    || value === "3TrafficLights1"
    || value === "3TrafficLights2"
  ),
  iconIndex: (value): value is CellFormatIconSet["iconIndex"] => (
    value === 0 || value === 1 || value === 2
  ),
  showValue: (value): value is boolean => typeof value === "boolean",
} satisfies { [Field in keyof CellFormatIconSet]-?: RuntimeValidator<CellFormatIconSet[Field]> };

function isRuntimeRequiredRecord<Value extends object>(
  value: unknown,
  validators: { [Field in keyof Value]-?: RuntimeValidator<Value[Field]> },
): value is Value {
  if (!isRuntimeRecord(value) || !hasOnlyRuntimeKeys(value, validators)) return false;
  return Object.entries(validators).every(([field, validate]) => (
    Object.prototype.hasOwnProperty.call(value, field)
    && (validate as RuntimeValidator<unknown>)(value[field])
  ));
}

function isRuntimeCellFormatDataBar(value: unknown): value is CellFormatDataBar {
  return isRuntimeRequiredRecord<CellFormatDataBar>(
    value,
    CELL_FORMAT_DATA_BAR_FIELD_VALIDATORS,
  );
}

function isRuntimeCellFormatIconSet(value: unknown): value is CellFormatIconSet {
  return isRuntimeRequiredRecord<CellFormatIconSet>(
    value,
    CELL_FORMAT_ICON_SET_FIELD_VALIDATORS,
  );
}

const isRuntimeBoolean: RuntimeValidator<boolean> = (
  value,
): value is boolean => typeof value === "boolean";

const isRuntimeString: RuntimeValidator<string> = (
  value,
): value is string => typeof value === "string";

const CELL_FORMAT_FIELD_VALIDATORS = {
  bold: isRuntimeBoolean,
  italic: isRuntimeBoolean,
  underline: isRuntimeBoolean,
  strikethrough: isRuntimeBoolean,
  fontFamily: isRuntimeString,
  fontSize: (value): value is number => typeof value === "number" && Number.isFinite(value),
  textColor: isRuntimeString,
  bgColor: isRuntimeString,
  align: (value): value is NonNullable<CellFormat["align"]> => (
    value === "left" || value === "center" || value === "right"
  ),
  verticalAlign: (value): value is NonNullable<CellFormat["verticalAlign"]> => (
    value === "top" || value === "middle" || value === "bottom"
  ),
  wrapStyle: (value): value is NonNullable<CellFormat["wrapStyle"]> => (
    value === "overflow" || value === "wrap" || value === "clip"
  ),
  indent: (value): value is number => typeof value === "number" && Number.isFinite(value),
  displayFormat: isRuntimeString,
  displayFormatSource: (value): value is "auto" => value === "auto",
  locked: isRuntimeBoolean,
  hiddenFormula: isRuntimeBoolean,
  dataBar: isRuntimeCellFormatDataBar,
  iconSet: isRuntimeCellFormatIconSet,
} satisfies {
  [Field in keyof CellFormat]-?: RuntimeValidator<NonNullable<CellFormat[Field]>>;
};

function isRuntimeCellFormat(value: unknown): value is CellFormat {
  if (!isRuntimeRecord(value) || !hasOnlyRuntimeKeys(value, CELL_FORMAT_FIELD_VALIDATORS)) {
    return false;
  }
  for (const [field, fieldValue] of Object.entries(value)) {
    const validate = CELL_FORMAT_FIELD_VALIDATORS[
      field as keyof typeof CELL_FORMAT_FIELD_VALIDATORS
    ] as RuntimeValidator<unknown>;
    if (!validate(fieldValue)) return false;
  }
  const cloned = cloneCellFormat(value);
  return cloned !== undefined && areRuntimeValuesEqual(value, cloned);
}

function isRuntimeCoord(value: unknown): boolean {
  return isRuntimeRecord(value)
    && hasOnlyRuntimeKeys(value, { row: true, col: true })
    && Number.isSafeInteger(value.row)
    && (value.row as number) >= 0
    && Number.isSafeInteger(value.col)
    && (value.col as number) >= 0;
}

function isRuntimeOptionalString(value: unknown): boolean {
  return value === undefined || typeof value === "string";
}

function isRuntimeCellHyperlink(value: unknown): value is CellHyperlink {
  if (!isRuntimeRecord(value)) return false;
  if (value.kind === "external") {
    if (!hasOnlyRuntimeKeys(value, {
      kind: true,
      target: true,
      location: true,
      tooltip: true,
      display: true,
    } satisfies Record<keyof Extract<CellHyperlink, { kind: "external" }>, true>)) return false;
    return typeof value.target === "string"
      && isRuntimeOptionalString(value.location)
      && isRuntimeOptionalString(value.tooltip)
      && isRuntimeOptionalString(value.display);
  }
  if (value.kind === "namedRange") {
    if (!hasOnlyRuntimeKeys(value, {
      kind: true,
      name: true,
      scope: true,
      tooltip: true,
      display: true,
    } satisfies Record<keyof Extract<CellHyperlink, { kind: "namedRange" }>, true>)) return false;
    return typeof value.name === "string"
      && (value.scope === undefined || isRuntimeRecord(value.scope) && (
        value.scope.kind === "workbook" && hasOnlyRuntimeKeys(value.scope, {kind: true})
        || value.scope.kind === "worksheet" && hasOnlyRuntimeKeys(value.scope, {kind: true, sheetId: true})
          && typeof value.scope.sheetId === "string" && value.scope.sheetId.length > 0))
      && isRuntimeOptionalString(value.tooltip)
      && isRuntimeOptionalString(value.display);
  }
  if (value.kind !== "range" || !hasOnlyRuntimeKeys(value, {
    kind: true,
    sheetId: true,
    range: true,
    tooltip: true,
    display: true,
  } satisfies Record<keyof Extract<CellHyperlink, { kind: "range" }>, true>)) return false;
  if (
    typeof value.sheetId !== "string"
    || !isRuntimeRecord(value.range)
    || !hasOnlyRuntimeKeys(value.range, { start: true, end: true, sheet: true })
    || !isRuntimeCoord(value.range.start)
    || !isRuntimeCoord(value.range.end)
    || !isRuntimeOptionalString(value.range.sheet)
  ) return false;
  return isRuntimeOptionalString(value.tooltip)
    && isRuntimeOptionalString(value.display);
}

const CELL_NOTE_FIELD_VALIDATORS = {
  author: isRuntimeString,
  text: isRuntimeString,
} satisfies { [Field in keyof CellNote]-?: RuntimeValidator<CellNote[Field]> };

function isRuntimeCellNote(value: unknown): value is CellNote {
  return isRuntimeRequiredRecord<CellNote>(value, CELL_NOTE_FIELD_VALIDATORS);
}

function isRuntimeCellCommentThread(value: unknown): value is CellCommentThread {
  if (
    !isRuntimeRecord(value)
    || !hasOnlyRuntimeKeys(value, {
      persons: true,
      comments: true,
    } satisfies Record<keyof CellCommentThread, true>)
    || !Array.isArray(value.persons)
    || !Array.isArray(value.comments)
  ) return false;
  const personFields = {
    id: true,
    displayName: true,
    userId: true,
    providerId: true,
  } satisfies Record<keyof ThreadedCommentPerson, true>;
  if (value.persons.some((person) => (
    !isRuntimeRecord(person)
    || !hasOnlyRuntimeKeys(person, personFields)
    || typeof person.id !== "string"
    || typeof person.displayName !== "string"
    || !isRuntimeOptionalString(person.userId)
    || !isRuntimeOptionalString(person.providerId)
  ))) return false;
  const mentionFields = {
    id: true,
    personId: true,
    startIndex: true,
    length: true,
  } satisfies Record<keyof ThreadedCommentMention, true>;
  const commentFields = {
    id: true,
    parentId: true,
    personId: true,
    createdAt: true,
    text: true,
    done: true,
    mentions: true,
  } satisfies Record<keyof ThreadedComment, true>;
  if (value.comments.some((comment) => {
    if (
      !isRuntimeRecord(comment)
      || !hasOnlyRuntimeKeys(comment, commentFields)
      || typeof comment.id !== "string"
      || !isRuntimeOptionalString(comment.parentId)
      || typeof comment.personId !== "string"
      || typeof comment.createdAt !== "string"
      || typeof comment.text !== "string"
      || (comment.done !== undefined && typeof comment.done !== "boolean")
      || (comment.mentions !== undefined && !Array.isArray(comment.mentions))
    ) return true;
    return comment.mentions?.some((mention) => (
      !isRuntimeRecord(mention)
      || !hasOnlyRuntimeKeys(mention, mentionFields)
      || typeof mention.id !== "string"
      || typeof mention.personId !== "string"
      || !Number.isSafeInteger(mention.startIndex)
      || (mention.startIndex as number) < 0
      || !Number.isSafeInteger(mention.length)
      || (mention.length as number) < 1
    )) ?? false;
  })) return false;
  const normalized = normalizeCellCommentThread(value);
  return normalized !== undefined && areRuntimeValuesEqual(value, normalized);
}

const WORKBOOK_CELL_TRANSFER_FIELD_VALIDATORS = {
  input: isRuntimeString,
  format: isRuntimeCellFormat,
  hyperlink: isRuntimeCellHyperlink,
  note: isRuntimeCellNote,
  commentThread: isRuntimeCellCommentThread,
} satisfies {
  [Field in WorkbookCellTransferField]-?: RuntimeValidator<
    NonNullable<WorkbookCellTransferPayload[Field]>
  >;
};

export const WORKBOOK_CELL_TRANSFER_FIELDS = Object.freeze(
  Object.keys(WORKBOOK_CELL_TRANSFER_FIELD_VALIDATORS) as WorkbookCellTransferField[],
);

/** Total, canonical JavaScript-runtime guard for one transferable cell bundle. */
export function isWorkbookCellTransferPayload(
  value: unknown,
): value is WorkbookCellTransferPayload {
  try {
    if (
      !isRuntimeRecord(value)
      || !hasOnlyRuntimeKeys(value, WORKBOOK_CELL_TRANSFER_FIELD_VALIDATORS)
      || typeof value.input !== "string"
    ) return false;
    for (const [field, fieldValue] of Object.entries(value)) {
      const validate = WORKBOOK_CELL_TRANSFER_FIELD_VALIDATORS[
        field as WorkbookCellTransferField
      ] as RuntimeValidator<unknown>;
      if (!validate(fieldValue)) return false;
    }
    return true;
  } catch {
    return false;
  }
}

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

function isRuntimeCellValue(value: unknown): value is CellValue {
  if (value === null || typeof value === "string" || typeof value === "boolean") {
    return true;
  }
  if (!isRuntimeRecord(value)) return false;
  if (value.kind === "number") {
    return hasOnlyRuntimeKeys(value, { kind: true, value: true })
      && typeof value.value === "number"
      && Number.isFinite(value.value);
  }
  return hasOnlyRuntimeKeys(value, { type: true, message: true })
    && Object.values(ErrorType).includes(value.type as ErrorType)
    && (value.message === undefined || typeof value.message === "string");
}

function isRuntimeMaterializationSource(
  value: unknown,
): value is Exclude<CellSource, { kind: "formula" }> {
  if (!isRuntimeRecord(value)) return false;
  if (value.kind === "text" || value.kind === "boolean") {
    return Object.keys(value).length === 1;
  }
  if (value.kind === "number") {
    return hasOnlyRuntimeKeys(value, { kind: true, fractionDigits: true, isPercent: true })
      && Object.keys(value).length === 3
      && Number.isSafeInteger(value.fractionDigits)
      && (value.fractionDigits as number) >= 0
      && typeof value.isPercent === "boolean";
  }
  return value.kind === "temporal"
    && hasOnlyRuntimeKeys(value, { kind: true, temporalKind: true })
    && Object.keys(value).length === 2
    && (
      value.temporalKind === "date"
      || value.temporalKind === "time"
      || value.temporalKind === "date-time"
    );
}

/** Total, canonical runtime guard for a frozen calculated-value projection. */
export function isWorkbookCellMaterialization(
  value: unknown,
): value is WorkbookCellMaterialization {
  try {
    return isRuntimeRecord(value)
      && hasOnlyRuntimeKeys(value, { value: true, source: true })
      && Object.prototype.hasOwnProperty.call(value, "value")
      && isRuntimeCellValue(value.value)
      && (
        value.source === undefined
        || isRuntimeMaterializationSource(value.source)
      );
  } catch {
    return false;
  }
}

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
  source?: WorkbookReadView<Partial<CellData>>;
  /** Rewritten coordinate/formula projection used by translate dispositions. */
  translated?: WorkbookReadView<Partial<CellData>>;
  /** Newly generated input/value projection used by generate dispositions. */
  generated?: WorkbookReadView<Partial<CellData>>;
  /** Parsed/recalculated projection used by recalculate dispositions. */
  recalculated?: WorkbookReadView<Partial<CellData>>;
  /** Explicit calculated projection used by materialize dispositions. */
  materialized?: WorkbookReadView<Partial<CellData>>;
  /** Destination bundle used by preserve dispositions. */
  preserved?: WorkbookReadView<Partial<CellData>>;
}

/** Policy context carried by generated-input writes such as Fill Series. */
export interface WorkbookCellInputMutation {
  operation: "fillSeries";
  source?: CellData;
}

function hasCellDataField(
  cell: WorkbookReadView<Partial<CellData>> | undefined,
  field: CellDataField,
): boolean {
  return Boolean(cell && Object.prototype.hasOwnProperty.call(cell, field));
}

function getCellMutationSource(
  disposition: WorkbookCellMutationDisposition,
  field: CellDataField,
  sources: WorkbookCellMutationSources,
): WorkbookReadView<CellData[typeof field]> | undefined {
  const get = (source: WorkbookReadView<Partial<CellData>> | undefined) => (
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
  value: WorkbookReadView<CellData[Field]>,
): CellData[Field] {
  const descriptor = WORKBOOK_CELL_MUTATION_FIELD_POLICY[field] as unknown as {
    clone: (candidate: WorkbookReadView<CellData[Field]>) => CellData[Field];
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
  cell: WorkbookReadView<CellData>,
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
export function cloneWorkbookCell(cell: WorkbookReadView<CellData>): CellData {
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
  left: WorkbookReadView<CellData> | undefined,
  right: WorkbookReadView<CellData> | undefined,
): boolean {
  if (left === right) return true;
  if (!left || !right) return false;
  return CELL_DATA_FIELDS.every((field) => (
    areCellFieldValuesEqual(left[field], right[field])
  ));
}

export function areWorkbookCellFormatsEqual(
  left: WorkbookReadView<CellData["format"]>,
  right: WorkbookReadView<CellData["format"]>,
): boolean {
  return areCellFieldValuesEqual(left, right);
}

/** Captures the canonical ordinary-transfer projection of a cell. */
export function captureWorkbookCellTransferPayload(
  cell: WorkbookReadView<CellData>,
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

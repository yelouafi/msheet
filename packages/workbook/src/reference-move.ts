import {
  doBoundsIntersect,
  isBoundsContained,
  normalizeBounds,
  type RectBounds,
} from "@msheet/core/bounds";
import type {
  CellCoord,
  CellData,
  CellHyperlink,
  CellRange,
  ChartAxesSpec,
  ChartAxisSpec,
  ChartCellReference,
  ChartDataSource,
  ChartRangeReference,
  ChartSeriesSpec,
  ChartSheetObject,
  ChartSheetObjectSpec,
  ChartTextSpec,
  ChartTitleOptions,
  ConditionalFormatRule,
  DataValidationRule,
  NamedRange,
  SelectionRange,
  SheetObject,
  SpreadsheetTable,
  SpreadsheetTableColumn,
  SpreadsheetTableColumnTotal,
} from "@msheet/core/types";
import {
  type FormulaFunctionRegistry,
  hasPartialFormulaRangeReferenceForMove,
  isFormulaInput,
  qualifyNamedRangeRefsInFormula,
  resolveFormulaFunctionRegistry,
  rewriteFormulaReferencesForMove,
} from "@msheet/formula-language";
import { rewriteConditionalFormatConditionFormulas } from "./conditional-format-formulas";
import { rewriteDataValidationConditionFormulas } from "./data-validation";
import type { SpreadsheetDocumentState } from "./document-state";
import type { PivotRangeSource, PivotSource } from "./pivot";
import type { WorkbookReferenceMoveError } from "./workbook-kernel-shared";

/** Format-neutral description of one contiguous Cut -> Paste All move. */
export interface WorkbookReferenceMoveInput {
  sourceSheetId: string;
  targetSheetId: string;
  sourceRange: SelectionRange;
  targetStart: CellCoord;
}

/** Stored cell formulas inside these ranges are rewritten by the caller's payload lane. */
export interface WorkbookReferenceMoveSheetRange {
  sheetId: string;
  range: SelectionRange;
}

export type WorkbookReferenceMoveFormulaSkipRange = WorkbookReferenceMoveSheetRange;

export interface WorkbookReferenceMoveRuleOwner {
  sheetId: string;
  id: string;
}

export interface WorkbookReferenceMoveRewriteOptions {
  skipFormulaRanges?: readonly WorkbookReferenceMoveFormulaSkipRange[];
  /** Current cell owners in these ranges are replaced by the move payload. */
  skipCellOwnerRanges?: readonly WorkbookReferenceMoveSheetRange[];
  /** Existing CF owners proven to be fully replaced by the destination write. */
  skipConditionalFormatOwners?: readonly WorkbookReferenceMoveRuleOwner[];
  /** Existing DV owners proven to be fully replaced by the destination write. */
  skipDataValidationOwners?: readonly WorkbookReferenceMoveRuleOwner[];
  functionRegistry?: FormulaFunctionRegistry;
  /** Runtime workbook qualifier used to preserve workbook-scoped names. */
  workbookName?: string;
}

export type WorkbookReferenceMoveGuardResult =
  | { ok: true }
  | { ok: false; error: WorkbookReferenceMoveError };

export interface WorkbookReferenceMoveFormulaHosts {
  /** Sheet on which an unqualified reference in the original formula was authored. */
  referenceHostSheetId: string;
  /** Sheet on which the rewritten formula will live. */
  outputHostSheetId: string;
  functionRegistry?: FormulaFunctionRegistry;
  workbookName?: string;
}

export type WorkbookReferenceMoveDocumentFieldDisposition =
  | "visit"
  | "guard-and-visit"
  | "dispatch"
  | "preserve";

/**
 * Explicit reference-move decision for every durable document owner family.
 * The runtime visitor below is independently exhaustive over the same keys.
 */
export const WORKBOOK_REFERENCE_MOVE_DOCUMENT_FIELD_POLICY = {
  sheets: "visit",
  sheetOrder: "preserve",
  namedRanges: "visit",
  tables: "guard-and-visit",
  pivotSources: "dispatch",
  pivotTables: "preserve",
  sheetObjects: "dispatch",
  config: "preserve",
} as const satisfies Record<
  keyof SpreadsheetDocumentState,
  WorkbookReferenceMoveDocumentFieldDisposition
>;

export type WorkbookReferenceMoveCellFieldDisposition =
  | "formula-reference"
  | "range-hyperlink-reference"
  | "none";

/** Adding a CellData field requires an explicit reference-bearing decision. */
export const WORKBOOK_REFERENCE_MOVE_CELL_FIELD_POLICY = {
  input: "formula-reference",
  value: "none",
  source: "none",
  format: "none",
  spill: "none",
  hyperlink: "range-hyperlink-reference",
  note: "none",
  commentThread: "none",
} as const satisfies Record<
  keyof CellData,
  WorkbookReferenceMoveCellFieldDisposition
>;

export const WORKBOOK_REFERENCE_MOVE_PIVOT_SOURCE_KIND_POLICY = {
  range: "range-reference",
  table: "stable-table-id",
} as const satisfies Record<
  PivotSource["kind"],
  "range-reference" | "stable-table-id"
>;

export const WORKBOOK_REFERENCE_MOVE_SHEET_OBJECT_KIND_POLICY = {
  chart: "chart-references",
  slicer: "stable-pivot-ids",
  image: "none",
} as const satisfies Record<
  SheetObject["kind"],
  "chart-references" | "stable-pivot-ids" | "none"
>;

type MoveContext = {
  input: WorkbookReferenceMoveInput;
  sourceBounds: RectBounds;
  rowOffset: number;
  colOffset: number;
  sourceSheetName: string;
  targetSheetName: string;
};

function createMoveContext(
  document: SpreadsheetDocumentState,
  input: WorkbookReferenceMoveInput,
): MoveContext | null {
  const sourceSheet = document.sheets[input.sourceSheetId];
  const targetSheet = document.sheets[input.targetSheetId];
  if (!sourceSheet || !targetSheet) return null;
  const sourceBounds = normalizeBounds(input.sourceRange);
  return {
    input,
    sourceBounds,
    rowOffset: input.targetStart.row - sourceBounds.topLeft.row,
    colOffset: input.targetStart.col - sourceBounds.topLeft.col,
    sourceSheetName: sourceSheet.name,
    targetSheetName: targetSheet.name,
  };
}

function moveCoord(coord: CellCoord, context: MoveContext): CellCoord {
  return {
    row: coord.row + context.rowOffset,
    col: coord.col + context.colOffset,
  };
}

function moveSelectionRange(
  range: SelectionRange,
  context: MoveContext,
): SelectionRange {
  return {
    start: moveCoord(range.start, context),
    end: moveCoord(range.end, context),
  };
}

function moveCellRange(range: CellRange, context: MoveContext): CellRange {
  return {
    start: moveCoord(range.start, context),
    end: moveCoord(range.end, context),
    ...(range.sheet !== undefined ? { sheet: context.targetSheetName } : {}),
  };
}

function isDirectRangeMoved(
  sheetId: string,
  range: SelectionRange,
  context: MoveContext,
): boolean {
  return sheetId === context.input.sourceSheetId
    && isBoundsContained(context.sourceBounds, normalizeBounds(range));
}

function isDirectCellMoved(
  sheetId: string,
  cell: CellCoord,
  context: MoveContext,
): boolean {
  return sheetId === context.input.sourceSheetId
    && isBoundsContained(context.sourceBounds, {
      topLeft: cell,
      bottomRight: cell,
    });
}

function rewriteRangeHyperlink(
  hyperlink: CellHyperlink,
  context: MoveContext,
): CellHyperlink {
  if (
    hyperlink.kind !== "range"
    || !isDirectRangeMoved(hyperlink.sheetId, hyperlink.range, context)
  ) return hyperlink;
  return {
    ...hyperlink,
    sheetId: context.input.targetSheetId,
    range: moveCellRange(hyperlink.range, context),
  };
}

function requireFormulaHostName(
  document: SpreadsheetDocumentState,
  sheetId: string,
): string {
  const name = document.sheets[sheetId]?.name;
  if (!name) {
    throw new Error(`Cannot rewrite references for missing formula host sheet ${sheetId}.`);
  }
  return name;
}

function normalizeName(name: string): string {
  return name.trim().toUpperCase();
}

function getUsableWorkbookQualifier(
  document: SpreadsheetDocumentState,
  workbookName: string | undefined,
): string | null {
  const trimmed = workbookName?.trim();
  if (!trimmed) return null;
  const key = normalizeName(trimmed);
  return Object.values(document.sheets).some(
    (sheet) => normalizeName(sheet.name) === key,
  ) ? null : trimmed;
}

function getShadowedWorkbookNames(
  document: SpreadsheetDocumentState,
  hosts: WorkbookReferenceMoveFormulaHosts,
): Array<{ key: string; name: string; sheetId: string }> {
  if (hosts.referenceHostSheetId === hosts.outputHostSheetId) return [];
  const sourceLocalNames = new Set(Object.values(document.namedRanges).flatMap(
    (namedRange) => namedRange.scope?.kind === "worksheet"
      && namedRange.scope.sheetId === hosts.referenceHostSheetId
      ? [normalizeName(namedRange.name)]
      : [],
  ));
  const targetLocalNames = new Set(Object.values(document.namedRanges).flatMap(
    (namedRange) => namedRange.scope?.kind === "worksheet"
      && namedRange.scope.sheetId === hosts.outputHostSheetId
      ? [normalizeName(namedRange.name)]
      : [],
  ));
  return Object.entries(document.namedRanges).flatMap(([key, namedRange]) => {
    const nameKey = normalizeName(namedRange.name);
    const isWorkbookScoped = namedRange.scope?.kind !== "worksheet";
    return isWorkbookScoped
      && targetLocalNames.has(nameKey)
      && !sourceLocalNames.has(nameKey)
      ? [{ key, name: namedRange.name, sheetId: namedRange.sheetId }]
      : [];
  });
}

function formulaContainsUnqualifiedName(
  formula: string,
  name: string,
  functionRegistry?: FormulaFunctionRegistry,
): boolean {
  return qualifyNamedRangeRefsInFormula(
    formula,
    [name],
    "__msheet_name_scope_probe__",
    {
      functionRegistry: resolveFormulaFunctionRegistry({ functionRegistry }),
    },
  ) !== formula;
}

/** Rewrites one formula while deriving all sheet names from the document. */
export function rewriteWorkbookFormulaForMove(
  document: SpreadsheetDocumentState,
  input: WorkbookReferenceMoveInput,
  formula: string,
  hosts: WorkbookReferenceMoveFormulaHosts,
): string {
  const context = createMoveContext(document, input);
  if (!context) return formula;
  const rewritten = rewriteFormulaReferencesForMove(formula, {
    sourceSheetName: context.sourceSheetName,
    targetSheetName: context.targetSheetName,
    referenceHostSheetName: requireFormulaHostName(
      document,
      hosts.referenceHostSheetId,
    ),
    outputHostSheetName: requireFormulaHostName(
      document,
      hosts.outputHostSheetId,
    ),
    sourceStart: context.sourceBounds.topLeft,
    sourceEnd: context.sourceBounds.bottomRight,
    targetStart: input.targetStart,
  });
  if (hosts.referenceHostSheetId === hosts.outputHostSheetId) return rewritten;

  const localNames = Object.values(document.namedRanges).flatMap((namedRange) => (
    namedRange.scope?.kind === "worksheet"
    && namedRange.scope.sheetId === hosts.referenceHostSheetId
      ? [namedRange.name]
      : []
  ));
  const functionRegistry = resolveFormulaFunctionRegistry({
    functionRegistry: hosts.functionRegistry,
  });
  const locallyQualified = localNames.length === 0
    ? rewritten
    : qualifyNamedRangeRefsInFormula(
      rewritten,
      localNames,
      requireFormulaHostName(document, hosts.referenceHostSheetId),
      { functionRegistry },
    );
  const workbookQualifier = getUsableWorkbookQualifier(
    document,
    hosts.workbookName,
  );
  if (!workbookQualifier) return locallyQualified;
  const shadowedWorkbookNames = getShadowedWorkbookNames(document, hosts)
    .map(({ name }) => name);
  return shadowedWorkbookNames.length === 0
    ? locallyQualified
    : qualifyNamedRangeRefsInFormula(
      locallyQualified,
      shadowedWorkbookNames,
      workbookQualifier,
      { functionRegistry },
    );
}

function isDirectRangePartiallyMoved(
  sheetId: string,
  range: SelectionRange,
  context: MoveContext,
): boolean {
  if (sheetId !== context.input.sourceSheetId) return false;
  const bounds = normalizeBounds(range);
  return doBoundsIntersect(context.sourceBounds, bounds)
    && !isBoundsContained(context.sourceBounds, bounds);
}

function formulaHasPartialRangeReference(
  formula: string,
  hostSheetId: string,
  context: MoveContext,
  document: SpreadsheetDocumentState,
): boolean {
  return hasPartialFormulaRangeReferenceForMove(formula, {
    sourceSheetName: context.sourceSheetName,
    targetSheetName: context.targetSheetName,
    referenceHostSheetName: requireFormulaHostName(document, hostSheetId),
    outputHostSheetName: requireFormulaHostName(document, hostSheetId),
    sourceStart: context.sourceBounds.topLeft,
    sourceEnd: context.sourceBounds.bottomRight,
    targetStart: context.input.targetStart,
  });
}

type WorkbookReferenceMoveCellField =
  keyof typeof WORKBOOK_REFERENCE_MOVE_CELL_FIELD_POLICY;

type WorkbookReferenceMoveReferenceCellField = {
  [Field in WorkbookReferenceMoveCellField]:
    typeof WORKBOOK_REFERENCE_MOVE_CELL_FIELD_POLICY[Field] extends "none"
      ? never
      : Field;
}[WorkbookReferenceMoveCellField];

export type WorkbookReferenceMoveCellFields = Pick<
  CellData,
  WorkbookReferenceMoveReferenceCellField
>;

type CellReferenceMoveContext = {
  document: SpreadsheetDocumentState;
  input: WorkbookReferenceMoveInput;
  move: MoveContext;
  hosts: WorkbookReferenceMoveFormulaHosts;
};

type CellReferenceMoveFieldRewriters = {
  [Field in WorkbookReferenceMoveReferenceCellField]-?: (
    cell: WorkbookReferenceMoveCellFields,
    context: CellReferenceMoveContext,
  ) => void;
};

const CELL_REFERENCE_MOVE_FIELD_REWRITERS = {
  input: (cell, context) => {
    if (!isFormulaInput(cell.input)) return;
    cell.input = rewriteWorkbookFormulaForMove(
      context.document,
      context.input,
      cell.input,
      context.hosts,
    );
  },
  hyperlink: (cell, context) => {
    if (!cell.hyperlink) return;
    cell.hyperlink = rewriteRangeHyperlink(cell.hyperlink, context.move);
  },
} satisfies CellReferenceMoveFieldRewriters;

const NO_CELL_REFERENCE_MOVE_FIELDS = new Set<
  WorkbookReferenceMoveReferenceCellField
>();
const CELL_FORMULA_REFERENCE_MOVE_FIELDS = new Set<
  WorkbookReferenceMoveReferenceCellField
>(["input"]);

function rewriteCellReferenceFieldsForMove<
  Cell extends WorkbookReferenceMoveCellFields,
>(
  cell: Cell,
  context: CellReferenceMoveContext,
  skipFields: ReadonlySet<WorkbookReferenceMoveReferenceCellField>
    = NO_CELL_REFERENCE_MOVE_FIELDS,
): Cell {
  for (const field of Object.keys(
    CELL_REFERENCE_MOVE_FIELD_REWRITERS,
  ) as WorkbookReferenceMoveReferenceCellField[]) {
    if (skipFields.has(field)) continue;
    CELL_REFERENCE_MOVE_FIELD_REWRITERS[field](cell, context);
  }
  return cell;
}

/** Mutates only the formula/hyperlink reference fields of one cell-like payload. */
export function rewriteWorkbookCellReferenceFieldsForMove<
  Cell extends WorkbookReferenceMoveCellFields,
>(
  document: SpreadsheetDocumentState,
  input: WorkbookReferenceMoveInput,
  cell: Cell,
  hosts: WorkbookReferenceMoveFormulaHosts,
): Cell {
  const context = createMoveContext(document, input);
  if (!context) return cell;
  return rewriteCellReferenceFieldsForMove(
    cell,
    { document, input, move: context, hosts },
  );
}

/** Rewrites formula-bearing fields for a rule that remains on or is moved between hosts. */
export function rewriteWorkbookConditionalFormatRuleFormulasForMove(
  document: SpreadsheetDocumentState,
  input: WorkbookReferenceMoveInput,
  rule: ConditionalFormatRule,
  hosts: WorkbookReferenceMoveFormulaHosts,
): ConditionalFormatRule {
  rule.condition = rewriteConditionalFormatConditionFormulas(
    rule.condition,
    (formula) => rewriteWorkbookFormulaForMove(
      document,
      input,
      formula,
      hosts,
    ),
  );
  return rule;
}

/** Rewrites every formula and direct list-range source owned by one DV rule. */
export function rewriteWorkbookDataValidationRuleReferencesForMove(
  document: SpreadsheetDocumentState,
  input: WorkbookReferenceMoveInput,
  rule: DataValidationRule,
  hosts: WorkbookReferenceMoveFormulaHosts,
): DataValidationRule {
  const context = createMoveContext(document, input);
  if (!context) return rule;
  rule.condition = rewriteDataValidationConditionFormulas(
    rule.condition,
    (formula) => rewriteWorkbookFormulaForMove(
      document,
      input,
      formula,
      hosts,
    ),
  );
  if (
    rule.condition.kind === "list"
    && rule.condition.source.kind === "range"
    && !rule.condition.source.broken
    && isDirectRangeMoved(
      rule.condition.source.sheetId,
      rule.condition.source.range,
      context,
    )
  ) {
    rule.condition.source = {
      ...rule.condition.source,
      sheetId: input.targetSheetId,
      range: moveSelectionRange(rule.condition.source.range, context),
    };
  }
  return rule;
}

type FieldRewriters<Source extends object, Context> = {
  [Field in keyof Source]-?: (
    source: Source,
    context: Context,
  ) => Source[Field] | undefined;
};

function rewriteObjectFields<Source extends object, Context>(
  source: Source,
  rewriters: FieldRewriters<Source, Context>,
  context: Context,
): Source {
  const result: Partial<Source> = {};
  for (const field of Object.keys(rewriters) as (keyof Source)[]) {
    const value = rewriters[field](source, context);
    if (value !== undefined) result[field] = value;
  }
  return result as Source;
}

type NamedRangeContext = {
  move: MoveContext;
  document: SpreadsheetDocumentState;
  moved: boolean;
  functionRegistry?: FormulaFunctionRegistry;
  workbookName?: string;
};

/** Runtime companion to the NamedRange type; future fields fail compilation. */
const NAMED_RANGE_REFERENCE_MOVE_REWRITERS = {
  name: (owner) => owner.name,
  sheetId: (owner, context) => context.moved
    ? context.move.input.targetSheetId
    : owner.sheetId,
  start: (owner, context) => context.moved
    ? moveCoord(owner.start, context.move)
    : owner.start,
  end: (owner, context) => context.moved
    ? moveCoord(owner.end, context.move)
    : owner.end,
  scope: (owner) => owner.scope,
  source: (owner) => owner.source,
  referenceError: (owner) => owner.referenceError,
  refersTo: (owner, context) => owner.refersTo
    ? rewriteWorkbookFormulaForMove(
      context.document,
      context.move.input,
      owner.refersTo,
      {
        referenceHostSheetId: owner.sheetId,
        outputHostSheetId: owner.sheetId,
        functionRegistry: context.functionRegistry,
        workbookName: context.workbookName,
      },
    )
    : undefined,
  baseCell: (owner) => owner.baseCell,
  comment: (owner) => owner.comment,
} satisfies FieldRewriters<NamedRange, NamedRangeContext>;

function rewriteNamedRange(
  document: SpreadsheetDocumentState,
  owner: NamedRange,
  move: MoveContext,
  functionRegistry?: FormulaFunctionRegistry,
  workbookName?: string,
): NamedRange {
  const moved = !owner.refersTo
    && !owner.referenceError
    && !owner.source
    && isDirectRangeMoved(owner.sheetId, owner, move);
  return rewriteObjectFields(
    owner,
    NAMED_RANGE_REFERENCE_MOVE_REWRITERS,
    { document, move, moved, functionRegistry, workbookName },
  );
}

type TableFormulaContext = {
  document: SpreadsheetDocumentState;
  move: MoveContext;
  sheetId: string;
  functionRegistry?: FormulaFunctionRegistry;
  workbookName?: string;
};

const TABLE_COLUMN_TOTAL_REFERENCE_MOVE_REWRITERS = {
  function: (owner) => owner.function,
  customFormula: (owner, context) => owner.customFormula
    ? rewriteWorkbookFormulaForMove(
      context.document,
      context.move.input,
      owner.customFormula,
      {
        referenceHostSheetId: context.sheetId,
        outputHostSheetId: context.sheetId,
        functionRegistry: context.functionRegistry,
        workbookName: context.workbookName,
      },
    )
    : undefined,
} satisfies FieldRewriters<SpreadsheetTableColumnTotal, TableFormulaContext>;

const TABLE_COLUMN_REFERENCE_MOVE_REWRITERS = {
  id: (owner) => owner.id,
  name: (owner) => owner.name,
  index: (owner) => owner.index,
  calculatedFormula: (owner, context) => owner.calculatedFormula
    ? rewriteWorkbookFormulaForMove(
      context.document,
      context.move.input,
      owner.calculatedFormula,
      {
        referenceHostSheetId: context.sheetId,
        outputHostSheetId: context.sheetId,
        functionRegistry: context.functionRegistry,
        workbookName: context.workbookName,
      },
    )
    : undefined,
  calculatedFormulaOverrides: (owner) => owner.calculatedFormulaOverrides,
  total: (owner, context) => owner.total
    ? rewriteObjectFields(
      owner.total,
      TABLE_COLUMN_TOTAL_REFERENCE_MOVE_REWRITERS,
      context,
    )
    : undefined,
} satisfies FieldRewriters<SpreadsheetTableColumn, TableFormulaContext>;

const TABLE_REFERENCE_MOVE_REWRITERS = {
  id: (owner) => owner.id,
  name: (owner) => owner.name,
  sheetId: (owner) => owner.sheetId,
  range: (owner) => owner.range,
  hasHeaders: (owner) => owner.hasHeaders,
  showTotals: (owner) => owner.showTotals,
  style: (owner) => owner.style,
  columns: (owner, context) => owner.columns.map((column) => rewriteObjectFields(
    column,
    TABLE_COLUMN_REFERENCE_MOVE_REWRITERS,
    context,
  )),
  filter: (owner) => owner.filter,
} satisfies FieldRewriters<SpreadsheetTable, TableFormulaContext>;

function rewriteTableFormulas(
  document: SpreadsheetDocumentState,
  owner: SpreadsheetTable,
  move: MoveContext,
  functionRegistry?: FormulaFunctionRegistry,
  workbookName?: string,
): SpreadsheetTable {
  return rewriteObjectFields(owner, TABLE_REFERENCE_MOVE_REWRITERS, {
    document,
    move,
    sheetId: owner.sheetId,
    functionRegistry,
    workbookName,
  });
}

type ChartContext = MoveContext;

const CHART_RANGE_REFERENCE_MOVE_REWRITERS = {
  range: (owner, context) => isDirectRangeMoved(
    owner.sheetId,
    owner.range,
    context,
  ) ? moveCellRange(owner.range, context) : owner.range,
  sheetId: (owner, context) => isDirectRangeMoved(
    owner.sheetId,
    owner.range,
    context,
  ) ? context.input.targetSheetId : owner.sheetId,
} satisfies FieldRewriters<ChartRangeReference, ChartContext>;

function rewriteChartRangeReference(
  owner: ChartRangeReference | undefined,
  context: ChartContext,
): ChartRangeReference | undefined {
  return owner
    ? rewriteObjectFields(owner, CHART_RANGE_REFERENCE_MOVE_REWRITERS, context)
    : undefined;
}

const CHART_CELL_REFERENCE_MOVE_REWRITERS = {
  cell: (owner, context) => isDirectCellMoved(
    owner.sheetId,
    owner.cell,
    context,
  ) ? moveCoord(owner.cell, context) : owner.cell,
  sheetId: (owner, context) => isDirectCellMoved(
    owner.sheetId,
    owner.cell,
    context,
  ) ? context.input.targetSheetId : owner.sheetId,
} satisfies FieldRewriters<ChartCellReference, ChartContext>;

function rewriteChartCellReference(
  owner: ChartCellReference | undefined,
  context: ChartContext,
): ChartCellReference | undefined {
  return owner
    ? rewriteObjectFields(owner, CHART_CELL_REFERENCE_MOVE_REWRITERS, context)
    : undefined;
}

const CHART_TEXT_REFERENCE_MOVE_REWRITERS = {
  source: (owner, context) => rewriteChartCellReference(owner.source, context),
  style: (owner) => owner.style,
  text: (owner) => owner.text,
} satisfies FieldRewriters<ChartTextSpec, ChartContext>;

function rewriteChartText(
  owner: ChartTextSpec | undefined,
  context: ChartContext,
): ChartTextSpec | undefined {
  return owner
    ? rewriteObjectFields(owner, CHART_TEXT_REFERENCE_MOVE_REWRITERS, context)
    : undefined;
}

const CHART_TITLE_OPTIONS_REFERENCE_MOVE_REWRITERS = {
  position: (owner) => owner.position,
  source: (owner, context) => rewriteChartCellReference(owner.source, context),
  style: (owner) => owner.style,
} satisfies FieldRewriters<ChartTitleOptions, ChartContext>;

const CHART_AXIS_REFERENCE_MOVE_REWRITERS = {
  axisType: (owner) => owner.axisType,
  crossesAt: (owner) => owner.crossesAt,
  labelRotation: (owner) => owner.labelRotation,
  logarithmic: (owner) => owner.logarithmic,
  logBase: (owner) => owner.logBase,
  majorGridlines: (owner) => owner.majorGridlines,
  majorUnit: (owner) => owner.majorUnit,
  maximum: (owner) => owner.maximum,
  minimum: (owner) => owner.minimum,
  minorGridlines: (owner) => owner.minorGridlines,
  minorUnit: (owner) => owner.minorUnit,
  numberFormat: (owner) => owner.numberFormat,
  position: (owner) => owner.position,
  reverse: (owner) => owner.reverse,
  title: (owner, context) => rewriteChartText(owner.title, context),
} satisfies FieldRewriters<ChartAxisSpec, ChartContext>;

function rewriteChartAxis(
  owner: ChartAxisSpec | undefined,
  context: ChartContext,
): ChartAxisSpec | undefined {
  return owner
    ? rewriteObjectFields(owner, CHART_AXIS_REFERENCE_MOVE_REWRITERS, context)
    : undefined;
}

const CHART_AXES_REFERENCE_MOVE_REWRITERS = {
  primaryCategory: (owner, context) => rewriteChartAxis(owner.primaryCategory, context),
  primaryValue: (owner, context) => rewriteChartAxis(owner.primaryValue, context),
  secondaryCategory: (owner, context) => rewriteChartAxis(owner.secondaryCategory, context),
  secondaryValue: (owner, context) => rewriteChartAxis(owner.secondaryValue, context),
} satisfies FieldRewriters<ChartAxesSpec, ChartContext>;

const CHART_SERIES_REFERENCE_MOVE_REWRITERS = {
  axisGroup: (owner) => owner.axisGroup,
  bubbleSizeSource: (owner, context) => rewriteChartRangeReference(
    owner.bubbleSizeSource,
    context,
  ),
  chartType: (owner) => owner.chartType,
  color: (owner) => owner.color,
  name: (owner) => owner.name,
  nameSource: (owner, context) => rewriteChartCellReference(owner.nameSource, context),
  semanticKey: (owner) => owner.semanticKey,
  sourceIndex: (owner) => owner.sourceIndex,
  style: (owner) => owner.style,
  valuesSource: (owner, context) => rewriteChartRangeReference(owner.valuesSource, context),
  xValuesSource: (owner, context) => rewriteChartRangeReference(
    owner.xValuesSource,
    context,
  ),
} satisfies FieldRewriters<ChartSeriesSpec, ChartContext>;

type UnionKeys<Union> = Union extends unknown ? keyof Union : never;
type UnionFieldValue<Union, Field extends PropertyKey> = Union extends unknown
  ? Field extends keyof Union ? Union[Field] : never
  : never;
type UnionFieldRewriters<Source extends object, Context> = {
  [Field in UnionKeys<Source>]-?: (
    source: Source,
    context: Context,
  ) => UnionFieldValue<Source, Field> | undefined;
};
type ChartDataSourceRewriters = {
  [Kind in ChartDataSource["kind"]]: UnionFieldRewriters<
    Extract<ChartDataSource, { kind: Kind }>,
    ChartContext
  >;
};

const CHART_DATA_SOURCE_REFERENCE_MOVE_REWRITERS = {
  range: {
    kind: () => "range" as const,
    sheetId: (owner, context) => isDirectRangeMoved(
      owner.sheetId,
      owner.range,
      context,
    ) ? context.input.targetSheetId : owner.sheetId,
    range: (owner, context) => isDirectRangeMoved(
      owner.sheetId,
      owner.range,
      context,
    ) ? moveCellRange(owner.range, context) : owner.range,
    orientation: (owner) => owner.orientation,
  },
  table: {
    kind: () => "table" as const,
    tableId: (owner) => owner.tableId,
    columnIds: (owner) => owner.columnIds,
    includeTotals: (owner) => owner.includeTotals,
    orientation: (owner) => owner.orientation,
  },
  namedRange: {
    kind: () => "namedRange" as const,
    name: (owner) => owner.name,
    scope: (owner) => owner.scope,
    orientation: (owner) => owner.orientation,
  },
  pivotTableResult: {
    kind: () => "pivotTableResult" as const,
    pivotTableId: (owner) => owner.pivotTableId,
    orientation: (owner) => owner.orientation,
  },
} satisfies ChartDataSourceRewriters;

function rewriteChartDataSource(
  owner: ChartDataSource | undefined,
  context: ChartContext,
): ChartDataSource | undefined {
  if (!owner) return undefined;
  const rewriters = CHART_DATA_SOURCE_REFERENCE_MOVE_REWRITERS[owner.kind];
  return rewriteObjectFields(
    owner as never,
    rewriters as never,
    context,
  ) as ChartDataSource;
}

const CHART_SPEC_REFERENCE_MOVE_REWRITERS = {
  axes: (owner, context) => owner.axes
    ? rewriteObjectFields(owner.axes, CHART_AXES_REFERENCE_MOVE_REWRITERS, context)
    : undefined,
  categorySource: (owner, context) => rewriteChartRangeReference(
    owner.categorySource,
    context,
  ),
  categoryStyles: (owner) => owner.categoryStyles,
  dataLabelOptions: (owner) => owner.dataLabelOptions,
  dataLabels: (owner) => owner.dataLabels,
  dataOptions: (owner) => owner.dataOptions,
  legend: (owner) => owner.legend,
  pivotChart: (owner) => owner.pivotChart,
  series: (owner, context) => owner.series?.map((series) => rewriteObjectFields(
    series,
    CHART_SERIES_REFERENCE_MOVE_REWRITERS,
    context,
  )),
  seriesStyles: (owner) => owner.seriesStyles,
  showCategoryAxis: (owner) => owner.showCategoryAxis,
  showGridlines: (owner) => owner.showGridlines,
  showLegend: (owner) => owner.showLegend,
  showTitle: (owner) => owner.showTitle,
  showValueAxis: (owner) => owner.showValueAxis,
  source: (owner, context) => rewriteChartDataSource(owner.source, context),
  style: (owner) => owner.style,
  title: (owner) => owner.title,
  titleOptions: (owner, context) => owner.titleOptions
    ? rewriteObjectFields(
      owner.titleOptions,
      CHART_TITLE_OPTIONS_REFERENCE_MOVE_REWRITERS,
      context,
    )
    : undefined,
  type: (owner) => owner.type,
} satisfies FieldRewriters<ChartSheetObjectSpec, ChartContext>;

const CHART_OBJECT_REFERENCE_MOVE_REWRITERS = {
  id: (owner) => owner.id,
  kind: () => "chart" as const,
  name: (owner) => owner.name,
  sheetId: (owner) => owner.sheetId,
  anchor: (owner) => owner.anchor,
  zIndex: (owner) => owner.zIndex,
  chart: (owner, context) => owner.chart
    ? rewriteObjectFields(
      owner.chart,
      CHART_SPEC_REFERENCE_MOVE_REWRITERS,
      context,
    )
    : undefined,
} satisfies FieldRewriters<ChartSheetObject, ChartContext>;

function rewriteChartObject(
  owner: ChartSheetObject,
  context: ChartContext,
): ChartSheetObject {
  return rewriteObjectFields(
    owner,
    CHART_OBJECT_REFERENCE_MOVE_REWRITERS,
    context,
  );
}

export type WorkbookChartDirectReference =
  | { kind: "range"; path: string; reference: ChartRangeReference }
  | { kind: "cell"; path: string; reference: ChartCellReference };

type ChartDirectReferenceVisitor = (
  reference: WorkbookChartDirectReference,
) => void;

type ChartFieldVisitors<Owner extends object> = {
  [Field in keyof Owner]-?: (
    owner: Owner,
    path: string,
    visitor: ChartDirectReferenceVisitor,
  ) => void;
};

function visitChartFields<Owner extends object>(
  owner: Owner | undefined,
  visitors: ChartFieldVisitors<Owner>,
  path: string,
  visitor: ChartDirectReferenceVisitor,
): void {
  if (!owner) return;
  for (const visit of Object.values(visitors) as Array<(
    candidate: Owner,
    candidatePath: string,
    candidateVisitor: ChartDirectReferenceVisitor,
  ) => void>) {
    visit(owner, path, visitor);
  }
}

function visitChartRangeReference(
  reference: ChartRangeReference | undefined,
  path: string,
  visitor: ChartDirectReferenceVisitor,
): void {
  if (reference) visitor({ kind: "range", path, reference });
}

function visitChartCellReference(
  reference: ChartCellReference | undefined,
  path: string,
  visitor: ChartDirectReferenceVisitor,
): void {
  if (reference) visitor({ kind: "cell", path, reference });
}

const CHART_TEXT_DIRECT_REFERENCE_VISITORS = {
  source: (owner, path, visitor) => visitChartCellReference(
    owner.source,
    `${path}.source`,
    visitor,
  ),
  style: () => {},
  text: () => {},
} satisfies ChartFieldVisitors<ChartTextSpec>;

const CHART_TITLE_DIRECT_REFERENCE_VISITORS = {
  position: () => {},
  source: (owner, path, visitor) => visitChartCellReference(
    owner.source,
    `${path}.source`,
    visitor,
  ),
  style: () => {},
} satisfies ChartFieldVisitors<ChartTitleOptions>;

const CHART_AXIS_DIRECT_REFERENCE_VISITORS = {
  axisType: () => {},
  crossesAt: () => {},
  labelRotation: () => {},
  logarithmic: () => {},
  logBase: () => {},
  majorGridlines: () => {},
  majorUnit: () => {},
  maximum: () => {},
  minimum: () => {},
  minorGridlines: () => {},
  minorUnit: () => {},
  numberFormat: () => {},
  position: () => {},
  reverse: () => {},
  title: (owner, path, visitor) => visitChartFields(
    owner.title,
    CHART_TEXT_DIRECT_REFERENCE_VISITORS,
    `${path}.title`,
    visitor,
  ),
} satisfies ChartFieldVisitors<ChartAxisSpec>;

const CHART_AXES_DIRECT_REFERENCE_VISITORS = {
  primaryCategory: (owner, path, visitor) => visitChartFields(
    owner.primaryCategory,
    CHART_AXIS_DIRECT_REFERENCE_VISITORS,
    `${path}.primaryCategory`,
    visitor,
  ),
  primaryValue: (owner, path, visitor) => visitChartFields(
    owner.primaryValue,
    CHART_AXIS_DIRECT_REFERENCE_VISITORS,
    `${path}.primaryValue`,
    visitor,
  ),
  secondaryCategory: (owner, path, visitor) => visitChartFields(
    owner.secondaryCategory,
    CHART_AXIS_DIRECT_REFERENCE_VISITORS,
    `${path}.secondaryCategory`,
    visitor,
  ),
  secondaryValue: (owner, path, visitor) => visitChartFields(
    owner.secondaryValue,
    CHART_AXIS_DIRECT_REFERENCE_VISITORS,
    `${path}.secondaryValue`,
    visitor,
  ),
} satisfies ChartFieldVisitors<ChartAxesSpec>;

const CHART_SERIES_DIRECT_REFERENCE_VISITORS = {
  axisGroup: () => {},
  bubbleSizeSource: (owner, path, visitor) => visitChartRangeReference(
    owner.bubbleSizeSource,
    `${path}.bubbleSizeSource`,
    visitor,
  ),
  chartType: () => {},
  color: () => {},
  name: () => {},
  nameSource: (owner, path, visitor) => visitChartCellReference(
    owner.nameSource,
    `${path}.nameSource`,
    visitor,
  ),
  semanticKey: () => {},
  sourceIndex: () => {},
  style: () => {},
  valuesSource: (owner, path, visitor) => visitChartRangeReference(
    owner.valuesSource,
    `${path}.valuesSource`,
    visitor,
  ),
  xValuesSource: (owner, path, visitor) => visitChartRangeReference(
    owner.xValuesSource,
    `${path}.xValuesSource`,
    visitor,
  ),
} satisfies ChartFieldVisitors<ChartSeriesSpec>;

function visitChartDataSourceDirectReferences(
  source: ChartDataSource | undefined,
  path: string,
  visitor: ChartDirectReferenceVisitor,
): void {
  if (!source) return;
  switch (source.kind) {
    case "range":
      visitChartRangeReference(source, path, visitor);
      return;
    case "table":
    case "namedRange":
    case "pivotTableResult":
      return;
    default: {
      const exhaustive: never = source;
      return exhaustive;
    }
  }
}

const CHART_SPEC_DIRECT_REFERENCE_VISITORS = {
  axes: (owner, path, visitor) => visitChartFields(
    owner.axes,
    CHART_AXES_DIRECT_REFERENCE_VISITORS,
    `${path}.axes`,
    visitor,
  ),
  categorySource: (owner, path, visitor) => visitChartRangeReference(
    owner.categorySource,
    `${path}.categorySource`,
    visitor,
  ),
  categoryStyles: () => {},
  dataLabelOptions: () => {},
  dataLabels: () => {},
  dataOptions: () => {},
  legend: () => {},
  pivotChart: () => {},
  series: (owner, path, visitor) => owner.series?.forEach((series, index) => (
    visitChartFields(
      series,
      CHART_SERIES_DIRECT_REFERENCE_VISITORS,
      `${path}.series[${index}]`,
      visitor,
    )
  )),
  seriesStyles: () => {},
  showCategoryAxis: () => {},
  showGridlines: () => {},
  showLegend: () => {},
  showTitle: () => {},
  showValueAxis: () => {},
  source: (owner, path, visitor) => visitChartDataSourceDirectReferences(
    owner.source,
    `${path}.source`,
    visitor,
  ),
  style: () => {},
  title: () => {},
  titleOptions: (owner, path, visitor) => visitChartFields(
    owner.titleOptions,
    CHART_TITLE_DIRECT_REFERENCE_VISITORS,
    `${path}.titleOptions`,
    visitor,
  ),
  type: () => {},
} satisfies ChartFieldVisitors<ChartSheetObjectSpec>;

/** Exhaustive visitor for every format-neutral direct reference in a chart. */
export function visitWorkbookChartDirectReferences(
  chart: ChartSheetObjectSpec | undefined,
  visitor: ChartDirectReferenceVisitor,
): void {
  visitChartFields(chart, CHART_SPEC_DIRECT_REFERENCE_VISITORS, "chart", visitor);
}

function rewritePivotRangeSource(
  source: PivotRangeSource,
  context: MoveContext,
): PivotRangeSource {
  if (!isDirectRangeMoved(source.sheetId, source.range, context)) return source;
  return {
    ...source,
    revision: source.revision + 1,
    sheetId: context.input.targetSheetId,
    range: moveCellRange(source.range, context),
  };
}

function intersectsAnySkipRange(
  sheetId: string,
  ranges: readonly SelectionRange[],
  skipRanges: readonly WorkbookReferenceMoveFormulaSkipRange[],
): boolean {
  return skipRanges.some((skip) => skip.sheetId === sheetId && ranges.some(
    (range) => doBoundsIntersect(normalizeBounds(range), normalizeBounds(skip.range)),
  ));
}

function parseCellKey(key: string): CellCoord | null {
  const [rowPart, colPart] = key.split(",");
  const row = Number(rowPart);
  const col = Number(colPart);
  return Number.isInteger(row) && Number.isInteger(col) ? { row, col } : null;
}

function shouldSkipCurrentCellOwner(
  sheetId: string,
  coord: CellCoord,
  context: MoveContext,
  skipRanges: readonly WorkbookReferenceMoveSheetRange[],
): boolean {
  if (isDirectCellMoved(sheetId, coord, context)) return false;
  return intersectsAnySkipRange(
    sheetId,
    [{ start: coord, end: coord }],
    skipRanges,
  );
}

function shouldSkipRuleOwner(
  sheetId: string,
  ruleId: string,
  owners: readonly WorkbookReferenceMoveRuleOwner[],
): boolean {
  return owners.some((owner) => owner.sheetId === sheetId && owner.id === ruleId);
}

function error(
  code: WorkbookReferenceMoveError["code"],
  message: string,
  owner?: WorkbookReferenceMoveError["owner"],
): WorkbookReferenceMoveGuardResult {
  return { ok: false, error: { code, message, ...(owner ? { owner } : {}) } };
}

function partialReferenceError(
  sheetId: string,
  id: string,
  label: string,
): WorkbookReferenceMoveGuardResult {
  return error(
    "partialReferenceIntersection",
    `Cut cannot safely split the partially intersecting ${label}.`,
    { kind: "partialReference", sheetId, id },
  );
}

/**
 * Guards a formula whose host worksheet changes during a move. Workbook names
 * normally remain unqualified, but a same-named local on the target would
 * silently capture them unless the runtime has a usable workbook qualifier.
 */
export function preflightWorkbookFormulaForMove(
  document: SpreadsheetDocumentState,
  formula: string,
  hosts: WorkbookReferenceMoveFormulaHosts,
): WorkbookReferenceMoveGuardResult {
  if (
    hosts.referenceHostSheetId === hosts.outputHostSheetId
    || getUsableWorkbookQualifier(document, hosts.workbookName)
  ) {
    return { ok: true };
  }
  const conflict = getShadowedWorkbookNames(document, hosts).find(({ name }) => (
    formulaContainsUnqualifiedName(formula, name, hosts.functionRegistry)
  ));
  if (!conflict) return { ok: true };
  return error(
    "nameScopeConflict",
    `Cut cannot preserve the workbook-scoped name ${conflict.name} because the target worksheet has a same-named local and the workbook has no usable qualifier.`,
    { kind: "namedRange", sheetId: conflict.sheetId, id: conflict.key },
  );
}

export function preflightWorkbookCellFormulaForMove(
  document: SpreadsheetDocumentState,
  cell: Pick<CellData, "input">,
  hosts: WorkbookReferenceMoveFormulaHosts,
): WorkbookReferenceMoveGuardResult {
  return isFormulaInput(cell.input)
    ? preflightWorkbookFormulaForMove(document, cell.input, hosts)
    : { ok: true };
}

export function preflightWorkbookConditionalFormatRuleFormulasForMove(
  document: SpreadsheetDocumentState,
  rule: ConditionalFormatRule,
  hosts: WorkbookReferenceMoveFormulaHosts,
): WorkbookReferenceMoveGuardResult {
  let conflict: WorkbookReferenceMoveGuardResult | null = null;
  rewriteConditionalFormatConditionFormulas(rule.condition, (formula) => {
    if (!conflict) {
      const result = preflightWorkbookFormulaForMove(document, formula, hosts);
      if (!result.ok) conflict = result;
    }
    return formula;
  });
  return conflict ?? { ok: true };
}

export function preflightWorkbookDataValidationRuleFormulasForMove(
  document: SpreadsheetDocumentState,
  rule: DataValidationRule,
  hosts: WorkbookReferenceMoveFormulaHosts,
): WorkbookReferenceMoveGuardResult {
  let conflict: WorkbookReferenceMoveGuardResult | null = null;
  rewriteDataValidationConditionFormulas(rule.condition, (formula) => {
    if (!conflict) {
      const result = preflightWorkbookFormulaForMove(document, formula, hosts);
      if (!result.ok) conflict = result;
    }
    return formula;
  });
  return conflict ?? { ok: true };
}

function conditionalFormatHasPartialFormulaReference(
  document: SpreadsheetDocumentState,
  rule: ConditionalFormatRule,
  hostSheetId: string,
  context: MoveContext,
): boolean {
  let found = false;
  rewriteConditionalFormatConditionFormulas(rule.condition, (formula) => {
    found ||= formulaHasPartialRangeReference(
      formula,
      hostSheetId,
      context,
      document,
    );
    return formula;
  });
  return found;
}

function dataValidationHasPartialFormulaReference(
  document: SpreadsheetDocumentState,
  rule: DataValidationRule,
  hostSheetId: string,
  context: MoveContext,
): boolean {
  let found = false;
  rewriteDataValidationConditionFormulas(rule.condition, (formula) => {
    found ||= formulaHasPartialRangeReference(
      formula,
      hostSheetId,
      context,
      document,
    );
    return formula;
  });
  return found;
}

function getPartialChartRangeReferenceId(
  object: ChartSheetObject,
  context: MoveContext,
): string | null {
  let partialReferenceId: string | null = null;
  visitWorkbookChartDirectReferences(object.chart, (owner) => {
    if (
      partialReferenceId === null
      && owner.kind === "range"
      && isDirectRangePartiallyMoved(
        owner.reference.sheetId,
        owner.reference.range,
        context,
      )
    ) {
      partialReferenceId = owner.path.startsWith("chart.")
        ? owner.path.slice("chart.".length)
        : owner.path;
    }
  });
  return partialReferenceId;
}

type PartialReferenceMatch = {
  sheetId: string;
  referenceId?: string;
  label: string;
};

type ReferenceMoveKindHandlers<Owner extends { kind: string }> = {
  [Kind in Owner["kind"]]: {
    rewrite: (
      owner: Extract<Owner, { kind: Kind }>,
      context: MoveContext,
    ) => Owner;
    getPartialReference: (
      owner: Extract<Owner, { kind: Kind }>,
      context: MoveContext,
    ) => PartialReferenceMatch | null;
  };
};

const PIVOT_SOURCE_REFERENCE_MOVE_HANDLERS = {
  range: {
    rewrite: (source, context) => rewritePivotRangeSource(source, context),
    getPartialReference: (source, context) => isDirectRangePartiallyMoved(
      source.sheetId,
      source.range,
      context,
    ) ? {
        sheetId: source.sheetId,
        label: "Pivot source range",
      } : null,
  },
  table: {
    rewrite: (source) => source,
    getPartialReference: () => null,
  },
} satisfies ReferenceMoveKindHandlers<PivotSource>;

function rewritePivotSource(
  source: PivotSource,
  context: MoveContext,
): PivotSource {
  const handler = PIVOT_SOURCE_REFERENCE_MOVE_HANDLERS[source.kind];
  return handler.rewrite(source as never, context);
}

function getPivotSourcePartialReference(
  source: PivotSource,
  context: MoveContext,
): PartialReferenceMatch | null {
  const handler = PIVOT_SOURCE_REFERENCE_MOVE_HANDLERS[source.kind];
  return handler.getPartialReference(source as never, context);
}

const SHEET_OBJECT_REFERENCE_MOVE_HANDLERS = {
  chart: {
    rewrite: (object, context) => rewriteChartObject(object, context),
    getPartialReference: (object, context) => {
      const referenceId = getPartialChartRangeReferenceId(object, context);
      return referenceId ? {
        sheetId: object.sheetId,
        referenceId,
        label: "chart range reference",
      } : null;
    },
  },
  slicer: {
    rewrite: (object) => object,
    getPartialReference: () => null,
  },
  image: {
    rewrite: (object) => object,
    getPartialReference: () => null,
  },
} satisfies ReferenceMoveKindHandlers<SheetObject>;

function rewriteSheetObject(
  object: SheetObject,
  context: MoveContext,
): SheetObject {
  const handler = SHEET_OBJECT_REFERENCE_MOVE_HANDLERS[object.kind];
  return handler.rewrite(object as never, context);
}

function getSheetObjectPartialReference(
  object: SheetObject,
  context: MoveContext,
): PartialReferenceMatch | null {
  const handler = SHEET_OBJECT_REFERENCE_MOVE_HANDLERS[object.kind];
  return handler.getPartialReference(object as never, context);
}

/**
 * Rejects owners whose container semantics cannot be split or moved safely in
 * this bounded cut phase. It is read-only and completes every guard before any
 * reference rewrite can occur.
 */
export function preflightWorkbookReferenceMove(
  document: SpreadsheetDocumentState,
  input: WorkbookReferenceMoveInput,
  options: WorkbookReferenceMoveRewriteOptions = {},
): WorkbookReferenceMoveGuardResult {
  const sourceSheet = document.sheets[input.sourceSheetId];
  if (!sourceSheet) {
    return error("missingSourceSheet", "The cut source worksheet no longer exists.");
  }
  if (!document.sheets[input.targetSheetId]) {
    return error("missingTargetSheet", "The paste target worksheet no longer exists.");
  }
  const sourceBounds = normalizeBounds(input.sourceRange);

  for (const table of Object.values(document.tables)) {
    if (
      table.sheetId === input.sourceSheetId
      && doBoundsIntersect(sourceBounds, normalizeBounds(table.range))
    ) {
      return error(
        "tableIntersection",
        "Cut cannot move cells that intersect a table.",
        { kind: "table", sheetId: table.sheetId, id: table.id },
      );
    }
  }

  if (
    sourceSheet.filters
    && doBoundsIntersect(sourceBounds, normalizeBounds(sourceSheet.filters.range))
  ) {
    return error(
      "rangeFilterIntersection",
      "Cut cannot move cells that intersect an active worksheet range filter.",
      { kind: "rangeFilter", sheetId: sourceSheet.id },
    );
  }

  for (const [id, merge] of Object.entries(sourceSheet.merges)) {
    if (!doBoundsIntersect(sourceBounds, normalizeBounds(merge))) continue;
    return error(
      "mergeIntersection",
      "Cut cannot move cells that intersect a merged region.",
      { kind: "merge", sheetId: sourceSheet.id, id },
    );
  }

  const context = createMoveContext(document, input)!;
  for (const [sheetId, sheet] of Object.entries(document.sheets)) {
    for (const [key, cell] of Object.entries(sheet.cells)) {
      const coord = parseCellKey(key);
      if (
        coord
        && shouldSkipCurrentCellOwner(
          sheetId,
          coord,
          context,
          options.skipCellOwnerRanges ?? [],
        )
      ) continue;
      if (
        isFormulaInput(cell.input)
        && formulaHasPartialRangeReference(cell.input, sheetId, context, document)
      ) {
        return partialReferenceError(sheetId, key, "cell formula range reference");
      }
      if (
        cell.hyperlink?.kind === "range"
        && isDirectRangePartiallyMoved(
          cell.hyperlink.sheetId,
          cell.hyperlink.range,
          context,
        )
      ) {
        return partialReferenceError(sheetId, key, "range hyperlink target");
      }
    }

    for (const rule of sheet.conditionalFormats ?? []) {
      if (shouldSkipRuleOwner(
        sheetId,
        rule.id,
        options.skipConditionalFormatOwners ?? [],
      )) continue;
      if (conditionalFormatHasPartialFormulaReference(
        document,
        rule,
        sheetId,
        context,
      )) {
        return partialReferenceError(
          sheetId,
          rule.id,
          "conditional-format formula range reference",
        );
      }
    }
    for (const rule of sheet.dataValidationRules ?? []) {
      if (shouldSkipRuleOwner(
        sheetId,
        rule.id,
        options.skipDataValidationOwners ?? [],
      )) continue;
      if (
        rule.condition.kind === "list"
        && rule.condition.source.kind === "range"
        && !rule.condition.source.broken
        && isDirectRangePartiallyMoved(
          rule.condition.source.sheetId,
          rule.condition.source.range,
          context,
        )
      ) {
        return partialReferenceError(
          sheetId,
          rule.id,
          "data-validation list range source",
        );
      }
      if (dataValidationHasPartialFormulaReference(
        document,
        rule,
        sheetId,
        context,
      )) {
        return partialReferenceError(
          sheetId,
          rule.id,
          "data-validation formula range reference",
        );
      }
    }
  }

  for (const [key, owner] of Object.entries(document.namedRanges)) {
    if (
      !owner.refersTo
      && !owner.referenceError
      && isDirectRangePartiallyMoved(owner.sheetId, owner, context)
    ) {
      return partialReferenceError(
        owner.sheetId,
        key,
        "named range target",
      );
    }
    if (
      owner.refersTo
      && formulaHasPartialRangeReference(
        owner.refersTo,
        owner.sheetId,
        context,
        document,
      )
    ) {
      return partialReferenceError(
        owner.sheetId,
        key,
        "defined-name formula range reference",
      );
    }
  }

  for (const [key, table] of Object.entries(document.tables)) {
    for (const column of table.columns) {
      if (
        column.calculatedFormula
        && formulaHasPartialRangeReference(
          column.calculatedFormula,
          table.sheetId,
          context,
          document,
        )
      ) {
        return partialReferenceError(
          table.sheetId,
          `${key}:${column.id}:calculatedFormula`,
          "table calculated-column formula range reference",
        );
      }
      if (
        column.total?.customFormula
        && formulaHasPartialRangeReference(
          column.total.customFormula,
          table.sheetId,
          context,
          document,
        )
      ) {
        return partialReferenceError(
          table.sheetId,
          `${key}:${column.id}:customTotal`,
          "table total formula range reference",
        );
      }
    }
  }

  for (const [key, source] of Object.entries(document.pivotSources)) {
    const partialReference = getPivotSourcePartialReference(source, context);
    if (partialReference) {
      return partialReferenceError(
        partialReference.sheetId,
        partialReference.referenceId
          ? `${key}:${partialReference.referenceId}`
          : key,
        partialReference.label,
      );
    }
  }

  for (const [key, object] of Object.entries(document.sheetObjects)) {
    const partialReference = getSheetObjectPartialReference(object, context);
    if (partialReference) {
      return partialReferenceError(
        partialReference.sheetId,
        partialReference.referenceId
          ? `${key}:${partialReference.referenceId}`
          : key,
        partialReference.label,
      );
    }
  }

  return { ok: true };
}

type DocumentReferenceMoveVisitContext = {
  document: SpreadsheetDocumentState;
  move: MoveContext;
  skipFormulaRanges: readonly WorkbookReferenceMoveFormulaSkipRange[];
  skipCellOwnerRanges: readonly WorkbookReferenceMoveSheetRange[];
  functionRegistry?: FormulaFunctionRegistry;
  workbookName?: string;
};

type DocumentReferenceMoveFieldVisitors = {
  [Field in keyof SpreadsheetDocumentState]-?: (
    value: SpreadsheetDocumentState[Field],
    context: DocumentReferenceMoveVisitContext,
  ) => void;
};

/**
 * Runtime-consumed traversal for every durable document owner family. Adding
 * a SpreadsheetDocumentState field fails compilation until it has a visitor.
 */
const DOCUMENT_REFERENCE_MOVE_FIELD_VISITORS = {
  sheets: (sheets, context) => {
    for (const [sheetId, sheet] of Object.entries(sheets)) {
      const formulaHosts = {
        referenceHostSheetId: sheetId,
        outputHostSheetId: sheetId,
        functionRegistry: context.functionRegistry,
        workbookName: context.workbookName,
      };
      for (const [key, cell] of Object.entries(sheet.cells)) {
        const coord = parseCellKey(key);
        if (
          coord
          && shouldSkipCurrentCellOwner(
            sheetId,
            coord,
            context.move,
            context.skipCellOwnerRanges,
          )
        ) continue;
        const skipFormula = coord !== null && intersectsAnySkipRange(
          sheetId,
          [{ start: coord, end: coord }],
          context.skipFormulaRanges,
        );
        rewriteCellReferenceFieldsForMove(
          cell,
          {
            document: context.document,
            input: context.move.input,
            move: context.move,
            hosts: formulaHosts,
          },
          skipFormula
            ? CELL_FORMULA_REFERENCE_MOVE_FIELDS
            : NO_CELL_REFERENCE_MOVE_FIELDS,
        );
      }

      for (const rule of sheet.conditionalFormats ?? []) {
        rewriteWorkbookConditionalFormatRuleFormulasForMove(
          context.document,
          context.move.input,
          rule,
          formulaHosts,
        );
      }
      for (const rule of sheet.dataValidationRules ?? []) {
        rewriteWorkbookDataValidationRuleReferencesForMove(
          context.document,
          context.move.input,
          rule,
          formulaHosts,
        );
      }
    }
  },
  sheetOrder: () => {},
  namedRanges: (namedRanges, context) => {
    for (const [key, owner] of Object.entries(namedRanges)) {
      namedRanges[key] = rewriteNamedRange(
        context.document,
        owner,
        context.move,
        context.functionRegistry,
        context.workbookName,
      );
    }
  },
  tables: (tables, context) => {
    for (const [key, owner] of Object.entries(tables)) {
      tables[key] = rewriteTableFormulas(
        context.document,
        owner,
        context.move,
        context.functionRegistry,
        context.workbookName,
      );
    }
  },
  pivotSources: (pivotSources, context) => {
    for (const [key, source] of Object.entries(pivotSources)) {
      pivotSources[key] = rewritePivotSource(source, context.move);
    }
  },
  pivotTables: () => {},
  sheetObjects: (sheetObjects, context) => {
    for (const [key, object] of Object.entries(sheetObjects)) {
      sheetObjects[key] = rewriteSheetObject(object, context.move);
    }
  },
  config: () => {},
} satisfies DocumentReferenceMoveFieldVisitors;

function visitDocumentReferencesForMove(
  document: SpreadsheetDocumentState,
  context: DocumentReferenceMoveVisitContext,
): void {
  for (const field of Object.keys(
    DOCUMENT_REFERENCE_MOVE_FIELD_VISITORS,
  ) as (keyof SpreadsheetDocumentState)[]) {
    const visit = DOCUMENT_REFERENCE_MOVE_FIELD_VISITORS[field];
    visit(document[field] as never, context);
  }
}

/**
 * Rewrites the durable reference graph in a supplied detached document state.
 * It never calls the engine or commits on its own, so callers can combine it
 * with range transfer in one preflighted transaction.
 */
export function rewriteWorkbookReferencesForMove(
  document: SpreadsheetDocumentState,
  input: WorkbookReferenceMoveInput,
  options: WorkbookReferenceMoveRewriteOptions = {},
): WorkbookReferenceMoveGuardResult {
  const preflight = preflightWorkbookReferenceMove(document, input, options);
  if (!preflight.ok) return preflight;
  visitDocumentReferencesForMove(document, {
    document,
    move: createMoveContext(document, input)!,
    skipFormulaRanges: options.skipFormulaRanges ?? [],
    skipCellOwnerRanges: options.skipCellOwnerRanges ?? [],
    functionRegistry: options.functionRegistry,
    workbookName: options.workbookName,
  });

  return { ok: true };
}

import { type CellData, type CellValue, type ColumnStructuralTableOverride, type ColumnWidthWrite, type DeletedTableColumnInvalidation, MIN_ROW_HEIGHT, type MergeCommandResult, type MergeSelectionMode, type PivotRangeSource, type PivotSource, type PivotSourceId, type PivotTableId, type PivotTableResultState, type RectBounds, type RowStructuralEditKind, type RowStructuralTableOverride, type SelectionRange, type SpreadsheetDocumentState, type SpreadsheetPivotTable, type SpreadsheetTable, type SpreadsheetTableColumn, type SpreadsheetTableFilter, type SpreadsheetTableSortKey, type SpreadsheetTableStyleOptions, type StructuralEdit, type WorkbookCellDeleteShift, type WorkbookCellInsertShift, type Worksheet, type WorksheetColorTarget, type WorksheetFilter, type WorksheetFilterCriterion, type WorksheetFilterSort, type WorksheetFilterTarget, type WorksheetOutlineAxis, type WorksheetOutlineGroup, applyStructuralEditToWorkbook, areBoundsEqual, boundsToCellRange, boundsToRegion, canMergeBounds, canWorksheetOutlineGroupsCoexist, cellKey, cloneDocument, cloneFilterCriterion, clonePivotSource, cloneSpreadsheetPivotTable, cloneTableColumnTotal, cloneWorksheet, cloneWorksheetFilter, cloneWorksheetOutlineGroups, createPivotGeneratedRegion, createSpreadsheetTableColumnNames, doSpreadsheetTableRangesOverlap, ensureSheetMerges, evaluateWorksheetFilterRegions, findIntersectingMerges, getCellColorValue, getMergeTargets, getSpreadsheetTableBounds, getSpreadsheetTableColumnDataBodyBounds, getSpreadsheetTableFilterBounds, getWorksheetEffectiveHiddenColumns, getWorksheetEffectiveHiddenRows, getWorksheetFilterRegionsForSheet, getWorksheetFilterValueKey, getWorksheetOutlineGroupLevel, getWorksheetOutlineGroups, isError, isFormulaInput, isNumericValue, isPivotPlacementError, normalizeBounds, normalizeConditionalFormatRules, normalizeGridDimension, normalizeWorksheetColor, numericToApproxNumber, parseInput, sortWorksheetOutlineGroups, translateFormulaReferences, withCalculatedFormulaOverrides, worksheetFilterCriteriaEqual } from "./workbook-kernel-shared";
import {
  getOwnerCellForBorderEdge,
  normalizeBorderEdge,
  parseBorderEdgeKey,
} from "@msheet/core/borders";
import { doBoundsIntersect } from "@msheet/core/bounds";
import type { WorkbookKernelContext } from "./workbook-kernel-context";
import {
  countWorksheetRowBundleMetadataIds,
  permuteWorksheetRowBundleMetadata,
} from "./range-row-permutation";
import { planGeneratedIds } from "./generated-id";
import { projectWorkbookCellMutation } from "./cell-transfer";
import {
  formulaHasReferencesInvalidatedByStructuralEdit,
  formulaHasRangesPartiallyAffectedByStructuralEdit,
  rewriteFormulaReferencesForStructuralEdit,
  transformRangeForStructuralEdit,
} from "./structural";
import { visitWorkbookChartDirectReferences } from "./reference-move";
import { rewriteConditionalFormatConditionFormulas } from "./conditional-format-formulas";
import { rewriteDataValidationConditionFormulas } from "./data-validation";
import {
  applyProjectedStructuredReferenceMutationPlan,
  bindProjectedMutationPlanSourceDocument,
  buildStructuredReferenceOwnerIndex,
  createProjectedStructuredReferenceMutationPlan,
  getProjectedMutationPlanSourceDocument,
  type CellShiftDeleteMutationPlan,
} from "./projected-structured-reference-mutation";

function getCellShiftInsertOverflowBounds(edit: StructuralEdit): RectBounds | null {
  if (
    edit.kind !== "insert"
    || edit.orthogonalStart === undefined
    || edit.orthogonalEnd === undefined
  ) return null;
  const overflowStart = Math.max(edit.start, edit.limit - edit.count);
  return edit.axis === "row"
    ? {
        topLeft: { row: overflowStart, col: edit.orthogonalStart },
        bottomRight: { row: edit.limit - 1, col: edit.orthogonalEnd },
      }
    : {
        topLeft: { row: edit.orthogonalStart, col: overflowStart },
        bottomRight: { row: edit.orthogonalEnd, col: edit.limit - 1 },
      };
}

function areStructuralEditsExactlyEqual(
  left: Readonly<StructuralEdit>,
  right: Readonly<StructuralEdit>,
): boolean {
  return left.axis === right.axis
    && left.kind === right.kind
    && left.start === right.start
    && left.count === right.count
    && left.limit === right.limit
    && left.targetSheetId === right.targetSheetId
    && left.targetSheetName === right.targetSheetName
    && left.orthogonalStart === right.orthogonalStart
    && left.orthogonalEnd === right.orthogonalEnd;
}

function cloneCellShiftDeleteProjection(
  plan: CellShiftDeleteMutationPlan,
): SpreadsheetDocumentState {
  const snapshot = cloneDocument({
    sheets: plan.structuralProjection.sheets,
    sheetOrder: plan.beforeDocument.sheetOrder,
    namedRanges: plan.structuralProjection.namedRanges,
    tables: plan.projectedTables,
    pivotSources: plan.projectedPivotSources,
    pivotTables: plan.projectedPivotTables,
    sheetObjects: plan.structuralProjection.sheetObjects,
    config: plan.beforeDocument.config,
  });
  return {
    ...snapshot,
    pivotSources: snapshot.pivotSources ?? {},
    pivotTables: snapshot.pivotTables ?? {},
    sheetObjects: snapshot.sheetObjects ?? {},
  };
}

function isCoordInBounds(
  coord: { row: number; col: number },
  bounds: RectBounds,
): boolean {
  return coord.row >= bounds.topLeft.row
    && coord.row <= bounds.bottomRight.row
    && coord.col >= bounds.topLeft.col
    && coord.col <= bounds.bottomRight.col;
}

function hasOwnedBorderMatching(
  sheet: Worksheet,
  predicate: (coord: { row: number; col: number }) => boolean,
): boolean {
  return Object.entries(sheet.borderEdges).some(([key, edgeState]) => {
    const edge = parseBorderEdgeKey(key);
    if (!edge) return false;
    const normalized = normalizeBorderEdge(edgeState);
    return (["start", "end"] as const).some((owner) => {
      const contribution = owner === "start" ? normalized.start : normalized.end;
      const coord = contribution ? getOwnerCellForBorderEdge(edge, owner) : null;
      return coord ? predicate(coord) : false;
    });
  });
}

function chartHasUnsafeDirectReference(
  object: SpreadsheetDocumentState["sheetObjects"][string],
  context: CellShiftUnsafeOwnerContext,
): boolean {
  if (object.kind !== "chart") return false;
  let found = false;
  visitWorkbookChartDirectReferences(object.chart, (owner) => {
    if (found) return;
    found = owner.kind === "range"
      ? context.rangeIsUnsafe(owner.reference.range, owner.reference.sheetId)
      : context.coordIsUnsafe(owner.reference.cell, owner.reference.sheetId);
  });
  return found;
}

type CellShiftOwnerFieldPolicy<Value, Owner, Context> =
  | {
      kind: "check";
      hasUnsafeOwner: (value: Value, owner: Owner, context: Context) => boolean;
    }
  | { kind: "no-op"; reason: string }
  | { kind: "delegated"; reason: string };

type ExhaustiveCellShiftOwnerFieldPolicies<Owner, Context> = {
  [Field in keyof Owner]-?: CellShiftOwnerFieldPolicy<Owner[Field], Owner, Context>;
};

interface CellShiftUnsafeOwnerContext {
  host: WorkbookKernelContext;
  edit: StructuralEdit;
  coordIsUnsafe(coord: { row: number; col: number }, sheetId: string): boolean;
  rangeIsUnsafe(range: SelectionRange, sheetId: string): boolean;
  formulaIsUnsafe(formula: string, hostSheetName: string): boolean;
  hasUnsafePivotGeneratedRegion(): boolean;
  ownerCoordSurvives(coord: { row: number; col: number }, sheetId: string): boolean;
  ownerRangeSurvives(range: SelectionRange, sheetId: string): boolean;
  tableSurvives(tableStorageKey: string): boolean;
  tableColumnSurvives(tableStorageKey: string, sourceColumnOrdinal: number): boolean;
}

function noUnsafeCellShiftEffect(reason: string) {
  return { kind: "no-op", reason } as const;
}

function delegatedUnsafeCellShiftCheck(reason: string) {
  return { kind: "delegated", reason } as const;
}

function hasUnsafeCellShiftOwnerInFields<Owner extends object, Context>(
  owner: Owner,
  policies: ExhaustiveCellShiftOwnerFieldPolicies<Owner, Context>,
  context: Context,
): boolean {
  for (const field of Object.keys(policies) as Array<keyof Owner>) {
    const policy = policies[field];
    if (policy.kind !== "check") continue;
    const check = policy.hasUnsafeOwner as (
      value: Owner[keyof Owner],
      candidate: Owner,
      candidateContext: Context,
    ) => boolean;
    if (check(owner[field], owner, context)) return true;
  }
  return false;
}

interface WorksheetNestedUnsafeOwnerContext {
  unsafe: CellShiftUnsafeOwnerContext;
  sheet: Worksheet;
  sheetStorageKey: string;
}

interface WorksheetUnsafeOwnerContext extends CellShiftUnsafeOwnerContext {
  sheetStorageKey: string;
}

const CELL_DATA_CELL_SHIFT_UNSAFE_OWNER_POLICIES = {
  input: {
    kind: "check",
    hasUnsafeOwner: (input, _cell, context) => (
      context.unsafe.formulaIsUnsafe(input, context.sheet.name)
    ),
  },
  value: noUnsafeCellShiftEffect(
    "target-edge CellData ownership is checked by the worksheet cell-key visitor",
  ),
  source: noUnsafeCellShiftEffect(
    "target-edge CellData ownership is checked by the worksheet cell-key visitor",
  ),
  format: noUnsafeCellShiftEffect(
    "target-edge CellData ownership is checked by the worksheet cell-key visitor",
  ),
  spill: noUnsafeCellShiftEffect(
    "target-edge CellData ownership is checked by the worksheet cell-key visitor",
  ),
  hyperlink: {
    kind: "check",
    hasUnsafeOwner: (hyperlink, _cell, context) => (
      hyperlink?.kind === "range"
      && context.unsafe.rangeIsUnsafe(hyperlink.range, hyperlink.sheetId)
    ),
  },
  note: noUnsafeCellShiftEffect(
    "target-edge CellData ownership is checked by the worksheet cell-key visitor",
  ),
  commentThread: noUnsafeCellShiftEffect(
    "target-edge CellData ownership is checked by the worksheet cell-key visitor",
  ),
} satisfies ExhaustiveCellShiftOwnerFieldPolicies<CellData, WorksheetNestedUnsafeOwnerContext>;

type WorkbookWorksheetPrintSettings = NonNullable<Worksheet["printSettings"]>;
const PRINT_SETTINGS_CELL_SHIFT_UNSAFE_OWNER_POLICIES = {
  orientation: noUnsafeCellShiftEffect("cell shifts preserve page orientation"),
  paperSize: noUnsafeCellShiftEffect("cell shifts preserve paper size"),
  margins: noUnsafeCellShiftEffect("cell shifts preserve page margins"),
  scaling: noUnsafeCellShiftEffect("cell shifts preserve page scaling"),
  printGridlines: noUnsafeCellShiftEffect("cell shifts preserve print presentation"),
  printHeadings: noUnsafeCellShiftEffect("cell shifts preserve print presentation"),
  printArea: {
    kind: "check",
    hasUnsafeOwner: (ranges, _settings, context) => (
      (ranges ?? []).some((range) => (
        context.unsafe.rangeIsUnsafe(range, context.sheetStorageKey)
      ))
    ),
  },
  manualRowBreaks: noUnsafeCellShiftEffect("cell shifts preserve whole-row page breaks"),
  manualColumnBreaks: noUnsafeCellShiftEffect(
    "cell shifts preserve whole-column page breaks",
  ),
  repeatRows: noUnsafeCellShiftEffect("cell shifts preserve print-title rows"),
  repeatColumns: noUnsafeCellShiftEffect("cell shifts preserve print-title columns"),
  headerFooter: noUnsafeCellShiftEffect("cell shifts preserve header and footer content"),
} satisfies ExhaustiveCellShiftOwnerFieldPolicies<
  WorkbookWorksheetPrintSettings,
  WorksheetNestedUnsafeOwnerContext
>;

type WorkbookWorksheetProtection = NonNullable<Worksheet["protection"]>;
const PROTECTION_CELL_SHIFT_UNSAFE_OWNER_POLICIES = {
  permissions: noUnsafeCellShiftEffect("cell shifts preserve protection permissions"),
  verifier: noUnsafeCellShiftEffect("cell shifts preserve protection verifier metadata"),
  editableRanges: {
    kind: "check",
    hasUnsafeOwner: (editableRanges, _protection, context) => (
      (editableRanges ?? []).some((editableRange) => (
        editableRange.ranges.some((range) => (
          context.unsafe.rangeIsUnsafe(range, context.sheetStorageKey)
        ))
      ))
    ),
  },
} satisfies ExhaustiveCellShiftOwnerFieldPolicies<
  WorkbookWorksheetProtection,
  WorksheetNestedUnsafeOwnerContext
>;

// Compile-time parity contract: adding any durable Worksheet field requires an
// explicit overflow classification here before the package can build.
const WORKSHEET_CELL_SHIFT_UNSAFE_OWNER_POLICIES = {
  id: noUnsafeCellShiftEffect("worksheet identity is not structurally transformed"),
  name: noUnsafeCellShiftEffect("worksheet identity is not structurally transformed"),
  visibility: noUnsafeCellShiftEffect("worksheet presentation metadata is unchanged"),
  showGridlines: noUnsafeCellShiftEffect("worksheet presentation metadata is unchanged"),
  tabColor: noUnsafeCellShiftEffect("worksheet presentation metadata is unchanged"),
  gridRows: noUnsafeCellShiftEffect("cell shifts retain the worksheet grid dimensions"),
  gridCols: noUnsafeCellShiftEffect("cell shifts retain the worksheet grid dimensions"),
  cells: {
    kind: "check",
    hasUnsafeOwner: (cells, sheet, context) => {
      const hasUnsafeCell = Object.keys(cells).some((key) => {
        const [row, col] = key.split(",").map((part) => Number.parseInt(part, 10));
        return context.coordIsUnsafe({ row, col }, context.sheetStorageKey);
      });
      if (hasUnsafeCell) return true;
      return Object.entries(cells).some(([key, cell]) => {
        const [row, col] = key.split(",").map((part) => Number.parseInt(part, 10));
        return context.ownerCoordSurvives({ row, col }, context.sheetStorageKey)
          && hasUnsafeCellShiftOwnerInFields(
            cell,
            CELL_DATA_CELL_SHIFT_UNSAFE_OWNER_POLICIES,
            { unsafe: context, sheet, sheetStorageKey: context.sheetStorageKey },
          );
      });
    },
  },
  borderEdges: {
    kind: "check",
    hasUnsafeOwner: (_borderEdges, sheet, context) => (
      hasOwnedBorderMatching(
        sheet,
        (coord) => context.coordIsUnsafe(coord, context.sheetStorageKey),
      )
    ),
  },
  merges: {
    kind: "check",
    hasUnsafeOwner: (merges, _sheet, context) => (
      Object.values(merges).some((merge) => (
        context.rangeIsUnsafe(merge, context.sheetStorageKey)
      ))
    ),
  },
  columnWidths: noUnsafeCellShiftEffect("cell shifts do not transform whole-column sizing"),
  rowHeights: noUnsafeCellShiftEffect("cell shifts do not transform whole-row sizing"),
  hiddenColumns: noUnsafeCellShiftEffect("cell shifts do not transform whole-column visibility"),
  hiddenRows: noUnsafeCellShiftEffect("cell shifts do not transform whole-row visibility"),
  filteredRows: delegatedUnsafeCellShiftCheck(
    "filtered row indexes transform only with their checked filter range",
  ),
  rowGroups: noUnsafeCellShiftEffect("cell shifts do not transform whole-row outline groups"),
  columnGroups: noUnsafeCellShiftEffect(
    "cell shifts do not transform whole-column outline groups",
  ),
  frozenRows: noUnsafeCellShiftEffect("cell shifts do not transform freeze panes"),
  frozenColumns: noUnsafeCellShiftEffect("cell shifts do not transform freeze panes"),
  filters: {
    kind: "check",
    hasUnsafeOwner: (filter, _sheet, context) => (
      filter !== undefined
      && context.rangeIsUnsafe(filter.range, context.sheetStorageKey)
    ),
  },
  conditionalFormats: {
    kind: "check",
    hasUnsafeOwner: (rules, sheet, context) => (rules ?? []).some((rule) => {
      if (!rule.ranges.some((range) => (
        context.ownerRangeSurvives(range, context.sheetStorageKey)
      ))) {
        return false;
      }
      if (
        rule.ranges.some((range) => (
          context.rangeIsUnsafe(range, context.sheetStorageKey)
        ))
      ) return true;
      let unsafe = false;
      rewriteConditionalFormatConditionFormulas(rule.condition, (formula) => {
        unsafe ||= context.formulaIsUnsafe(formula, sheet.name);
        return formula;
      });
      return unsafe;
    }),
  },
  dataValidationRules: {
    kind: "check",
    hasUnsafeOwner: (rules, sheet, context) => (rules ?? []).some((rule) => {
      if (!rule.ranges.some((range) => (
        context.ownerRangeSurvives(range, context.sheetStorageKey)
      ))) {
        return false;
      }
      if (
        rule.ranges.some((range) => (
          context.rangeIsUnsafe(range, context.sheetStorageKey)
        ))
        || (
          rule.condition.kind === "list"
          && rule.condition.source.kind === "range"
          && !rule.condition.source.broken
          && context.rangeIsUnsafe(
            rule.condition.source.range,
            rule.condition.source.sheetId,
          )
        )
      ) return true;
      let unsafe = false;
      rewriteDataValidationConditionFormulas(rule.condition, (formula) => {
        unsafe ||= context.formulaIsUnsafe(formula, sheet.name);
        return formula;
      });
      return unsafe;
    }),
  },
  printSettings: {
    kind: "check",
    hasUnsafeOwner: (settings, sheet, context) => settings !== undefined
      && hasUnsafeCellShiftOwnerInFields(
        settings,
        PRINT_SETTINGS_CELL_SHIFT_UNSAFE_OWNER_POLICIES,
        { unsafe: context, sheet, sheetStorageKey: context.sheetStorageKey },
      ),
  },
  protection: {
    kind: "check",
    hasUnsafeOwner: (protection, sheet, context) => protection !== undefined
      && hasUnsafeCellShiftOwnerInFields(
        protection,
        PROTECTION_CELL_SHIFT_UNSAFE_OWNER_POLICIES,
        { unsafe: context, sheet, sheetStorageKey: context.sheetStorageKey },
      ),
  },
} satisfies ExhaustiveCellShiftOwnerFieldPolicies<Worksheet, WorksheetUnsafeOwnerContext>;

interface NamedRangeUnsafeOwnerContext {
  unsafe: CellShiftUnsafeOwnerContext;
  document: SpreadsheetDocumentState;
}

type WorkbookNamedRange = SpreadsheetDocumentState["namedRanges"][string];
const NAMED_RANGE_CELL_SHIFT_UNSAFE_OWNER_POLICIES = {
  name: noUnsafeCellShiftEffect("defined-name identity is unchanged"),
  sheetId: noUnsafeCellShiftEffect("defined-name host identity is unchanged"),
  start: {
    kind: "check",
    hasUnsafeOwner: (_start, namedRange, context) => (
      namedRange.refersTo === undefined
      && context.unsafe.rangeIsUnsafe(namedRange, namedRange.sheetId)
    ),
  },
  end: delegatedUnsafeCellShiftCheck("rectangular bounds are checked from start"),
  scope: noUnsafeCellShiftEffect("defined-name scope is unchanged"),
  source: delegatedUnsafeCellShiftCheck("Pivot result ownership is checked by Pivot policies"),
  referenceError: noUnsafeCellShiftEffect("pre-existing reference errors are unchanged"),
  refersTo: {
    kind: "check",
    hasUnsafeOwner: (refersTo, namedRange, context) => {
      if (!refersTo) return false;
      const hostSheetName = context.document.sheets[namedRange.sheetId]?.name;
      return hostSheetName !== undefined
        && context.unsafe.formulaIsUnsafe(refersTo, hostSheetName);
    },
  },
  baseCell: {
    kind: "check",
    hasUnsafeOwner: (baseCell, namedRange, context) => (
      namedRange.refersTo !== undefined
      && context.unsafe.coordIsUnsafe(baseCell ?? namedRange.start, namedRange.sheetId)
    ),
  },
  comment: noUnsafeCellShiftEffect("defined-name annotations are unchanged"),
} satisfies ExhaustiveCellShiftOwnerFieldPolicies<WorkbookNamedRange, NamedRangeUnsafeOwnerContext>;

interface TableUnsafeOwnerContext {
  unsafe: CellShiftUnsafeOwnerContext;
  document: SpreadsheetDocumentState;
  table: SpreadsheetTable;
  tableStorageKey: string;
  hostSheetName: string | undefined;
}

type WorkbookTableColumnTotal = NonNullable<SpreadsheetTableColumn["total"]>;
const TABLE_COLUMN_TOTAL_CELL_SHIFT_UNSAFE_OWNER_POLICIES = {
  function: noUnsafeCellShiftEffect("built-in total functions contain no workbook reference"),
  customFormula: {
    kind: "check",
    hasUnsafeOwner: (customFormula, _total, context) => (
      customFormula !== undefined
      && context.hostSheetName !== undefined
      && context.unsafe.formulaIsUnsafe(customFormula, context.hostSheetName)
    ),
  },
} satisfies ExhaustiveCellShiftOwnerFieldPolicies<WorkbookTableColumnTotal, TableUnsafeOwnerContext>;

const TABLE_COLUMN_CELL_SHIFT_UNSAFE_OWNER_POLICIES = {
  id: noUnsafeCellShiftEffect("table-column identity is unchanged"),
  name: noUnsafeCellShiftEffect("table-column identity is unchanged"),
  index: noUnsafeCellShiftEffect("table-column placement is covered by the table range"),
  calculatedFormula: {
    kind: "check",
    hasUnsafeOwner: (formula, _column, context) => (
      formula !== undefined
      && context.hostSheetName !== undefined
      && context.unsafe.formulaIsUnsafe(formula, context.hostSheetName)
    ),
  },
  calculatedFormulaOverrides: noUnsafeCellShiftEffect(
    "override row ownership is covered by the table range",
  ),
  total: {
    kind: "check",
    hasUnsafeOwner: (total, _column, context) => total !== undefined
      && hasUnsafeCellShiftOwnerInFields(
        total,
        TABLE_COLUMN_TOTAL_CELL_SHIFT_UNSAFE_OWNER_POLICIES,
        context,
      ),
  },
} satisfies ExhaustiveCellShiftOwnerFieldPolicies<SpreadsheetTableColumn, TableUnsafeOwnerContext>;

const TABLE_CELL_SHIFT_UNSAFE_OWNER_POLICIES = {
  id: noUnsafeCellShiftEffect("table identity is unchanged"),
  name: noUnsafeCellShiftEffect("table identity is unchanged"),
  sheetId: noUnsafeCellShiftEffect("table host identity is unchanged"),
  range: {
    kind: "check",
    hasUnsafeOwner: (range, table, context) => (
      context.unsafe.rangeIsUnsafe(range, table.sheetId)
    ),
  },
  hasHeaders: noUnsafeCellShiftEffect("table layout is covered by the table range"),
  showTotals: noUnsafeCellShiftEffect("table layout is covered by the table range"),
  style: noUnsafeCellShiftEffect("table style is unchanged"),
  columns: {
    kind: "check",
    hasUnsafeOwner: (columns, _table, context) => columns.some((column, columnOrdinal) => (
      context.unsafe.tableColumnSurvives(context.tableStorageKey, columnOrdinal)
      && hasUnsafeCellShiftOwnerInFields(
          column,
          TABLE_COLUMN_CELL_SHIFT_UNSAFE_OWNER_POLICIES,
          context,
        )
    )),
  },
  filter: delegatedUnsafeCellShiftCheck("table filter ownership is covered by the table range"),
} satisfies ExhaustiveCellShiftOwnerFieldPolicies<SpreadsheetTable, TableUnsafeOwnerContext>;

// Compile-time parity contract: every durable document owner family must be
// checked, explicitly delegated, or declared irrelevant to cell-shift overflow.
const DOCUMENT_CELL_SHIFT_UNSAFE_OWNER_POLICIES = {
  sheets: {
    kind: "check",
    hasUnsafeOwner: (sheets, _document, context) => (
      Object.entries(sheets).some(([sheetStorageKey, sheet]) => (
        hasUnsafeCellShiftOwnerInFields(
          sheet,
          WORKSHEET_CELL_SHIFT_UNSAFE_OWNER_POLICIES,
          { ...context, sheetStorageKey },
        )
      ))
    ),
  },
  sheetOrder: noUnsafeCellShiftEffect("cell shifts do not add, remove, or reorder sheets"),
  namedRanges: {
    kind: "check",
    hasUnsafeOwner: (namedRanges, document, context) => (
      Object.values(namedRanges).some((namedRange) => hasUnsafeCellShiftOwnerInFields(
        namedRange,
        NAMED_RANGE_CELL_SHIFT_UNSAFE_OWNER_POLICIES,
        { unsafe: context, document },
      ))
    ),
  },
  tables: {
    kind: "check",
    hasUnsafeOwner: (tables, document, context) => (
      Object.entries(tables).some(([tableStorageKey, table]) => (
        context.tableSurvives(tableStorageKey)
        && hasUnsafeCellShiftOwnerInFields(
          table,
          TABLE_CELL_SHIFT_UNSAFE_OWNER_POLICIES,
          {
            unsafe: context,
            document,
            table,
            tableStorageKey,
            hostSheetName: document.sheets[table.sheetId]?.name,
          },
        )
      ))
    ),
  },
  pivotSources: {
    kind: "check",
    hasUnsafeOwner: (sources, _document, context) => (
      Object.values(sources).some((source) => (
        source.kind === "range"
        && context.rangeIsUnsafe(source.range, source.sheetId)
      ))
    ),
  },
  pivotTables: {
    kind: "check",
    hasUnsafeOwner: (_pivotTables, _document, context) => (
      context.hasUnsafePivotGeneratedRegion()
    ),
  },
  sheetObjects: {
    kind: "check",
    hasUnsafeOwner: (objects, _document, context) => (
      Object.values(objects).some((object) => (
        context.coordIsUnsafe(object.anchor.cell, object.sheetId)
        || (
          context.ownerCoordSurvives(object.anchor.cell, object.sheetId)
          && chartHasUnsafeDirectReference(object, context)
        )
      ))
    ),
  },
  config: noUnsafeCellShiftEffect("cell shifts retain workbook grid configuration"),
} satisfies ExhaustiveCellShiftOwnerFieldPolicies<
  SpreadsheetDocumentState,
  CellShiftUnsafeOwnerContext
>;

function hasCellShiftInsertOverflowOwner(
  host: WorkbookKernelContext,
  edit: StructuralEdit,
  bounds: RectBounds,
): boolean {
  const context: CellShiftUnsafeOwnerContext = {
    host,
    edit,
    coordIsUnsafe: (coord, sheetId) => (
      sheetId === edit.targetSheetId && isCoordInBounds(coord, bounds)
    ),
    rangeIsUnsafe: (range, sheetId) => (
      sheetId === edit.targetSheetId
      && doBoundsIntersect(bounds, normalizeBounds(range))
    ),
    formulaIsUnsafe: (formula, hostSheetName) => (
      formulaHasReferencesInvalidatedByStructuralEdit(
        formula,
        edit,
        hostSheetName,
        { locale: host.locale, decimalSeparator: host.decimalSeparator },
      )
    ),
    hasUnsafePivotGeneratedRegion: () => host.hasPivotGeneratedRegionIntersection(
      edit.targetSheetId,
      bounds,
    ),
    ownerCoordSurvives: () => true,
    ownerRangeSurvives: () => true,
    tableSurvives: () => true,
    tableColumnSurvives: () => true,
  };
  return hasUnsafeCellShiftOwnerInFields(
    host.state,
    DOCUMENT_CELL_SHIFT_UNSAFE_OWNER_POLICIES,
    context,
  );
}

function hasCellShiftDeletePartialOwner(
  host: WorkbookKernelContext,
  edit: StructuralEdit,
  plan: CellShiftDeleteMutationPlan,
): boolean {
  if (edit.kind !== "delete") return false;
  const before = plan.beforeDocument;
  const ownerRangeSurvives = (range: SelectionRange, sheetId: string): boolean => (
    sheetId !== edit.targetSheetId
    || transformRangeForStructuralEdit(range, edit) !== null
  );
  const rangeIsUnsafe = (range: SelectionRange, sheetId: string): boolean => {
    if (sheetId !== edit.targetSheetId) return false;
    const bounds = normalizeBounds(range);
    return host.isBoundsAffectedByStructuralEdit(bounds, edit)
      && host.getStructuralLaneRelation(bounds, edit) === "partial";
  };
  const context: CellShiftUnsafeOwnerContext = {
    host,
    edit,
    // A single coordinate has an exact delete/shift projection. Only
    // rectangle owners that straddle the lane are non-representable.
    coordIsUnsafe: () => false,
    rangeIsUnsafe,
    formulaIsUnsafe: (formula, hostSheetName) => (
      formulaHasRangesPartiallyAffectedByStructuralEdit(
        formula,
        edit,
        hostSheetName,
        { locale: host.locale, decimalSeparator: host.decimalSeparator },
      )
    ),
    // Pivot-generated ownership already has a dedicated structural preflight
    // with access to its runtime-only generated regions.
    hasUnsafePivotGeneratedRegion: () => false,
    ownerCoordSurvives: (coord, sheetId) => ownerRangeSurvives(
      { start: coord, end: coord },
      sheetId,
    ),
    ownerRangeSurvives,
    tableSurvives: (tableStorageKey) => (
      plan.projectedTables[tableStorageKey] !== undefined
    ),
    tableColumnSurvives: (tableStorageKey, sourceColumnOrdinal) => (
      plan.projectedTableColumnOrdinals.get(tableStorageKey)?.[sourceColumnOrdinal] !== null
      && plan.projectedTableColumnOrdinals.get(tableStorageKey)?.[sourceColumnOrdinal] !== undefined
    ),
  };
  return hasUnsafeCellShiftOwnerInFields(
    before,
    DOCUMENT_CELL_SHIFT_UNSAFE_OWNER_POLICIES,
    context,
  );
}

function isProtectedCellShiftDeleteLaneEditable(
  sheet: Worksheet,
  edit: StructuralEdit,
): boolean {
  if (!sheet.protection) return true;
  if (
    edit.kind !== "delete"
    || edit.orthogonalStart === undefined
    || edit.orthogonalEnd === undefined
  ) return false;

  const openRanges = (sheet.protection.editableRanges ?? [])
    .filter((editableRange) => editableRange.access.kind === "open")
    .flatMap((editableRange) => editableRange.ranges.map(normalizeBounds));
  const unlockedByOrthogonal = new Map<number, number[]>();
  for (const [key, cell] of Object.entries(sheet.cells)) {
    if (cell.format?.locked !== false) continue;
    const [row, col] = key.split(",").map((part) => Number.parseInt(part, 10));
    const axis = edit.axis === "row" ? row : col;
    const orthogonal = edit.axis === "row" ? col : row;
    if (
      axis < edit.start
      || axis >= edit.limit
      || orthogonal < edit.orthogonalStart
      || orthogonal > edit.orthogonalEnd
    ) continue;
    const indexes = unlockedByOrthogonal.get(orthogonal) ?? [];
    indexes.push(axis);
    unlockedByOrthogonal.set(orthogonal, indexes);
  }

  for (
    let orthogonal = edit.orthogonalStart;
    orthogonal <= edit.orthogonalEnd;
    orthogonal += 1
  ) {
    const intervals: Array<{ start: number; end: number }> = [];
    for (const bounds of openRanges) {
      const orthogonalStart = edit.axis === "row"
        ? bounds.topLeft.col
        : bounds.topLeft.row;
      const orthogonalEnd = edit.axis === "row"
        ? bounds.bottomRight.col
        : bounds.bottomRight.row;
      if (orthogonal < orthogonalStart || orthogonal > orthogonalEnd) continue;
      intervals.push({
        start: Math.max(
          edit.start,
          edit.axis === "row" ? bounds.topLeft.row : bounds.topLeft.col,
        ),
        end: Math.min(
          edit.limit - 1,
          edit.axis === "row" ? bounds.bottomRight.row : bounds.bottomRight.col,
        ),
      });
    }
    for (const index of unlockedByOrthogonal.get(orthogonal) ?? []) {
      intervals.push({ start: index, end: index });
    }
    intervals.sort((left, right) => left.start - right.start || left.end - right.end);
    let coveredThrough = edit.start - 1;
    for (const interval of intervals) {
      if (interval.end < edit.start || interval.start > coveredThrough + 1) continue;
      coveredThrough = Math.max(coveredThrough, interval.end);
      if (coveredThrough >= edit.limit - 1) break;
    }
    if (coveredThrough < edit.limit - 1) return false;
  }
  return true;
}

function getDeletedStructuredReferenceInvalidations(
  host: WorkbookKernelContext,
  before: SpreadsheetDocumentState,
  edit: StructuralEdit,
  projectedTables: Readonly<Record<string, SpreadsheetTable>>,
): DeletedTableColumnInvalidation[] {
  const invalidations = edit.axis === "column"
    ? host.getDeletedTableColumnInvalidationsForColumnStructuralEdit(
        before.tables,
        edit,
      ).map((invalidation) => ({
        ...invalidation,
        columnNames: [...invalidation.columnNames],
      }))
    : [];
  const invalidationsByTableStorageKey = new Map(
    invalidations.flatMap((invalidation) => invalidation.tableStorageKey === undefined
      ? []
      : [[invalidation.tableStorageKey, invalidation] as const]),
  );
  for (const [tableStorageKey, table] of Object.entries(before.tables)) {
    if (projectedTables[tableStorageKey]) continue;
    const existing = invalidationsByTableStorageKey.get(tableStorageKey);
    if (existing) {
      existing.tableDeleted = true;
      continue;
    }
    const invalidation: DeletedTableColumnInvalidation = {
      tableId: table.id,
      tableStorageKey,
      tableName: table.name,
      columnNames: table.columns.map((column) => column.name),
      tableDeleted: true,
    };
    invalidations.push(invalidation);
    invalidationsByTableStorageKey.set(tableStorageKey, invalidation);
  }
  return invalidations;
}

export const structureMethods = {
  canMergeRange(this: WorkbookKernelContext, sheetId: string, bounds: RectBounds, mode: MergeSelectionMode = "all"): MergeCommandResult {
    const sheet = this.state.sheets[sheetId];
    const normalized = normalizeBounds(bounds);
    if (sheet) {
      const grid = this.getSheetGridSize(sheetId);
      if (
        !Number.isSafeInteger(normalized.topLeft.row)
        || !Number.isSafeInteger(normalized.topLeft.col)
        || !Number.isSafeInteger(normalized.bottomRight.row)
        || !Number.isSafeInteger(normalized.bottomRight.col)
        || normalized.topLeft.row < 0
        || normalized.topLeft.col < 0
        || normalized.bottomRight.row >= grid.rows
        || normalized.bottomRight.col >= grid.cols
      ) {
        return { ok: false, reason: "out-of-grid" };
      }
    }
    const result = canMergeBounds(sheet, normalized, mode);
    if (
      result.ok
      && result.changed !== false
      && this.hasPivotGeneratedRegionIntersection(sheetId, normalized)
    ) {
      return { ok: false, reason: "protected-region" };
    }
    return result;
  },

  mergeRange(this: WorkbookKernelContext, sheetId: string, bounds: RectBounds, mode: MergeSelectionMode = "all"): MergeCommandResult {
    const preflight = this.canMergeRange(sheetId, bounds, mode);
    if (!preflight.ok || preflight.changed === false) return preflight;

    this.updateDocument((document) => {
      const sheet = document.sheets[sheetId];
      if (!sheet) return;

      const targets = getMergeTargets(bounds, mode);
      const merges = ensureSheetMerges(sheet);

      for (const target of targets) {
        const anchor = target.topLeft;
        const anchorKey = cellKey(anchor.row, anchor.col);
        merges[anchorKey] = boundsToRegion(target);

        for (let row = target.topLeft.row; row <= target.bottomRight.row; row++) {
          for (let col = target.topLeft.col; col <= target.bottomRight.col; col++) {
            if (row === anchor.row && col === anchor.col) continue;
            delete sheet.cells[cellKey(row, col)];
          }
        }
      }

      this.rebuildFormulaPlan(document);
    });

    return { ok: true, changed: true };
  },

  hasMergeInRange(this: WorkbookKernelContext, sheetId: string, bounds: RectBounds): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return false;
    return findIntersectingMerges(sheet, normalizeBounds(bounds)).length > 0;
  },

  splitRange(this: WorkbookKernelContext, sheetId: string, bounds: RectBounds): boolean {
    if (!this.hasMergeInRange(sheetId, bounds)) return false;

    this.updateDocument((document) => {
      const sheet = document.sheets[sheetId];
      if (!sheet) return;

      const merges = ensureSheetMerges(sheet);
      for (const { key } of findIntersectingMerges(sheet, normalizeBounds(bounds))) {
        delete merges[key];
      }
    });

    return true;
  },

  setColumnWidth(this: WorkbookKernelContext, sheetId: string, col: number, width: number): void {
    this.setColumnWidths(sheetId, [{ col, width }]);
  },

  setColumnWidths(this: WorkbookKernelContext, sheetId: string, writes: Iterable<ColumnWidthWrite>): boolean {
    const entries = new Map<number, number | null>();
    for (const write of writes) {
      entries.set(write.col, write.width === null ? null : Math.max(30, write.width));
    }
    if (entries.size === 0) return false;

    const currentSheet = this.state.sheets[sheetId];
    if (!currentSheet) return false;

    let changed = false;
    for (const [col, width] of entries) {
      const currentWidth = currentSheet.columnWidths[col];
      if (width === null) {
        if (currentWidth !== undefined) {
          changed = true;
          break;
        }
        continue;
      }

      if (currentWidth !== width) {
        changed = true;
        break;
      }
    }
    if (!changed) return false;

    this.updateDocument((document) => {
      const sheet = document.sheets[sheetId];
      if (!sheet) return;
      for (const [col, width] of entries) {
        if (width === null) {
          delete sheet.columnWidths[col];
        } else {
          sheet.columnWidths[col] = width;
        }
      }
    }, { recalc: false });

    return true;
  },

  setRowHeight(this: WorkbookKernelContext, sheetId: string, row: number, height: number): void {
    this.updateDocument((document) => {
      const sheet = document.sheets[sheetId];
      if (!sheet) return;
      sheet.rowHeights[row] = Math.max(MIN_ROW_HEIGHT, height);
    }, { recalc: false });
  },

  setFreezePanes(this: WorkbookKernelContext, sheetId: string, frozenRows: number, frozenColumns: number): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return false;

    const nextFrozenRows = this.normalizeFreezePaneCount(frozenRows, this.state.config.rows);
    const nextFrozenColumns = this.normalizeFreezePaneCount(frozenColumns, this.state.config.cols);
    if (
      (sheet.frozenRows ?? 0) === nextFrozenRows &&
      (sheet.frozenColumns ?? 0) === nextFrozenColumns
    ) {
      return false;
    }

    this.updateDocument((document) => {
      const target = document.sheets[sheetId];
      if (!target) return;
      target.frozenRows = nextFrozenRows;
      target.frozenColumns = nextFrozenColumns;
    }, { recalc: false });

    return true;
  },

  getOutlineGroups(this: WorkbookKernelContext, sheetId: string, axis: WorksheetOutlineAxis): WorksheetOutlineGroup[] {
    return cloneWorksheetOutlineGroups(
      getWorksheetOutlineGroups(this.state.sheets[sheetId], axis),
    );
  },

  canGroupRows(this: WorkbookKernelContext, sheetId: string, startRow: number, count: number = 1): boolean {
    return this.canGroupOutline(sheetId, "row", startRow, count);
  },

  canGroupColumns(this: WorkbookKernelContext, sheetId: string, startCol: number, count: number = 1): boolean {
    return this.canGroupOutline(sheetId, "column", startCol, count);
  },

  groupRows(this: WorkbookKernelContext, sheetId: string, startRow: number, count: number = 1): boolean {
    return this.groupOutline(sheetId, "row", startRow, count);
  },

  groupColumns(this: WorkbookKernelContext, sheetId: string, startCol: number, count: number = 1): boolean {
    return this.groupOutline(sheetId, "column", startCol, count);
  },

  canUngroupRows(this: WorkbookKernelContext, sheetId: string, startRow: number, count: number = 1): boolean {
    return this.canUngroupOutline(sheetId, "row", startRow, count);
  },

  canUngroupColumns(this: WorkbookKernelContext, sheetId: string, startCol: number, count: number = 1): boolean {
    return this.canUngroupOutline(sheetId, "column", startCol, count);
  },

  ungroupRows(this: WorkbookKernelContext, sheetId: string, startRow: number, count: number = 1): boolean {
    return this.ungroupOutline(sheetId, "row", startRow, count);
  },

  ungroupColumns(this: WorkbookKernelContext, sheetId: string, startCol: number, count: number = 1): boolean {
    return this.ungroupOutline(sheetId, "column", startCol, count);
  },

  setOutlineGroupCollapsed(this: WorkbookKernelContext, sheetId: string, axis: WorksheetOutlineAxis, groupId: string, collapsed: boolean): boolean {
    const sheet = this.state.sheets[sheetId];
    const groups = getWorksheetOutlineGroups(sheet, axis);
    const target = groups.find((group) => group.id === groupId);
    if (!sheet || !target || target.collapsed === collapsed) return false;

    const nextGroups = groups.map((group) => (
      group.id === groupId ? { ...group, collapsed } : { ...group }
    ));
    if (collapsed) {
      const candidate = axis === "row"
        ? { ...sheet, rowGroups: nextGroups }
        : { ...sheet, columnGroups: nextGroups };
      const hidden = axis === "row"
        ? getWorksheetEffectiveHiddenRows(candidate)
        : getWorksheetEffectiveHiddenColumns(candidate);
      const limit = this.getOutlineAxisLimit(sheet, axis);
      let visible = 0;
      for (let index = 0; index < limit; index += 1) {
        if (!hidden[index]) visible += 1;
      }
      if (visible === 0) return false;
    }

    this.updateDocument((document) => {
      const targetSheet = document.sheets[sheetId];
      if (!targetSheet) return;
      if (axis === "row") targetSheet.rowGroups = nextGroups;
      else targetSheet.columnGroups = nextGroups;
    }, { recalc: axis === "row" });
    return true;
  },

  setOutlineLevel(this: WorkbookKernelContext, sheetId: string, axis: WorksheetOutlineAxis, level: number): boolean {
    const sheet = this.state.sheets[sheetId];
    const groups = getWorksheetOutlineGroups(sheet, axis);
    if (!sheet || groups.length === 0 || !Number.isInteger(level)) return false;
    const depth = groups.reduce((maximum, group) => Math.max(
      maximum,
      getWorksheetOutlineGroupLevel(group, groups),
    ), 0);
    if (level < 1 || level > depth + 1) return false;

    const nextGroups = groups.map((group) => ({
      ...group,
      collapsed: getWorksheetOutlineGroupLevel(group, groups) >= level,
    }));
    if (nextGroups.every((group, index) => (
      group.collapsed === groups[index]?.collapsed
    ))) {
      return false;
    }

    const candidate = axis === "row"
      ? { ...sheet, rowGroups: nextGroups }
      : { ...sheet, columnGroups: nextGroups };
    const hidden = axis === "row"
      ? getWorksheetEffectiveHiddenRows(candidate)
      : getWorksheetEffectiveHiddenColumns(candidate);
    const limit = this.getOutlineAxisLimit(sheet, axis);
    let visible = 0;
    for (let index = 0; index < limit; index += 1) {
      if (!hidden[index]) visible += 1;
    }
    if (visible === 0) return false;

    this.updateDocument((document) => {
      const targetSheet = document.sheets[sheetId];
      if (!targetSheet) return;
      if (axis === "row") targetSheet.rowGroups = nextGroups;
      else targetSheet.columnGroups = nextGroups;
    }, { recalc: axis === "row" });
    return true;
  },

  hideRows(this: WorkbookKernelContext, sheetId: string, startRow: number, count: number = 1): boolean {
    return this.setAxisHidden(sheetId, "row", startRow, count, true);
  },

  showRows(this: WorkbookKernelContext, sheetId: string, startRow: number, count: number = 1): boolean {
    return this.setAxisHidden(sheetId, "row", startRow, count, false);
  },

  hideColumns(this: WorkbookKernelContext, sheetId: string, startCol: number, count: number = 1): boolean {
    return this.setAxisHidden(sheetId, "column", startCol, count, true);
  },

  showColumns(this: WorkbookKernelContext, sheetId: string, startCol: number, count: number = 1): boolean {
    return this.setAxisHidden(sheetId, "column", startCol, count, false);
  },

  isRowHidden(this: WorkbookKernelContext, sheetId: string, row: number): boolean {
    const sheet = this.state.sheets[sheetId];
    return !!getWorksheetEffectiveHiddenRows(sheet)[row];
  },

  isRowManuallyHidden(this: WorkbookKernelContext, sheetId: string, row: number): boolean {
    return !!this.state.sheets[sheetId]?.hiddenRows?.[row];
  },

  isRowFiltered(this: WorkbookKernelContext, sheetId: string, row: number): boolean {
    return !!this.state.sheets[sheetId]?.filteredRows?.[row];
  },

  getEffectiveHiddenRows(this: WorkbookKernelContext, sheetId: string): Record<number, boolean> {
    return getWorksheetEffectiveHiddenRows(this.state.sheets[sheetId]);
  },

  getEffectiveHiddenColumns(this: WorkbookKernelContext, sheetId: string): Record<number, boolean> {
    return getWorksheetEffectiveHiddenColumns(this.state.sheets[sheetId]);
  },

  setFilteredRows(this: WorkbookKernelContext, sheetId: string, rows: Iterable<number> | Record<number, boolean>): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return false;

    const nextFilteredRows = this.normalizeFilteredRows(rows);
    if (this.axisMapsEqual(sheet.filteredRows, nextFilteredRows)) {
      return false;
    }

    this.updateDocument((document) => {
      const targetSheet = document.sheets[sheetId];
      if (!targetSheet) return;
      targetSheet.filteredRows = nextFilteredRows;
    }, { reapplyFilters: false });

    return true;
  },

  clearFilteredRows(this: WorkbookKernelContext, sheetId: string): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet || Object.keys(sheet.filteredRows ?? {}).length === 0) {
      return false;
    }

    this.updateDocument((document) => {
      const targetSheet = document.sheets[sheetId];
      if (!targetSheet) return;
      targetSheet.filteredRows = {};
    }, { reapplyFilters: false });

    return true;
  },

  applyRangeFilter(this: WorkbookKernelContext, sheetId: string, bounds: RectBounds, criteria: Record<number, WorksheetFilterCriterion>): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return false;

    const normalized = normalizeBounds(bounds);
    const { rows, cols } = this.state.config;
    if (
      normalized.topLeft.row < 0
      || normalized.topLeft.col < 0
      || normalized.bottomRight.row >= rows
      || normalized.bottomRight.col >= cols
    ) {
      return false;
    }

    const nextFilter = {
      range: boundsToRegion(normalized),
      criteria: this.normalizeFilterCriteria(criteria, normalized),
      sort: this.getPreservedFilterSort(sheet.filters, normalized),
    };
    if (this.filtersEqual(sheet.filters, nextFilter)) {
      return false;
    }

    this.updateDocument((document) => {
      const targetSheet = document.sheets[sheetId];
      if (!targetSheet) return;
      const clonedFilter = cloneWorksheetFilter(nextFilter);
      if (!clonedFilter) return;
      targetSheet.filters = clonedFilter;
      targetSheet.filteredRows = this.evaluateFilterRegionsForSheet(targetSheet, document.tables);
    }, { reapplyFilters: false });

    return true;
  },

  applyFilterTarget(this: WorkbookKernelContext, target: WorksheetFilterTarget, bounds: RectBounds, criteria: Record<number, WorksheetFilterCriterion>): boolean {
    if (target.kind === "range") {
      return this.applyRangeFilter(target.sheetId, bounds, criteria);
    }

    const table = this.resolveTableTarget(target);
    if (!table) return false;
    if (!this.isTableAutoFilterAvailable(table)) return false;

    const tableBounds = getSpreadsheetTableFilterBounds(table);
    if (!areBoundsEqual(tableBounds, normalizeBounds(bounds))) {
      return false;
    }

    return this.applyTableFilter(target, criteria);
  },

  clearRangeFilters(this: WorkbookKernelContext, sheetId: string): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return false;
    if (!sheet.filters) {
      if (Object.keys(sheet.filteredRows ?? {}).length === 0) {
        return false;
      }
      if (this.hasActiveTableFilters(sheetId)) {
        return false;
      }
    }

    if (!sheet.filters && Object.keys(sheet.filteredRows ?? {}).length === 0) {
      return false;
    }

    this.updateDocument((document) => {
      const targetSheet = document.sheets[sheetId];
      if (!targetSheet) return;
      delete targetSheet.filters;
      targetSheet.filteredRows = this.evaluateFilterRegionsForSheet(targetSheet, document.tables);
    }, { reapplyFilters: false });

    return true;
  },

  clearFilterTarget(this: WorkbookKernelContext, target: WorksheetFilterTarget): boolean {
    if (target.kind === "range") {
      return this.clearRangeFilters(target.sheetId);
    }

    return this.clearTableFilter(target);
  },

  setFilterColumnCriterion(this: WorkbookKernelContext, sheetId: string, col: number, criterion: WorksheetFilterCriterion): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet?.filters) return false;

    const bounds = normalizeBounds(sheet.filters.range);
    if (col < bounds.topLeft.col || col > bounds.bottomRight.col) {
      return false;
    }

    return this.applyRangeFilter(sheetId, bounds, {
      ...sheet.filters.criteria,
      [col]: criterion,
    });
  },

  setFilterTargetColumnCriterion(this: WorkbookKernelContext, target: WorksheetFilterTarget, col: number, criterion: WorksheetFilterCriterion): boolean {
    if (target.kind === "range") {
      return this.setFilterColumnCriterion(target.sheetId, col, criterion);
    }

    const table = this.resolveTableTarget(target);
    if (!table) return false;
    if (!this.isTableAutoFilterAvailable(table)) return false;

    const bounds = getSpreadsheetTableFilterBounds(table);
    if (col < bounds.topLeft.col || col > bounds.bottomRight.col) {
      return false;
    }

    return this.applyTableFilter(target, {
      ...(table.filter?.criteria ?? {}),
      [col]: criterion,
    });
  },

  clearFilterColumnCriterion(this: WorkbookKernelContext, sheetId: string, col: number): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet?.filters?.criteria[col]) return false;

    const bounds = normalizeBounds(sheet.filters.range);
    const nextCriteria = { ...sheet.filters.criteria };
    delete nextCriteria[col];

    return this.applyRangeFilter(sheetId, bounds, nextCriteria);
  },

  clearFilterTargetColumnCriterion(this: WorkbookKernelContext, target: WorksheetFilterTarget, col: number): boolean {
    if (target.kind === "range") {
      return this.clearFilterColumnCriterion(target.sheetId, col);
    }

    const table = this.resolveTableTarget(target);
    if (!table?.filter?.criteria[col]) return false;

    const nextCriteria = { ...table.filter.criteria };
    delete nextCriteria[col];
    return this.applyTableFilter(target, nextCriteria);
  },

  sortFilterByColumn(this: WorkbookKernelContext, sheetId: string, sortCol: number, order: "asc" | "desc" = "asc"): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet?.filters) return false;

    const bounds = normalizeBounds(sheet.filters.range);
    if (sortCol < bounds.topLeft.col || sortCol > bounds.bottomRight.col) {
      return false;
    }

    return this.sortRangeByColumn(sheetId, bounds, sortCol, order);
  },

  sortFilterTargetByColumn(this: WorkbookKernelContext, target: WorksheetFilterTarget, sortCol: number, order: "asc" | "desc" = "asc"): boolean {
    if (target.kind === "range") {
      return this.sortFilterByColumn(target.sheetId, sortCol, order);
    }

    return this.sortTableByColumn(target, sortCol, order);
  },

  sortFilterByColor(this: WorkbookKernelContext, sheetId: string, sortCol: number, target: WorksheetColorTarget, color?: string): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet?.filters) return false;

    const bounds = normalizeBounds(sheet.filters.range);
    if (sortCol < bounds.topLeft.col || sortCol > bounds.bottomRight.col) {
      return false;
    }

    return this.sortRangeByColor(sheetId, bounds, sortCol, target, color);
  },

  sortFilterTargetByColor(this: WorkbookKernelContext, filterTarget: WorksheetFilterTarget, sortCol: number, target: WorksheetColorTarget, color?: string): boolean {
    if (filterTarget.kind === "range") {
      return this.sortFilterByColor(filterTarget.sheetId, sortCol, target, color);
    }

    return this.sortTableByColor(filterTarget, sortCol, target, color);
  },

  sortRangeByColumn(this: WorkbookKernelContext, sheetId: string, bounds: RectBounds, sortCol: number, order: "asc" | "desc" = "asc"): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return false;

    const normalized = normalizeBounds(bounds);
    if (!this.canSortRange(sheetId, sheet, normalized, sortCol)) {
      return false;
    }

    const nextSort = this.normalizeFilterSort(
      { kind: "value", col: sortCol, order },
      normalized,
    );
    const sortStateChanged = this.filterMatchesBounds(sheet.filters, normalized) && !this.filterSortsEqual(
      this.getFilterSortForBounds(sheet.filters, normalized),
      nextSort,
    );

    const rowIndexes = this.getSortableRowIndexes(normalized);
    const collator = new Intl.Collator(this.locale, {
      numeric: true,
      sensitivity: "base",
    });
    const sortedRows = [...rowIndexes].sort((left, right) => {
      const comparison = this.compareCellsForSort(
        sheet.cells[cellKey(left, sortCol)]?.value ?? null,
        sheet.cells[cellKey(right, sortCol)]?.value ?? null,
        order,
        collator,
      );
      return comparison !== 0 ? comparison : left - right;
    });

    if (rowIndexes.every((row, index) => row === sortedRows[index])) {
      if (!sortStateChanged) {
        return false;
      }
      this.updateFilterSort(sheetId, normalized, nextSort);
      return true;
    }

    this.reorderRangeRows(sheetId, normalized, rowIndexes, sortedRows);
    this.updateFilterSort(sheetId, normalized, nextSort);

    return true;
  },

  sortRangeByColor(this: WorkbookKernelContext, sheetId: string, bounds: RectBounds, sortCol: number, target: WorksheetColorTarget, color?: string): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return false;

    const normalized = normalizeBounds(bounds);
    if (!this.canSortRange(sheetId, sheet, normalized, sortCol)) {
      return false;
    }

    const nextSort = this.normalizeFilterSort(
      { kind: "color", col: sortCol, target, ...(color ? { color } : {}) },
      normalized,
    );
    const normalizedColor = nextSort?.kind === "color" ? normalizeWorksheetColor(nextSort.color) : normalizeWorksheetColor(color);
    const sortStateChanged = this.filterMatchesBounds(sheet.filters, normalized) && !this.filterSortsEqual(
      this.getFilterSortForBounds(sheet.filters, normalized),
      nextSort,
    );
    const rowIndexes = this.getSortableRowIndexes(normalized);
    const sortedRows = [...rowIndexes].sort((left, right) => {
      const leftMatches = getCellColorValue(sheet.cells[cellKey(left, sortCol)], target) === normalizedColor;
      const rightMatches = getCellColorValue(sheet.cells[cellKey(right, sortCol)], target) === normalizedColor;
      if (leftMatches === rightMatches) {
        return left - right;
      }
      return leftMatches ? -1 : 1;
    });

    if (rowIndexes.every((row, index) => row === sortedRows[index])) {
      if (!sortStateChanged) {
        return false;
      }
      this.updateFilterSort(sheetId, normalized, nextSort);
      return true;
    }

    this.reorderRangeRows(sheetId, normalized, rowIndexes, sortedRows);
    this.updateFilterSort(sheetId, normalized, nextSort);

    return true;
  },

  reapplyRangeFilters(this: WorkbookKernelContext, sheetId: string): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet?.filters) return false;

    const nextFilteredRows = this.evaluateFilterRegionsForSheet(sheet);
    if (this.axisMapsEqual(sheet.filteredRows, nextFilteredRows)) {
      return false;
    }

    this.updateDocument((document) => {
      const targetSheet = document.sheets[sheetId];
      if (!targetSheet) return;
      targetSheet.filteredRows = nextFilteredRows;
    }, { reapplyFilters: false });

    return true;
  },

  reapplyFilterTarget(this: WorkbookKernelContext, target: WorksheetFilterTarget): boolean {
    if (target.kind === "range") {
      return this.reapplyRangeFilters(target.sheetId);
    }

    const table = this.resolveTableTarget(target);
    if (!table?.filter) return false;

    const sheet = this.state.sheets[table.sheetId];
    if (!sheet) return false;

    const nextFilteredRows = this.evaluateFilterRegionsForSheet(sheet);
    if (this.axisMapsEqual(sheet.filteredRows, nextFilteredRows)) {
      return false;
    }

    this.updateDocument((document) => {
      const targetSheet = document.sheets[table.sheetId];
      if (!targetSheet) return;
      targetSheet.filteredRows = nextFilteredRows;
    }, { reapplyFilters: false });

    return true;
  },

  canInsertRows(this: WorkbookKernelContext, sheetId: string, startRow: number, count: number = 1): boolean {
    const normalizedCount = this.normalizeStructuralCount(count);
    if (normalizedCount === null) return false;
    const edit = this.createRowStructuralEdit(sheetId, startRow, normalizedCount, "insert");
    return edit !== null && this.canApplyRowStructuralEdit(edit);
  },

  insertRows(this: WorkbookKernelContext, sheetId: string, startRow: number, count: number = 1): boolean {
    const normalizedCount = this.normalizeStructuralCount(count);
    if (normalizedCount === null) return false;
    return this.applyRowStructuralEdit(sheetId, startRow, normalizedCount, "insert");
  },

  canDeleteRows(this: WorkbookKernelContext, sheetId: string, startRow: number, count: number = 1): boolean {
    const normalizedCount = this.normalizeStructuralCount(count);
    if (normalizedCount === null) return false;
    const edit = this.createRowStructuralEdit(sheetId, startRow, normalizedCount, "delete");
    return edit !== null && this.canApplyRowStructuralEdit(edit);
  },

  deleteRows(this: WorkbookKernelContext, sheetId: string, startRow: number, count: number = 1): boolean {
    const normalizedCount = this.normalizeStructuralCount(count);
    if (normalizedCount === null) return false;
    return this.applyRowStructuralEdit(sheetId, startRow, normalizedCount, "delete");
  },

  canInsertColumns(this: WorkbookKernelContext, sheetId: string, startCol: number, count: number = 1): boolean {
    const normalizedCount = this.normalizeStructuralCount(count);
    if (normalizedCount === null) return false;
    const edit = this.createColumnStructuralEdit(sheetId, startCol, normalizedCount, "insert");
    return edit !== null && this.canApplyColumnStructuralEdit(edit);
  },

  insertColumns(this: WorkbookKernelContext, sheetId: string, startCol: number, count: number = 1): boolean {
    const normalizedCount = this.normalizeStructuralCount(count);
    if (normalizedCount === null) return false;
    return this.applyColumnStructuralEdit(sheetId, startCol, normalizedCount, "insert");
  },

  canDeleteColumns(this: WorkbookKernelContext, sheetId: string, startCol: number, count: number = 1): boolean {
    const normalizedCount = this.normalizeStructuralCount(count);
    if (normalizedCount === null) return false;
    const edit = this.createColumnStructuralEdit(sheetId, startCol, normalizedCount, "delete");
    return edit !== null && this.canApplyColumnStructuralEdit(edit);
  },

  deleteColumns(this: WorkbookKernelContext, sheetId: string, startCol: number, count: number = 1): boolean {
    const normalizedCount = this.normalizeStructuralCount(count);
    if (normalizedCount === null) return false;
    return this.applyColumnStructuralEdit(sheetId, startCol, normalizedCount, "delete");
  },

  canInsertCells(this: WorkbookKernelContext, sheetId: string, range: SelectionRange, shift: WorkbookCellInsertShift): boolean {
    const edit = this.createCellShiftStructuralEdit(sheetId, range, "insert", shift);
    return edit !== null && this.canApplyCellShiftStructuralEdit(edit);
  },

  insertCells(this: WorkbookKernelContext, sheetId: string, range: SelectionRange, shift: WorkbookCellInsertShift): boolean {
    const edit = this.createCellShiftStructuralEdit(sheetId, range, "insert", shift);
    return edit !== null && this.applyCellShiftStructuralEdit(edit);
  },

  canDeleteCells(this: WorkbookKernelContext, sheetId: string, range: SelectionRange, shift: WorkbookCellDeleteShift): boolean {
    try {
      const edit = this.createCellShiftStructuralEdit(sheetId, range, "delete", shift);
      if (!edit) return false;
      if (
        this.deleteCellsAvailabilityCacheDocument !== this.state
        || this.deleteCellsAvailabilityCacheRevision !== this.runtimeRevision
      ) {
        this.deleteCellsAvailabilityCache.clear();
        this.deleteCellsAvailabilityCacheDocument = this.state;
        this.deleteCellsAvailabilityCacheRevision = this.runtimeRevision;
      }
      const cacheKey = JSON.stringify(edit);
      const cached = this.deleteCellsAvailabilityCache.get(cacheKey);
      if (cached !== undefined) return cached;
      const plan = this.createProjectedStructuredReferenceMutationPlan(edit);
      const result = plan !== null && this.canApplyCellShiftStructuralEdit(edit, plan);
      if (this.deleteCellsAvailabilityCache.size >= 32) {
        const oldest = this.deleteCellsAvailabilityCache.keys().next().value;
        if (oldest !== undefined) this.deleteCellsAvailabilityCache.delete(oldest);
      }
      this.deleteCellsAvailabilityCache.set(cacheKey, result);
      return result;
    } catch {
      return false;
    }
  },

  deleteCells(this: WorkbookKernelContext, sheetId: string, range: SelectionRange, shift: WorkbookCellDeleteShift): boolean {
    const edit = this.createCellShiftStructuralEdit(sheetId, range, "delete", shift);
    if (!edit) return false;
    const plan = this.createProjectedStructuredReferenceMutationPlan(edit);
    return plan !== null && this.applyCellShiftStructuralEdit(edit, {
      structuredReferencePlan: plan,
    });
  },

  normalizeStructuralCount(this: WorkbookKernelContext, count: number): number | null {
    if (!Number.isFinite(count)) return null;
    return Math.max(1, Math.floor(count));
  },

  createCellShiftStructuralEdit(this: WorkbookKernelContext, sheetId: string, range: SelectionRange, kind: RowStructuralEditKind, shift: WorkbookCellInsertShift | WorkbookCellDeleteShift): StructuralEdit | null {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return null;
    const bounds = normalizeBounds(range);
    const { rows, cols } = this.getSheetGridSize(sheetId);
    if (
      !Number.isInteger(bounds.topLeft.row)
      || !Number.isInteger(bounds.topLeft.col)
      || !Number.isInteger(bounds.bottomRight.row)
      || !Number.isInteger(bounds.bottomRight.col)
      || bounds.topLeft.row < 0
      || bounds.topLeft.col < 0
      || bounds.bottomRight.row >= rows
      || bounds.bottomRight.col >= cols
    ) {
      return null;
    }

    const axis = shift === "down" || shift === "up" ? "row" : "column";
    return axis === "row"
      ? {
          axis,
          kind,
          start: bounds.topLeft.row,
          count: bounds.bottomRight.row - bounds.topLeft.row + 1,
          limit: rows,
          targetSheetId: sheetId,
          targetSheetName: sheet.name,
          orthogonalStart: bounds.topLeft.col,
          orthogonalEnd: bounds.bottomRight.col,
        }
      : {
          axis,
          kind,
          start: bounds.topLeft.col,
          count: bounds.bottomRight.col - bounds.topLeft.col + 1,
          limit: cols,
          targetSheetId: sheetId,
          targetSheetName: sheet.name,
          orthogonalStart: bounds.topLeft.row,
          orthogonalEnd: bounds.bottomRight.row,
        };
  },

  createProjectedStructuredReferenceMutationPlan(
    this: WorkbookKernelContext,
    edit: StructuralEdit,
  ): CellShiftDeleteMutationPlan | null {
    if (edit.kind !== "delete") return null;
    const sourceDocumentIdentity = this.state;
    const sourceRuntimeIdentity = this.runtimeIdentity;
    const sourceRuntimeRevision = this.runtimeRevision;
    const snapshot = cloneDocument(sourceDocumentIdentity);
    const before: SpreadsheetDocumentState = {
      ...snapshot,
      pivotSources: snapshot.pivotSources ?? {},
      pivotTables: snapshot.pivotTables ?? {},
      sheetObjects: snapshot.sheetObjects ?? {},
    };
    const cachedOwnerIndex = this.structuredReferenceOwnerIndexCache;
    const ownerIndexCacheHit = cachedOwnerIndex?.document === sourceDocumentIdentity
      && cachedOwnerIndex.revision === sourceRuntimeRevision
      && cachedOwnerIndex.functionRegistry === this.formulaFunctionRegistry;
    const ownerIndex = ownerIndexCacheHit
      ? cachedOwnerIndex.value
      : buildStructuredReferenceOwnerIndex(sourceDocumentIdentity, {
          functionRegistry: this.formulaFunctionRegistry,
        });
    if (!ownerIndexCacheHit) {
      this.structuredReferenceOwnerIndexCache = {
        document: sourceDocumentIdentity,
        functionRegistry: this.formulaFunctionRegistry,
        revision: sourceRuntimeRevision,
        value: ownerIndex,
      };
    }
    const projectedTables = edit.axis === "row"
      ? this.transformTablesForRowStructuralEdit(before.tables, edit)
      : this.transformTablesForColumnStructuralEdit(
          before.tables,
          before.sheets,
          edit,
        );
    for (const table of Object.values(projectedTables)) {
      const hostSheetName = before.sheets[table.sheetId]?.name;
      if (!hostSheetName) continue;
      table.columns = table.columns.map((column) => ({
        ...column,
        ...(column.calculatedFormula
          ? {
              calculatedFormula: rewriteFormulaReferencesForStructuralEdit(
                column.calculatedFormula,
                edit,
                hostSheetName,
                { locale: this.locale, decimalSeparator: this.decimalSeparator },
              ),
            }
          : {}),
        ...(column.total
          ? {
              total: {
                ...column.total,
                ...(column.total.customFormula
                  ? {
                      customFormula: rewriteFormulaReferencesForStructuralEdit(
                        column.total.customFormula,
                        edit,
                        hostSheetName,
                        { locale: this.locale, decimalSeparator: this.decimalSeparator },
                      ),
                    }
                  : {}),
              },
            }
          : {}),
      }));
    }
    const invalidations = getDeletedStructuredReferenceInvalidations(
      this,
      before,
      edit,
      projectedTables,
    );
    const grid = {
      rows: normalizeGridDimension(
        before.sheets[edit.targetSheetId]?.gridRows,
        before.config.rows,
      ),
      cols: normalizeGridDimension(
        before.sheets[edit.targetSheetId]?.gridCols,
        before.config.cols,
      ),
    };
    const structuralProjection = applyStructuralEditToWorkbook(
      before.sheets,
      before.namedRanges,
      edit,
      {
        rows: grid.rows,
        cols: grid.cols,
        locale: this.locale,
        numeric: this.numericBackend,
        dateOrderPreference: this.dateOrderPreference,
        decimalSeparator: this.decimalSeparator,
        thousandsSeparator: this.thousandsSeparator,
        functionLanguage: this.functionLanguage,
        functionRegistry: this.formulaFunctionRegistry,
        sheetObjects: before.sheetObjects,
        tables: before.tables,
        nextTables: projectedTables,
      },
    );
    // Delete planning addresses CF owners by canonical normalized ordinal.
    // Keep that canonicalization transaction-local: general insert/whole-axis
    // structural edits must preserve unrelated sheets' durable storage order.
    for (const projectedSheet of Object.values(structuralProjection.sheets)) {
      projectedSheet.conditionalFormats = normalizeConditionalFormatRules(
        projectedSheet.conditionalFormats,
        { functionRegistry: this.formulaFunctionRegistry },
      );
    }
    const structuredReferencePlan = createProjectedStructuredReferenceMutationPlan({
      document: before,
      sourceRuntimeIdentity,
      sourceRuntimeRevision,
      sourceDocumentIdentity,
      edit,
      projectedTables,
      projectedSheets: structuralProjection.sheets,
      invalidations,
      ownerIndex: ownerIndex!,
      ownerIndexCacheHit,
      locale: this.locale,
      decimalSeparator: this.decimalSeparator,
      functionRegistry: this.formulaFunctionRegistry,
    });
    const projectedPivotSources = this.transformPivotSourcesForStructuralEdit(
      before.pivotSources,
      before.tables,
      projectedTables,
      edit,
    );
    const projectedPivotTables = this.transformPivotTablesForStructuralEdit(
      before.pivotTables,
      edit,
    );
    return bindProjectedMutationPlanSourceDocument({
      ...structuredReferencePlan,
      structuralProjection,
      projectedPivotSources,
      projectedPivotTables,
      projectedPivotResultStates: this.transformPivotResultStatesForStructuralEdit(
        projectedPivotTables,
        edit,
      ),
      pivotPreflightAllowed: this.canApplyPivotStructuralEdit(edit),
    }, sourceDocumentIdentity);
  },

  getStructuralLaneRelation(this: WorkbookKernelContext, bounds: RectBounds, edit: StructuralEdit): "outside" | "contained" | "partial" {
    if (edit.orthogonalStart === undefined || edit.orthogonalEnd === undefined) {
      return "contained";
    }
    const start = edit.axis === "row" ? bounds.topLeft.col : bounds.topLeft.row;
    const end = edit.axis === "row" ? bounds.bottomRight.col : bounds.bottomRight.row;
    if (end < edit.orthogonalStart || start > edit.orthogonalEnd) return "outside";
    return start >= edit.orthogonalStart && end <= edit.orthogonalEnd
      ? "contained"
      : "partial";
  },

  isBoundsAffectedByStructuralEdit(this: WorkbookKernelContext, bounds: RectBounds, edit: StructuralEdit): boolean {
    if (this.getStructuralLaneRelation(bounds, edit) === "outside") return false;
    const end = edit.axis === "row" ? bounds.bottomRight.row : bounds.bottomRight.col;
    return end >= edit.start;
  },

  canApplyCellShiftStructuralEdit(
    this: WorkbookKernelContext,
    edit: StructuralEdit,
    structuredReferencePlan?: CellShiftDeleteMutationPlan,
  ): boolean {
    if (
      structuredReferencePlan
      && !areStructuralEditsExactlyEqual(edit, structuredReferencePlan.edit)
    ) return false;
    const deletePlan = edit.kind === "delete"
      ? structuredReferencePlan ?? this.createProjectedStructuredReferenceMutationPlan(edit)
      : undefined;
    if (edit.kind === "delete" && !deletePlan) return false;
    if (
      deletePlan
      && (
        deletePlan.sourceRuntimeIdentity !== this.runtimeIdentity
        || deletePlan.sourceRuntimeRevision !== this.runtimeRevision
        || getProjectedMutationPlanSourceDocument(deletePlan) !== this.state
      )
    ) return false;
    const before = deletePlan?.beforeDocument ?? this.state;
    const sheet = before.sheets[edit.targetSheetId];
    if (!sheet) return false;

    const overflowBounds = getCellShiftInsertOverflowBounds(edit);
    if (
      overflowBounds
      && hasCellShiftInsertOverflowOwner(this, edit, overflowBounds)
    ) {
      return false;
    }
    if (deletePlan && hasCellShiftDeletePartialOwner(this, edit, deletePlan)) return false;
    if (deletePlan?.hasConflict) return false;
    if (
      edit.kind === "delete"
      && !isProtectedCellShiftDeleteLaneEditable(sheet, edit)
    ) return false;

    const affectedSpill = Object.entries(sheet.cells).some(([key, cell]) => {
      if (cell.spill?.kind !== "anchor") return false;
      const [row, col] = key.split(",").map((part) => Number.parseInt(part, 10));
      const bounds = normalizeBounds({
        start: { row, col },
        end: {
          row: row + cell.spill.height - 1,
          col: col + cell.spill.width - 1,
        },
      });
      return this.isBoundsAffectedByStructuralEdit(bounds, edit);
    });
    if (affectedSpill) return false;

    const structuredBounds = [
      ...Object.values(sheet.merges).map((merge) => normalizeBounds(merge)),
      ...Object.values(before.tables)
        .filter((table) => table.sheetId === edit.targetSheetId)
        .map((table) => getSpreadsheetTableBounds(table)),
      ...Object.values(before.pivotSources)
        .filter((source): source is PivotRangeSource => (
          source.kind === "range" && source.sheetId === edit.targetSheetId
        ))
        .map((source) => normalizeBounds(source.range)),
      ...(sheet.filters ? [normalizeBounds(sheet.filters.range)] : []),
    ];
    if (structuredBounds.some((bounds) => (
      this.isBoundsAffectedByStructuralEdit(bounds, edit)
      && this.getStructuralLaneRelation(bounds, edit) === "partial"
    ))) {
      return false;
    }

    if (deletePlan ? !deletePlan.pivotPreflightAllowed : !this.canApplyPivotStructuralEdit(edit)) {
      return false;
    }
    const nextTables = deletePlan?.projectedTables ?? (
      edit.axis === "row"
        ? this.transformTablesForRowStructuralEdit(this.state.tables, edit)
        : this.transformTablesForColumnStructuralEdit(
            this.state.tables,
            this.state.sheets,
            edit,
          )
    );
    if (this.tablesOverlap(nextTables)) return false;
    const nextPivotSources = deletePlan?.projectedPivotSources
      ?? this.transformPivotSourcesForStructuralEdit(
        before.pivotSources,
        before.tables,
        nextTables,
        edit,
      );
    const pivotTables = deletePlan?.beforeDocument.pivotTables ?? this.state.pivotTables;
    return !Object.values(pivotTables).some((pivotTable) => {
      const source = nextPivotSources[pivotTable.sourceId];
      if (!source) return true;
      const availableFieldIds = new Set(
        source.kind === "range"
          ? source.fieldIds
          : nextTables[source.tableId]?.columns.map((column) => column.id) ?? [],
      );
      return [
        ...pivotTable.definition.rowFieldIds,
        ...pivotTable.definition.columnFieldIds,
        ...pivotTable.definition.filters.map((filter) => filter.fieldId),
        ...pivotTable.definition.measures.map((measure) => measure.sourceFieldId),
      ].some((fieldId) => !availableFieldIds.has(fieldId));
    });
  },

  normalizeFreezePaneCount(this: WorkbookKernelContext, count: number, limit: number): number {
    if (!Number.isFinite(count)) return 0;
    return Math.max(0, Math.min(Math.floor(count), Math.max(0, limit - 1)));
  },

  applyCellShiftStructuralEdit(
    this: WorkbookKernelContext,
    edit: StructuralEdit,
    options: {
      refreshAutomaticPivotSources?: boolean;
      structuredReferencePlan?: CellShiftDeleteMutationPlan;
    } = {},
  ): boolean {
    if (
      options.structuredReferencePlan
      && !areStructuralEditsExactlyEqual(edit, options.structuredReferencePlan.edit)
    ) return false;
    const structuredReferencePlan = edit.kind === "delete"
      ? options.structuredReferencePlan
        ?? this.createProjectedStructuredReferenceMutationPlan(edit)
        ?? undefined
      : undefined;
    if (
      (edit.kind === "delete" && !structuredReferencePlan)
      || !this.canApplyCellShiftStructuralEdit(edit, structuredReferencePlan)
    ) return false;
    const grid = this.getSheetGridSize(edit.targetSheetId);

    const nextTables = structuredReferencePlan?.projectedTables ?? (
      edit.axis === "row"
        ? this.transformTablesForRowStructuralEdit(this.state.tables, edit)
        : this.transformTablesForColumnStructuralEdit(
            this.state.tables,
            this.state.sheets,
            edit,
          )
    );
    const nextPivotSources = structuredReferencePlan?.projectedPivotSources
      ?? this.transformPivotSourcesForStructuralEdit(
        this.state.pivotSources,
        this.state.tables,
        nextTables,
        edit,
      );
    const nextPivotTables = structuredReferencePlan?.projectedPivotTables
      ?? this.transformPivotTablesForStructuralEdit(
        this.state.pivotTables,
        edit,
      );
    const nextPivotResultStates = structuredReferencePlan?.projectedPivotResultStates
      ?? this.transformPivotResultStatesForStructuralEdit(nextPivotTables, edit);
    this.updateDocument((document) => {
      const plannedProjection = structuredReferencePlan
        ? cloneCellShiftDeleteProjection(structuredReferencePlan)
        : null;
      const transformed = plannedProjection
        ? null
        : applyStructuralEditToWorkbook(
          document.sheets,
          document.namedRanges,
          edit,
          {
            rows: grid.rows,
            cols: grid.cols,
            locale: this.locale,
            numeric: this.numericBackend,
            dateOrderPreference: this.dateOrderPreference,
            decimalSeparator: this.decimalSeparator,
            thousandsSeparator: this.thousandsSeparator,
            functionLanguage: this.functionLanguage,
            functionRegistry: this.formulaFunctionRegistry,
            sheetObjects: document.sheetObjects,
            tables: document.tables,
            nextTables,
          },
        );
      document.sheets = plannedProjection?.sheets ?? transformed!.sheets;
      document.namedRanges = plannedProjection?.namedRanges ?? transformed!.namedRanges;
      document.sheetObjects = plannedProjection?.sheetObjects ?? transformed!.sheetObjects;
      document.tables = plannedProjection
        ? plannedProjection.tables
        : edit.axis === "row"
          ? this.transformTablesForRowStructuralEdit(document.tables, edit)
          : this.transformTablesForColumnStructuralEdit(
              document.tables,
              document.sheets,
              edit,
            );
      if (!structuredReferencePlan) {
        for (const table of Object.values(document.tables)) {
          const hostSheetName = document.sheets[table.sheetId]?.name;
          if (!hostSheetName) continue;
          table.columns = table.columns.map((column) => ({
            ...column,
            ...(column.calculatedFormula
              ? {
                  calculatedFormula: rewriteFormulaReferencesForStructuralEdit(
                    column.calculatedFormula,
                    edit,
                    hostSheetName,
                    { locale: this.locale, decimalSeparator: this.decimalSeparator },
                  ),
                }
              : {}),
            ...(column.total
              ? {
                  total: {
                    ...column.total,
                    ...(column.total.customFormula
                      ? {
                          customFormula: rewriteFormulaReferencesForStructuralEdit(
                            column.total.customFormula,
                            edit,
                            hostSheetName,
                            { locale: this.locale, decimalSeparator: this.decimalSeparator },
                          ),
                        }
                      : {}),
                  },
                }
              : {}),
          }));
        }
      }
      document.pivotSources = plannedProjection?.pivotSources ?? nextPivotSources;
      document.pivotTables = plannedProjection?.pivotTables ?? nextPivotTables;
      this.pivotOrchestrator.replaceRuntimeResultStates(nextPivotResultStates);
      if (structuredReferencePlan) {
        const changedCells = applyProjectedStructuredReferenceMutationPlan(
          document,
          structuredReferencePlan,
        );
        for (const { sheetId, coord } of changedCells) {
          const cell = document.sheets[sheetId]?.cells[cellKey(coord.row, coord.col)];
          if (!cell) continue;
          parseInput(
            cell,
            this.numericBackend,
            this.locale,
            this.dateOrderPreference,
            this.decimalSeparator,
            this.thousandsSeparator,
            this.functionLanguage,
            "canonical",
            this.formulaFunctionRegistry,
          );
        }
      }
      for (const table of Object.values(document.tables)) {
        if (table.sheetId !== edit.targetSheetId) continue;
        if (edit.axis === "column") {
          this.ensureTableHeaderCells(document, table);
        }
        this.refreshTableCalculatedColumnFormulasFromBody(document, table);
        this.applyTableCalculatedColumnCells(document, table);
        if (table.showTotals) {
          this.applyTableTotalRowCells(document, table);
        }
      }
      this.rebuildFormulaPlan(document);
    }, {
      formulaPlan: "preserve",
      invalidateAllPivotSources: true,
      refreshAutomaticPivotSources: options.refreshAutomaticPivotSources,
    });

    return true;
  },

  applyRowStructuralEdit(this: WorkbookKernelContext, sheetId: string, startRow: number, count: number, kind: RowStructuralEditKind, tableOverride?: RowStructuralTableOverride): boolean {
    const edit = this.createRowStructuralEdit(sheetId, startRow, count, kind);
    if (!edit || !this.canApplyRowStructuralEdit(edit, tableOverride)) return false;
    const grid = this.getSheetGridSize(sheetId);
    const nextTables = this.transformTablesForRowStructuralEdit(
      this.state.tables,
      edit,
      tableOverride,
    );
    const nextPivotSources = this.transformPivotSourcesForStructuralEdit(
      this.state.pivotSources,
      this.state.tables,
      nextTables,
      edit,
    );
    const nextPivotTables = this.transformPivotTablesForStructuralEdit(
      this.state.pivotTables,
      edit,
    );
    const nextPivotResultStates = this.transformPivotResultStatesForStructuralEdit(
      nextPivotTables,
      edit,
    );

    this.updateDocument((document) => {
      const transformed = applyStructuralEditToWorkbook(
        document.sheets,
        document.namedRanges,
        edit,
        {
          rows: grid.rows,
          cols: grid.cols,
          locale: this.locale,
          numeric: this.numericBackend,
          dateOrderPreference: this.dateOrderPreference,
          decimalSeparator: this.decimalSeparator,
          thousandsSeparator: this.thousandsSeparator,
          functionLanguage: this.functionLanguage,
          functionRegistry: this.formulaFunctionRegistry,
          sheetObjects: document.sheetObjects,
          tables: document.tables,
          nextTables,
        },
      );
      document.sheets = transformed.sheets;
      document.namedRanges = transformed.namedRanges;
      document.sheetObjects = transformed.sheetObjects;
      document.tables = this.transformTablesForRowStructuralEdit(
        document.tables,
        edit,
        tableOverride,
      );
      document.pivotSources = nextPivotSources;
      document.pivotTables = nextPivotTables;
      this.pivotOrchestrator.replaceRuntimeResultStates(nextPivotResultStates);
      for (const table of Object.values(document.tables)) {
        if (table.sheetId !== sheetId) continue;
        this.refreshTableCalculatedColumnFormulasFromBody(document, table);
        this.applyTableCalculatedColumnCells(document, table);
        if (table.showTotals) {
          this.applyTableTotalRowCells(document, table);
        }
      }
      this.rebuildFormulaPlan(document);
    }, { formulaPlan: "preserve", invalidateAllPivotSources: true });

    return true;
  },

  applyColumnStructuralEdit(this: WorkbookKernelContext, sheetId: string, startCol: number, count: number, kind: RowStructuralEditKind, tableOverride?: ColumnStructuralTableOverride): boolean {
    const edit = this.createColumnStructuralEdit(sheetId, startCol, count, kind);
    if (!edit || !this.canApplyColumnStructuralEdit(edit, tableOverride)) return false;
    const grid = this.getSheetGridSize(sheetId);
    const nextTables = this.transformTablesForColumnStructuralEdit(
      this.state.tables,
      this.state.sheets,
      edit,
      tableOverride,
    );
    const nextPivotSources = this.transformPivotSourcesForStructuralEdit(
      this.state.pivotSources,
      this.state.tables,
      nextTables,
      edit,
    );
    const nextPivotTables = this.transformPivotTablesForStructuralEdit(
      this.state.pivotTables,
      edit,
    );
    const nextPivotResultStates = this.transformPivotResultStatesForStructuralEdit(
      nextPivotTables,
      edit,
    );
    const deletedColumnInvalidations = this.getDeletedTableColumnInvalidationsForColumnStructuralEdit(
      this.state.tables,
      edit,
    );

    this.updateDocument((document) => {
      const transformed = applyStructuralEditToWorkbook(
        document.sheets,
        document.namedRanges,
        edit,
        {
          rows: grid.rows,
          cols: grid.cols,
          locale: this.locale,
          numeric: this.numericBackend,
          dateOrderPreference: this.dateOrderPreference,
          decimalSeparator: this.decimalSeparator,
          thousandsSeparator: this.thousandsSeparator,
          functionLanguage: this.functionLanguage,
          functionRegistry: this.formulaFunctionRegistry,
          sheetObjects: document.sheetObjects,
          tables: document.tables,
          nextTables,
        },
      );
      document.sheets = transformed.sheets;
      document.namedRanges = transformed.namedRanges;
      document.sheetObjects = transformed.sheetObjects;
      document.tables = this.transformTablesForColumnStructuralEdit(
        document.tables,
        document.sheets,
        edit,
        tableOverride,
      );
      document.pivotSources = nextPivotSources;
      document.pivotTables = nextPivotTables;
      this.pivotOrchestrator.replaceRuntimeResultStates(nextPivotResultStates);
      this.rewriteDeletedTableColumnReferences(document, deletedColumnInvalidations);
      for (const table of Object.values(document.tables)) {
        if (table.sheetId !== sheetId) continue;
        this.ensureTableHeaderCells(document, table);
        this.refreshTableCalculatedColumnFormulasFromBody(document, table);
        this.applyTableCalculatedColumnCells(document, table);
        if (table.showTotals) {
          this.applyTableTotalRowCells(document, table);
        }
      }
      this.rebuildFormulaPlan(document);
    }, { formulaPlan: "preserve", invalidateAllPivotSources: true });

    return true;
  },

  createRowStructuralEdit(this: WorkbookKernelContext, sheetId: string, startRow: number, count: number, kind: RowStructuralEditKind): StructuralEdit | null {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return null;
    const { rows } = this.getSheetGridSize(sheetId);
    if (startRow < 0 || startRow >= rows) return null;
    return {
      axis: "row",
      kind,
      start: startRow,
      count,
      limit: rows,
      targetSheetId: sheetId,
      targetSheetName: sheet.name,
    };
  },

  createColumnStructuralEdit(this: WorkbookKernelContext, sheetId: string, startCol: number, count: number, kind: RowStructuralEditKind): StructuralEdit | null {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return null;
    const { cols } = this.getSheetGridSize(sheetId);
    if (startCol < 0 || startCol >= cols) return null;
    return {
      axis: "column",
      kind,
      start: startCol,
      count,
      limit: cols,
      targetSheetId: sheetId,
      targetSheetName: sheet.name,
    };
  },

  canApplyRowStructuralEdit(this: WorkbookKernelContext, edit: StructuralEdit, tableOverride?: RowStructuralTableOverride): boolean {
    if (!this.canApplyPivotStructuralEdit(edit)) return false;
    const nextTables = this.transformTablesForRowStructuralEdit(
      this.state.tables,
      edit,
      tableOverride,
    );
    if (this.tablesOverlap(nextTables)) return false;
    const nextPivotSources = this.transformPivotSourcesForStructuralEdit(
      this.state.pivotSources,
      this.state.tables,
      nextTables,
      edit,
    );
    return !this.invalidatesPivotSourceBindings(nextPivotSources, nextTables);
  },

  canApplyColumnStructuralEdit(this: WorkbookKernelContext, edit: StructuralEdit, tableOverride?: ColumnStructuralTableOverride): boolean {
    if (!this.canApplyPivotStructuralEdit(edit)) return false;
    const nextTables = this.transformTablesForColumnStructuralEdit(
      this.state.tables,
      this.state.sheets,
      edit,
      tableOverride,
    );
    if (this.tablesOverlap(nextTables)) return false;
    const nextPivotSources = this.transformPivotSourcesForStructuralEdit(
      this.state.pivotSources,
      this.state.tables,
      nextTables,
      edit,
    );
    return !this.invalidatesPivotSourceBindings(nextPivotSources, nextTables);
  },

  canApplyPivotStructuralEdit(this: WorkbookKernelContext, edit: StructuralEdit): boolean {
    for (const pivotTable of Object.values(this.state.pivotTables)) {
      if (pivotTable.sheetId !== edit.targetSheetId) continue;

      const resultState = this.pivotOrchestrator
        .getRuntimeResultStateSnapshot(pivotTable.id);
      const region = resultState?.region;
      const bounds = normalizeBounds(region?.range ?? {
        start: pivotTable.anchor,
        end: pivotTable.anchor,
      });
      const relation = this.getStructuralLaneRelation(bounds, edit);
      if (relation === "outside" || !this.isBoundsAffectedByStructuralEdit(bounds, edit)) {
        continue;
      }
      if (relation === "partial") return false;
      const start = edit.axis === "row"
        ? (region?.range.start.row ?? pivotTable.anchor.row)
        : (region?.range.start.col ?? pivotTable.anchor.col);
      const end = edit.axis === "row"
        ? (region?.range.end.row ?? pivotTable.anchor.row)
        : (region?.range.end.col ?? pivotTable.anchor.col);

      if (edit.kind === "insert") {
        if (edit.start > start && edit.start <= end) {
          return false;
        }
      } else {
        const deleteEnd = edit.start + edit.count - 1;
        if (edit.start <= end && deleteEnd >= start) {
          return false;
        }
      }

      const nextStart = edit.axis === "row"
        ? this.transformStructuralRowIndex(start, edit)
        : this.transformStructuralColumnIndex(start, edit);
      const nextEnd = edit.axis === "row"
        ? this.transformStructuralRowIndex(end, edit)
        : this.transformStructuralColumnIndex(end, edit);
      if (nextStart === null || nextEnd === null) {
        return false;
      }
    }
    return true;
  },

  transformPivotTablesForStructuralEdit(this: WorkbookKernelContext, pivotTables: Record<PivotTableId, SpreadsheetPivotTable>, edit: StructuralEdit): Record<PivotTableId, SpreadsheetPivotTable> {
    const nextPivotTables: Record<PivotTableId, SpreadsheetPivotTable> = {};
    for (const pivotTable of Object.values(pivotTables)) {
      const nextPivotTable = cloneSpreadsheetPivotTable(pivotTable);
      if (pivotTable.sheetId === edit.targetSheetId) {
        const currentResult = this.pivotOrchestrator
          .getRuntimeResultStateSnapshot(pivotTable.id);
        const bounds = normalizeBounds(currentResult?.region?.range ?? {
          start: pivotTable.anchor,
          end: pivotTable.anchor,
        });
        if (!this.isBoundsAffectedByStructuralEdit(bounds, edit)) {
          nextPivotTables[nextPivotTable.id] = nextPivotTable;
          continue;
        }
        const currentIndex = edit.axis === "row"
          ? pivotTable.anchor.row
          : pivotTable.anchor.col;
        const nextIndex = edit.axis === "row"
          ? this.transformStructuralRowIndex(currentIndex, edit)
          : this.transformStructuralColumnIndex(currentIndex, edit);
        if (nextIndex === null) continue;
        nextPivotTable.anchor = edit.axis === "row"
          ? { row: nextIndex, col: pivotTable.anchor.col }
          : { row: pivotTable.anchor.row, col: nextIndex };
      }
      nextPivotTables[nextPivotTable.id] = nextPivotTable;
    }
    return nextPivotTables;
  },

  transformPivotResultStatesForStructuralEdit(this: WorkbookKernelContext, pivotTables: Record<PivotTableId, SpreadsheetPivotTable>, edit: StructuralEdit): Map<PivotTableId, PivotTableResultState> {
    const nextStates = new Map<PivotTableId, PivotTableResultState>();
    for (const pivotTable of Object.values(pivotTables)) {
      const previous = this.pivotOrchestrator
        .getRuntimeResultStateSnapshot(pivotTable.id);
      if (!previous) continue;

      const next = previous;
      if (
        pivotTable.sheetId === edit.targetSheetId
        && next.layout
        && next.region
      ) {
        next.region = createPivotGeneratedRegion(
          pivotTable.sheetId,
          pivotTable.anchor,
          next.layout,
        );
        if (
          next.lastRefreshError
          && isPivotPlacementError(next.lastRefreshError)
        ) {
          delete next.lastRefreshError;
        }
      }
      nextStates.set(pivotTable.id, next);
    }
    return nextStates;
  },

  transformPivotSourcesForStructuralEdit(this: WorkbookKernelContext, pivotSources: Record<PivotSourceId, PivotSource>, currentTables: Record<string, SpreadsheetTable>, nextTables: Record<string, SpreadsheetTable>, edit: StructuralEdit): Record<PivotSourceId, PivotSource> {
    const nextSources: Record<PivotSourceId, PivotSource> = {};
    for (const source of Object.values(pivotSources)) {
      if (source.kind === "table") {
        const currentTable = currentTables[source.tableId];
        if (
          currentTable?.sheetId === edit.targetSheetId
          && !nextTables[source.tableId]
        ) {
          continue;
        }
        nextSources[source.id] = clonePivotSource(source);
        continue;
      }

      if (source.sheetId !== edit.targetSheetId) {
        nextSources[source.id] = clonePivotSource(source);
        continue;
      }

      if (!this.isBoundsAffectedByStructuralEdit(normalizeBounds(source.range), edit)) {
        nextSources[source.id] = clonePivotSource(source);
        continue;
      }

      const transformed = this.transformPivotRangeSourceForStructuralEdit(
        source,
        edit,
      );
      if (transformed) {
        nextSources[source.id] = transformed;
      }
    }
    return nextSources;
  },

  transformPivotRangeSourceForStructuralEdit(this: WorkbookKernelContext, source: PivotRangeSource, edit: StructuralEdit): PivotRangeSource | null {
    const bounds = normalizeBounds(source.range);
    if (edit.axis === "row") {
      const rows = this.projectStructuralRowRange(
        bounds.topLeft.row,
        bounds.bottomRight.row,
        edit,
      );
      if (!rows) return null;
      return {
        ...source,
        range: boundsToCellRange({
          topLeft: { row: rows.start, col: bounds.topLeft.col },
          bottomRight: { row: rows.end, col: bounds.bottomRight.col },
        }, source.range.sheet),
        fieldIds: [...source.fieldIds],
      };
    }

    const columns = this.projectStructuralColumnRange(
      bounds.topLeft.col,
      bounds.bottomRight.col,
      edit,
    );
    if (!columns) return null;

    const projectedFieldIds = new Map<number, string>();
    source.fieldIds.forEach((fieldId, index) => {
      const currentCol = bounds.topLeft.col + index;
      const nextCol = this.transformStructuralColumnIndex(currentCol, edit);
      if (nextCol !== null) {
        projectedFieldIds.set(nextCol, fieldId);
      }
    });
    const usedFieldIds = new Set(source.fieldIds);
    const fieldIds: string[] = [];
    for (let col = columns.start; col <= columns.end; col += 1) {
      const existingFieldId = projectedFieldIds.get(col);
      if (existingFieldId) {
        fieldIds.push(existingFieldId);
        continue;
      }
      const fieldId = this.nextPivotRangeFieldId(source.id, usedFieldIds);
      usedFieldIds.add(fieldId);
      fieldIds.push(fieldId);
    }

    return {
      ...source,
      range: boundsToCellRange({
        topLeft: { row: bounds.topLeft.row, col: columns.start },
        bottomRight: { row: bounds.bottomRight.row, col: columns.end },
      }, source.range.sheet),
      fieldIds,
    };
  },

  nextPivotRangeFieldId(this: WorkbookKernelContext, sourceId: PivotSourceId, usedFieldIds: ReadonlySet<string>): string {
    let index = 1;
    while (usedFieldIds.has(`${sourceId}:field:${index}`)) {
      index += 1;
    }
    return `${sourceId}:field:${index}`;
  },

  invalidatesPivotSourceBindings(this: WorkbookKernelContext, nextPivotSources: Record<PivotSourceId, PivotSource>, nextTables: Record<string, SpreadsheetTable>): boolean {
    return Object.values(this.state.pivotTables).some((pivotTable) => {
      const source = nextPivotSources[pivotTable.sourceId];
      if (!source) return true;

      const availableFieldIds = new Set(
        source.kind === "range"
          ? source.fieldIds
          : nextTables[source.tableId]?.columns.map((column) => column.id) ?? [],
      );
      const usedFieldIds = [
        ...pivotTable.definition.rowFieldIds,
        ...pivotTable.definition.columnFieldIds,
        ...pivotTable.definition.filters.map((filter) => filter.fieldId),
        ...pivotTable.definition.measures.map((measure) => measure.sourceFieldId),
      ];
      return usedFieldIds.some((fieldId) => !availableFieldIds.has(fieldId));
    });
  },

  transformTablesForRowStructuralEdit(this: WorkbookKernelContext, tables: Record<string, SpreadsheetTable>, edit: StructuralEdit, tableOverride?: RowStructuralTableOverride): Record<string, SpreadsheetTable> {
    const nextTables: Record<string, SpreadsheetTable> = {};
    for (const [tableStorageKey, table] of Object.entries(tables)) {
      if (table.sheetId !== edit.targetSheetId) {
        nextTables[tableStorageKey] = this.cloneTable(table);
        continue;
      }

      const currentBounds = getSpreadsheetTableBounds(table);
      if (
        tableOverride?.tableId !== table.id
        && !this.isBoundsAffectedByStructuralEdit(currentBounds, edit)
      ) {
        nextTables[tableStorageKey] = this.cloneTable(table);
        continue;
      }
      const overrideBounds = tableOverride?.tableId === table.id
        ? tableOverride.bounds
        : null;
      const nextBounds = overrideBounds
        ?? this.transformTableBoundsForRowStructuralEdit(currentBounds, edit);
      const normalizedBounds = nextBounds
        ? this.normalizeTableBounds(nextBounds.topLeft, nextBounds.bottomRight)
        : null;
      if (!normalizedBounds) continue;

      const nextTable = this.cloneTable(table);
      nextTable.range = boundsToCellRange(normalizedBounds, table.range.sheet);
      if (!overrideBounds) {
        if (table.hasHeaders) {
          const nextHeaderRow = this.transformStructuralRowIndex(
            currentBounds.topLeft.row,
            edit,
          );
          nextTable.hasHeaders = nextHeaderRow !== null
            && nextHeaderRow === normalizedBounds.topLeft.row;
        }
        if (table.showTotals) {
          const nextTotalRow = this.transformStructuralRowIndex(
            currentBounds.bottomRight.row,
            edit,
          );
          if (nextTotalRow === null || nextTotalRow !== normalizedBounds.bottomRight.row) {
            delete nextTable.showTotals;
          }
        }
      }
      nextTable.columns = nextTable.columns.map((column, columnIndex) => {
        const overrides = this.transformCalculatedFormulaOverridesForRowStructuralEdit(
          nextTable,
          columnIndex,
          column.calculatedFormulaOverrides,
          edit,
        );
        const nextColumn = { ...column };
        delete nextColumn.calculatedFormulaOverrides;
        if (overrides) {
          nextColumn.calculatedFormulaOverrides = overrides;
        }
        return nextColumn;
      });
      nextTables[tableStorageKey] = nextTable;
    }
    return nextTables;
  },

  transformCalculatedFormulaOverridesForRowStructuralEdit(this: WorkbookKernelContext, table: SpreadsheetTable, columnIndex: number, overrides: SpreadsheetTableColumn["calculatedFormulaOverrides"], edit: StructuralEdit): SpreadsheetTableColumn["calculatedFormulaOverrides"] {
    if (!overrides) return undefined;

    const columnBounds = getSpreadsheetTableColumnDataBodyBounds(table, columnIndex);
    if (!columnBounds) return undefined;

    const nextOverrides: Record<number, true> = {};
    for (const [rowKey, enabled] of Object.entries(overrides)) {
      if (!enabled) continue;

      const row = Number(rowKey);
      if (!Number.isInteger(row)) continue;

      const nextRow = this.transformStructuralRowIndex(row, edit);
      if (
        nextRow === null
        || nextRow < columnBounds.topLeft.row
        || nextRow > columnBounds.bottomRight.row
      ) {
        continue;
      }
      nextOverrides[nextRow] = true;
    }

    return Object.keys(nextOverrides).length > 0 ? nextOverrides : undefined;
  },

  transformTableBoundsForRowStructuralEdit(this: WorkbookKernelContext, bounds: RectBounds, edit: StructuralEdit): RectBounds | null {
    const nextRows = this.projectStructuralRowRange(
      bounds.topLeft.row,
      bounds.bottomRight.row,
      edit,
    );
    if (!nextRows) return null;

    return {
      topLeft: {
        row: nextRows.start,
        col: bounds.topLeft.col,
      },
      bottomRight: {
        row: nextRows.end,
        col: bounds.bottomRight.col,
      },
    };
  },

  transformStructuralRowIndex(this: WorkbookKernelContext, index: number, edit: StructuralEdit): number | null {
    if (edit.kind === "insert") {
      if (index < edit.start) return index;
      const nextIndex = index + edit.count;
      return nextIndex < edit.limit ? nextIndex : null;
    }

    const deleteEnd = edit.start + edit.count - 1;
    if (index < edit.start) return index;
    if (index <= deleteEnd) return null;
    return index - edit.count;
  },

  projectStructuralRowRange(this: WorkbookKernelContext, start: number, end: number, edit: StructuralEdit): { start: number; end: number } | null {
    const min = Math.min(start, end);
    const max = Math.max(start, end);
    const survivors: number[] = [];

    for (let row = min; row <= max; row += 1) {
      const transformed = this.transformStructuralRowIndex(row, edit);
      if (transformed !== null) {
        survivors.push(transformed);
      }
    }
    if (survivors.length === 0) return null;

    return start <= end
      ? {
          start: survivors[0]!,
          end: survivors[survivors.length - 1]!,
        }
      : {
          start: survivors[survivors.length - 1]!,
          end: survivors[0]!,
        };
  },

  transformTablesForColumnStructuralEdit(this: WorkbookKernelContext, tables: Record<string, SpreadsheetTable>, sheets: Record<string, Worksheet>, edit: StructuralEdit, tableOverride?: ColumnStructuralTableOverride): Record<string, SpreadsheetTable> {
    const nextTables: Record<string, SpreadsheetTable> = {};
    for (const [tableStorageKey, table] of Object.entries(tables)) {
      if (table.sheetId !== edit.targetSheetId) {
        nextTables[tableStorageKey] = this.cloneTable(table);
        continue;
      }

      const currentBounds = getSpreadsheetTableBounds(table);
      if (
        tableOverride?.tableId !== table.id
        && !this.isBoundsAffectedByStructuralEdit(currentBounds, edit)
      ) {
        nextTables[tableStorageKey] = this.cloneTable(table);
        continue;
      }
      const overrideBounds = tableOverride?.tableId === table.id
        ? tableOverride.bounds
        : null;
      const nextBounds = overrideBounds
        ?? this.transformTableBoundsForColumnStructuralEdit(currentBounds, edit);
      const normalizedBounds = nextBounds
        ? this.normalizeTableBounds(nextBounds.topLeft, nextBounds.bottomRight)
        : null;
      if (!normalizedBounds) continue;

      const sheet = sheets[table.sheetId];
      if (!sheet) continue;

      const nextTable = this.cloneTable(table);
      nextTable.range = boundsToCellRange(normalizedBounds, table.range.sheet);
      nextTable.columns = this.transformTableColumnsForColumnStructuralEdit(
        sheet,
        table,
        currentBounds,
        normalizedBounds,
        edit,
      );
      const filter = this.transformTableFilterForColumnStructuralEdit(
        table.filter,
        normalizedBounds,
        edit,
      );
      if (filter) {
        nextTable.filter = filter;
      } else {
        delete nextTable.filter;
      }
      nextTables[tableStorageKey] = nextTable;
    }
    return nextTables;
  },

  transformTableColumnsForColumnStructuralEdit(this: WorkbookKernelContext, sheet: Worksheet, table: SpreadsheetTable, currentBounds: RectBounds, nextBounds: RectBounds, edit: StructuralEdit): SpreadsheetTableColumn[] {
    const nextWidth = nextBounds.bottomRight.col - nextBounds.topLeft.col + 1;
    const projectedColumns: Array<SpreadsheetTableColumn | undefined> = Array.from({
      length: nextWidth,
    });

    for (let index = 0; index < table.columns.length; index += 1) {
      const column = table.columns[index];
      if (!column) continue;

      const currentCol = currentBounds.topLeft.col + index;
      const nextCol = this.transformStructuralColumnIndex(currentCol, edit);
      if (
        nextCol === null
        || nextCol < nextBounds.topLeft.col
        || nextCol > nextBounds.bottomRight.col
      ) {
        continue;
      }

      projectedColumns[nextCol - nextBounds.topLeft.col] = column;
    }

    const requestedNames = Array.from({ length: nextWidth }, (_, index) => {
      const projected = projectedColumns[index];
      if (projected) return projected.name;
      if (!table.hasHeaders) return undefined;

      const col = nextBounds.topLeft.col + index;
      return sheet.cells[cellKey(nextBounds.topLeft.row, col)]?.input;
    });
    const names = createSpreadsheetTableColumnNames(nextWidth, requestedNames);
    const usedIds = new Set(table.columns.map((column) => column.id));

    return names.map((name, index) => {
      const current = projectedColumns[index];
      if (current) {
        return {
          ...current,
          name,
          index,
          ...(current.calculatedFormula ? { calculatedFormula: current.calculatedFormula } : {}),
          ...withCalculatedFormulaOverrides(current.calculatedFormulaOverrides),
          ...(current.total ? { total: cloneTableColumnTotal(current.total) } : {}),
        };
      }

      const id = this.nextTableColumnId(usedIds);
      usedIds.add(id);
      return {
        id,
        name,
        index,
      };
    });
  },

  transformTableFilterForColumnStructuralEdit(this: WorkbookKernelContext, filter: SpreadsheetTableFilter | undefined, bounds: RectBounds, edit: StructuralEdit): SpreadsheetTableFilter | undefined {
    if (!filter) return undefined;

    const criteria = Object.fromEntries(
      Object.entries(filter.criteria).flatMap(([key, criterion]) => {
        const col = Number(key);
        if (!Number.isInteger(col)) return [];

        const nextCol = this.transformStructuralColumnIndex(col, edit);
        if (
          nextCol === null
          || nextCol < bounds.topLeft.col
          || nextCol > bounds.bottomRight.col
        ) {
          return [];
        }

        return [[nextCol, cloneFilterCriterion(criterion)]];
      }),
    ) as Record<number, WorksheetFilterCriterion>;

    let sort: WorksheetFilterSort | undefined;
    if (filter.sort) {
      const nextCol = this.transformStructuralColumnIndex(filter.sort.col, edit);
      if (
        nextCol !== null
        && nextCol >= bounds.topLeft.col
        && nextCol <= bounds.bottomRight.col
      ) {
        sort = { ...filter.sort, col: nextCol };
      }
    }

    if (Object.keys(criteria).length === 0 && !sort) {
      return undefined;
    }

    return {
      criteria,
      ...(sort ? { sort } : {}),
    };
  },

  transformTableBoundsForColumnStructuralEdit(this: WorkbookKernelContext, bounds: RectBounds, edit: StructuralEdit): RectBounds | null {
    const nextCols = this.projectStructuralColumnRange(
      bounds.topLeft.col,
      bounds.bottomRight.col,
      edit,
    );
    if (!nextCols) return null;

    return {
      topLeft: {
        row: bounds.topLeft.row,
        col: nextCols.start,
      },
      bottomRight: {
        row: bounds.bottomRight.row,
        col: nextCols.end,
      },
    };
  },

  transformStructuralColumnIndex(this: WorkbookKernelContext, index: number, edit: StructuralEdit): number | null {
    if (edit.kind === "insert") {
      if (index < edit.start) return index;
      const nextIndex = index + edit.count;
      return nextIndex < edit.limit ? nextIndex : null;
    }

    const deleteEnd = edit.start + edit.count - 1;
    if (index < edit.start) return index;
    if (index <= deleteEnd) return null;
    return index - edit.count;
  },

  projectStructuralColumnRange(this: WorkbookKernelContext, start: number, end: number, edit: StructuralEdit): { start: number; end: number } | null {
    const min = Math.min(start, end);
    const max = Math.max(start, end);
    const survivors: number[] = [];

    for (let col = min; col <= max; col += 1) {
      const transformed = this.transformStructuralColumnIndex(col, edit);
      if (transformed !== null) {
        survivors.push(transformed);
      }
    }
    if (survivors.length === 0) return null;

    return start <= end
      ? {
          start: survivors[0]!,
          end: survivors[survivors.length - 1]!,
        }
      : {
          start: survivors[survivors.length - 1]!,
          end: survivors[0]!,
        };
  },

  nextTableColumnId(this: WorkbookKernelContext, usedIds: Set<string>): string {
    let index = 1;
    while (usedIds.has(`column_${index}`)) {
      index += 1;
    }
    return `column_${index}`;
  },

  getDeletedTableColumnInvalidationsForColumnStructuralEdit(this: WorkbookKernelContext, tables: Record<string, SpreadsheetTable>, edit: StructuralEdit): DeletedTableColumnInvalidation[] {
    if (edit.kind !== "delete") return [];

    const deleteStart = edit.start;
    const deleteEnd = edit.start + edit.count - 1;
    const invalidations: DeletedTableColumnInvalidation[] = [];

    for (const [tableStorageKey, table] of Object.entries(tables)) {
      if (table.sheetId !== edit.targetSheetId) continue;

      const bounds = getSpreadsheetTableBounds(table);
      if (!this.isBoundsAffectedByStructuralEdit(bounds, edit)) continue;
      const startCol = Math.max(bounds.topLeft.col, deleteStart);
      const endCol = Math.min(bounds.bottomRight.col, deleteEnd);
      if (startCol > endCol) continue;

      const names = new Set<string>();
      for (let col = startCol; col <= endCol; col += 1) {
        const columnName = table.columns[col - bounds.topLeft.col]?.name;
        if (columnName) names.add(columnName);
      }
      if (names.size === 0) continue;

      invalidations.push({
        tableId: table.id,
        tableStorageKey,
        tableName: table.name,
        columnNames: [...names],
      });
    }

    return invalidations;
  },

  tablesOverlap(this: WorkbookKernelContext, tables: Record<string, SpreadsheetTable>): boolean {
    const tableList = Object.values(tables);
    for (let leftIndex = 0; leftIndex < tableList.length; leftIndex += 1) {
      for (let rightIndex = leftIndex + 1; rightIndex < tableList.length; rightIndex += 1) {
        if (doSpreadsheetTableRangesOverlap(tableList[leftIndex]!, tableList[rightIndex]!)) {
          return true;
        }
      }
    }
    return false;
  },

  getOutlineAxisLimit(this: WorkbookKernelContext, sheet: Worksheet, axis: WorksheetOutlineAxis): number {
    return axis === "row"
      ? normalizeGridDimension(sheet.gridRows, this.state.config.rows)
      : normalizeGridDimension(sheet.gridCols, this.state.config.cols);
  },

  getOutlineRange(this: WorkbookKernelContext, sheet: Worksheet, axis: WorksheetOutlineAxis, start: number, count: number): { start: number; end: number } | null {
    const limit = this.getOutlineAxisLimit(sheet, axis);
    const normalizedCount = Math.floor(count);
    if (
      !Number.isInteger(start)
      || start < 0
      || start >= limit
      || !Number.isFinite(count)
      || normalizedCount < 1
    ) {
      return null;
    }
    const end = Math.min(limit - 1, start + normalizedCount - 1);
    return start === 0 && end === limit - 1 ? null : { start, end };
  },

  canGroupOutline(this: WorkbookKernelContext, sheetId: string, axis: WorksheetOutlineAxis, start: number, count: number): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return false;
    const range = this.getOutlineRange(sheet, axis, start, count);
    if (!range) return false;
    return getWorksheetOutlineGroups(sheet, axis).every((group) => (
      canWorksheetOutlineGroupsCoexist(group, range)
    ));
  },

  groupOutline(this: WorkbookKernelContext, sheetId: string, axis: WorksheetOutlineAxis, start: number, count: number): boolean {
    const sheet = this.state.sheets[sheetId];
    const range = sheet ? this.getOutlineRange(sheet, axis, start, count) : null;
    if (!sheet || !range || !this.canGroupOutline(sheetId, axis, start, count)) {
      return false;
    }
    const usedIds = new Set([
      ...(sheet.rowGroups ?? []).map((group) => group.id),
      ...(sheet.columnGroups ?? []).map((group) => group.id),
    ]);
    let suffix = 1;
    let id = `outline-${axis}-${suffix}`;
    while (usedIds.has(id)) {
      suffix += 1;
      id = `outline-${axis}-${suffix}`;
    }
    const nextGroup: WorksheetOutlineGroup = {
      id,
      ...range,
      collapsed: false,
    };

    this.updateDocument((document) => {
      const target = document.sheets[sheetId];
      if (!target) return;
      if (axis === "row") {
        target.rowGroups = sortWorksheetOutlineGroups([
          ...(target.rowGroups ?? []),
          nextGroup,
        ]);
      } else {
        target.columnGroups = sortWorksheetOutlineGroups([
          ...(target.columnGroups ?? []),
          nextGroup,
        ]);
      }
    }, { recalc: false });
    return true;
  },

  findOutlineGroupForRange(this: WorkbookKernelContext, sheet: Worksheet, axis: WorksheetOutlineAxis, start: number, count: number): WorksheetOutlineGroup | null {
    const range = this.getOutlineRange(sheet, axis, start, count);
    if (!range) return null;
    const groups = getWorksheetOutlineGroups(sheet, axis);
    const exact = groups.find((group) => (
      group.start === range.start && group.end === range.end
    ));
    if (exact) return exact;
    const containing = groups
      .filter((group) => group.start <= range.start && group.end >= range.end)
      .sort((left, right) => (
        (left.end - left.start) - (right.end - right.start)
      ));
    if (containing[0]) return containing[0];
    return groups
      .filter((group) => group.start >= range.start && group.end <= range.end)
      .sort((left, right) => (
        (right.end - right.start) - (left.end - left.start)
      ))[0] ?? null;
  },

  canUngroupOutline(this: WorkbookKernelContext, sheetId: string, axis: WorksheetOutlineAxis, start: number, count: number): boolean {
    const sheet = this.state.sheets[sheetId];
    return !!sheet && !!this.findOutlineGroupForRange(sheet, axis, start, count);
  },

  ungroupOutline(this: WorkbookKernelContext, sheetId: string, axis: WorksheetOutlineAxis, start: number, count: number): boolean {
    const sheet = this.state.sheets[sheetId];
    const group = sheet
      ? this.findOutlineGroupForRange(sheet, axis, start, count)
      : null;
    if (!sheet || !group) return false;

    this.updateDocument((document) => {
      const target = document.sheets[sheetId];
      if (!target) return;
      if (axis === "row") {
        target.rowGroups = (target.rowGroups ?? []).filter(
          (candidate) => candidate.id !== group.id,
        );
      } else {
        target.columnGroups = (target.columnGroups ?? []).filter(
          (candidate) => candidate.id !== group.id,
        );
      }
    }, { recalc: axis === "row" && group.collapsed });
    return true;
  },

  setAxisHidden(this: WorkbookKernelContext, sheetId: string, axis: "row" | "column", start: number, count: number, hidden: boolean): boolean {
    const sheet = this.state.sheets[sheetId];
    const limit = axis === "row" ? this.state.config.rows : this.state.config.cols;
    const normalizedCount = Math.max(1, Math.floor(count));
    if (!sheet || start < 0 || start >= limit) return false;

    const hiddenMap = axis === "row" ? (sheet.hiddenRows ?? {}) : (sheet.hiddenColumns ?? {});
    const end = Math.min(limit, start + normalizedCount);

    if (hidden) {
      const effectiveHiddenMap = axis === "row"
        ? getWorksheetEffectiveHiddenRows(sheet)
        : getWorksheetEffectiveHiddenColumns(sheet);
      const visibleInRange = this.countVisibleAxisEntries(effectiveHiddenMap, start, end);
      const visibleTotal = this.countVisibleAxisEntries(effectiveHiddenMap, 0, limit);
      if (visibleInRange === 0 || visibleTotal - visibleInRange <= 0) return false;
    } else {
      let hasHiddenInRange = false;
      for (let index = start; index < end; index += 1) {
        if (hiddenMap[index]) {
          hasHiddenInRange = true;
          break;
        }
      }
      if (!hasHiddenInRange) return false;
    }

    this.updateDocument((document) => {
      const targetSheet = document.sheets[sheetId];
      if (!targetSheet) return;
      const targetHiddenMap = axis === "row"
        ? (targetSheet.hiddenRows ??= {})
        : (targetSheet.hiddenColumns ??= {});

      for (let index = start; index < end; index += 1) {
        if (hidden) {
          targetHiddenMap[index] = true;
        } else {
          delete targetHiddenMap[index];
        }
      }
    }, { recalc: axis === "row" });

    return true;
  },

  normalizeFilteredRows(this: WorkbookKernelContext, rows: Iterable<number> | Record<number, boolean>): Record<number, boolean> {
    const result: Record<number, boolean> = {};
    const limit = this.state.config.rows;
    const iterable = rows as Iterable<number>;

    if (typeof iterable[Symbol.iterator] === "function") {
      for (const row of iterable) {
        if (Number.isInteger(row) && row >= 0 && row < limit) {
          result[row] = true;
        }
      }
      return result;
    }

    for (const [key, hidden] of Object.entries(rows)) {
      const row = Number(key);
      if (hidden && Number.isInteger(row) && row >= 0 && row < limit) {
        result[row] = true;
      }
    }

    return result;
  },

  hasSpillInRange(this: WorkbookKernelContext, sheet: Worksheet, bounds: RectBounds): boolean {
    for (let row = bounds.topLeft.row; row <= bounds.bottomRight.row; row += 1) {
      for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
        if (sheet.cells[cellKey(row, col)]?.spill) {
          return true;
        }
      }
    }

    return false;
  },

  canSortRange(this: WorkbookKernelContext, sheetId: string, sheet: Worksheet, bounds: RectBounds, sortCol: number): boolean {
    const { rows, cols } = this.state.config;
    return !(
      bounds.topLeft.row < 0
      || bounds.topLeft.col < 0
      || bounds.bottomRight.row >= rows
      || bounds.bottomRight.col >= cols
      || sortCol < bounds.topLeft.col
      || sortCol > bounds.bottomRight.col
      || bounds.topLeft.row + 1 > bounds.bottomRight.row
      || this.hasPivotGeneratedRegionIntersection(sheetId, bounds)
      || this.hasMergeInRange(sheetId, bounds)
      || this.hasSpillInRange(sheet, bounds)
    );
  },

  normalizeTableSortKeys(this: WorkbookKernelContext, table: SpreadsheetTable, sortKeys: readonly SpreadsheetTableSortKey[]): SpreadsheetTableSortKey[] {
    const result: SpreadsheetTableSortKey[] = [];
    const seen = new Set<number>();

    for (const sortKey of sortKeys) {
      if (
        !Number.isInteger(sortKey.columnIndex)
        || sortKey.columnIndex < 0
        || sortKey.columnIndex >= table.columns.length
        || (sortKey.order !== "asc" && sortKey.order !== "desc")
        || seen.has(sortKey.columnIndex)
      ) {
        continue;
      }

      seen.add(sortKey.columnIndex);
      result.push({
        columnIndex: sortKey.columnIndex,
        order: sortKey.order,
      });
    }

    return result;
  },

  getSortableRowIndexes(this: WorkbookKernelContext, bounds: RectBounds): number[] {
    const dataStartRow = bounds.topLeft.row + 1;
    return Array.from(
      { length: bounds.bottomRight.row - dataStartRow + 1 },
      (_, index) => dataStartRow + index,
    );
  },

  reorderRangeRows(this: WorkbookKernelContext, sheetId: string, bounds: RectBounds, sourceRows: number[], orderedRows: number[]): void {
    const dataStartRow = bounds.topLeft.row + 1;
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return;
    const idCounts = countWorksheetRowBundleMetadataIds(
      sheet,
      bounds,
      sourceRows,
      orderedRows,
    );
    const dataValidationReservation = planGeneratedIds(
      this.dataValidationCounter,
      idCounts.dataValidationRules,
      "dv-",
      "Data-validation",
    );
    const conditionalFormatReservation = planGeneratedIds(
      this.conditionalFormatCounter,
      idCounts.conditionalFormats,
      "cf-",
      "Conditional-format",
    );
    const targetSheet = cloneWorksheet(sheet);
    permuteWorksheetRowBundleMetadata(
      targetSheet,
      bounds,
      sourceRows,
      orderedRows,
      {
        dataValidationRuleIds: dataValidationReservation.ids,
        conditionalFormatIds: conditionalFormatReservation.ids,
      },
    );

    const rowSnapshots = new Map<number, Map<number, CellData | undefined>>();
    for (const sourceRow of sourceRows) {
      const snapshot = new Map<number, CellData | undefined>();
      for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
        const cell = targetSheet.cells[cellKey(sourceRow, col)];
        snapshot.set(col, cell ? this.cloneSortedCell(cell) : undefined);
      }
      rowSnapshots.set(sourceRow, snapshot);
    }

    for (let offset = 0; offset < orderedRows.length; offset += 1) {
      const sourceRow = orderedRows[offset]!;
      const destinationRow = dataStartRow + offset;
      const snapshot = rowSnapshots.get(sourceRow);
      if (!snapshot) continue;

      for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
        const key = cellKey(destinationRow, col);
        const sourceCell = snapshot.get(col);
        if (!sourceCell) {
          delete targetSheet.cells[key];
          continue;
        }

        targetSheet.cells[key] = this.prepareSortedCell(
          sourceCell,
          sourceRow,
          destinationRow,
        );
      }
    }

    this.updateDocument((document) => {
      if (!document.sheets[sheetId]) return;
      document.sheets[sheetId] = targetSheet;
      this.dataValidationCounter = dataValidationReservation.nextCounter;
      this.conditionalFormatCounter = conditionalFormatReservation.nextCounter;
      this.rebuildFormulaPlan(document);
    }, {
      dirtyPivotSourceRanges: [{
        sheetId,
        range: boundsToCellRange(bounds),
      }],
    });
  },

  cloneSortedCell(this: WorkbookKernelContext, cell: CellData): CellData {
    return projectWorkbookCellMutation("sort", { source: cell }) as CellData;
  },

  prepareSortedCell(this: WorkbookKernelContext, cell: CellData, sourceRow: number, destinationRow: number): CellData {
    const nextCell = this.cloneSortedCell(cell);
    if (!isFormulaInput(nextCell.input) || sourceRow === destinationRow) {
      return nextCell;
    }

    nextCell.input = translateFormulaReferences(
      nextCell.input,
      destinationRow - sourceRow,
      0,
    );
    parseInput(
      nextCell,
      this.numericBackend,
      this.locale,
      this.dateOrderPreference,
      this.decimalSeparator,
      this.thousandsSeparator,
      this.functionLanguage,
      "canonical",
      this.formulaFunctionRegistry,
    );

    return nextCell;
  },

  compareCellsForSort(this: WorkbookKernelContext, left: CellValue, right: CellValue, order: "asc" | "desc", collator: Intl.Collator): number {
    const leftBlank = left === null || left === "";
    const rightBlank = right === null || right === "";
    if (leftBlank || rightBlank) {
      if (leftBlank && rightBlank) return 0;
      return leftBlank ? 1 : -1;
    }

    const leftRank = this.getSortValueRank(left);
    const rightRank = this.getSortValueRank(right);
    if (leftRank !== rightRank) {
      return leftRank - rightRank;
    }

    let comparison = 0;
    if (typeof left === "boolean" && typeof right === "boolean") {
      comparison = Number(left) - Number(right);
    } else if ((typeof left === "number" || isNumericValue(left)) && (typeof right === "number" || isNumericValue(right))) {
      comparison = this.toSortableNumber(left) - this.toSortableNumber(right);
    } else if (isError(left) && isError(right)) {
      comparison = collator.compare(left.toString(), right.toString());
    } else {
      comparison = collator.compare(this.toSortableText(left), this.toSortableText(right));
    }

    return order === "asc" ? comparison : -comparison;
  },

  getSortValueRank(this: WorkbookKernelContext, value: CellValue): number {
    if (typeof value === "number" || isNumericValue(value)) return 0;
    if (typeof value === "string") return 1;
    if (typeof value === "boolean") return 2;
    if (isError(value)) return 3;
    return 4;
  },

  toSortableNumber(this: WorkbookKernelContext, value: CellValue): number {
    if (typeof value === "number") return value;
    if (isNumericValue(value)) return numericToApproxNumber(value);
    return Number.NaN;
  },

  toSortableText(this: WorkbookKernelContext, value: CellValue): string {
    if (typeof value === "string") return value;
    if (isError(value)) return value.toString();
    return String(value ?? "");
  },

  normalizeFilterCriteria(this: WorkbookKernelContext, criteria: Record<number, WorksheetFilterCriterion>, bounds: RectBounds): Record<number, WorksheetFilterCriterion> {
    const result: Record<number, WorksheetFilterCriterion> = {};

    for (const [key, criterion] of Object.entries(criteria)) {
      const col = Number(key);
      if (!Number.isInteger(col) || col < bounds.topLeft.col || col > bounds.bottomRight.col) {
        continue;
      }

      const normalized = this.normalizeFilterCriterion(criterion);
      if (normalized) {
        result[col] = normalized;
      }
    }

    return result;
  },

  getPreservedFilterSort(this: WorkbookKernelContext, filter: WorksheetFilter | undefined, bounds: RectBounds): WorksheetFilterSort | undefined {
    if (!filter || !this.filterMatchesBounds(filter, bounds)) {
      return undefined;
    }

    return this.normalizeFilterSort(filter.sort, bounds);
  },

  getFilterSortForBounds(this: WorkbookKernelContext, filter: WorksheetFilter | undefined, bounds: RectBounds): WorksheetFilterSort | undefined {
    return this.getPreservedFilterSort(filter, bounds);
  },

  updateFilterSort(this: WorkbookKernelContext, sheetId: string, bounds: RectBounds, sort: WorksheetFilterSort | undefined): void {
    if (!sort) return;

    this.updateDocument((document) => {
      const targetSheet = document.sheets[sheetId];
      if (!targetSheet?.filters) return;

      if (!this.filterMatchesBounds(targetSheet.filters, bounds)) {
        return;
      }

      targetSheet.filters = {
        ...targetSheet.filters,
        sort: this.cloneFilterSort(sort),
      };
    }, { recalc: false, reapplyFilters: false });
  },

  cloneFilterSort(this: WorkbookKernelContext, sort: WorksheetFilterSort): WorksheetFilterSort {
    return sort.kind === "value"
      ? { ...sort }
      : { ...sort, ...(sort.color ? { color: sort.color } : {}) };
  },

  normalizeFilterSort(this: WorkbookKernelContext, sort: WorksheetFilterSort | undefined, bounds: RectBounds): WorksheetFilterSort | undefined {
    if (!sort) return undefined;
    if (
      !Number.isInteger(sort.col)
      || sort.col < bounds.topLeft.col
      || sort.col > bounds.bottomRight.col
    ) {
      return undefined;
    }

    if (sort.kind === "value") {
      return {
        kind: "value",
        col: sort.col,
        order: sort.order,
      };
    }

    if (sort.target !== "bgColor" && sort.target !== "textColor") {
      return undefined;
    }

    const normalizedColor = normalizeWorksheetColor(sort.color);
    return {
      kind: "color",
      col: sort.col,
      target: sort.target,
      ...(normalizedColor ? { color: normalizedColor } : {}),
    };
  },

  filterMatchesBounds(this: WorkbookKernelContext, filter: WorksheetFilter | undefined, bounds: RectBounds): boolean {
    if (!filter) return false;
    const filterBounds = normalizeBounds(filter.range);
    return filterBounds.topLeft.row === bounds.topLeft.row
      && filterBounds.topLeft.col === bounds.topLeft.col
      && filterBounds.bottomRight.row === bounds.bottomRight.row
      && filterBounds.bottomRight.col === bounds.bottomRight.col;
  },

  normalizeFilterCriterion(this: WorkbookKernelContext, criterion: WorksheetFilterCriterion): WorksheetFilterCriterion | null {
    switch (criterion.type) {
      case "blank":
      case "nonBlank":
        return { type: criterion.type };
      case "equals":
      case "notEquals":
      case "contains":
      case "notContains":
      case "beginsWith":
      case "notBeginsWith":
      case "endsWith":
      case "notEndsWith":
        if (typeof criterion.value === "number" && !Number.isFinite(criterion.value)) {
          return null;
        }
        return { type: criterion.type, value: criterion.value };
      case "greaterThan":
      case "greaterThanOrEqual":
      case "lessThan":
      case "lessThanOrEqual":
      case "dateEquals":
      case "dateNotEquals":
      case "dateBefore":
      case "dateOnOrBefore":
      case "dateAfter":
      case "dateOnOrAfter":
        return Number.isFinite(criterion.value)
          ? { type: criterion.type, value: criterion.value }
          : null;
      case "color": {
        if (criterion.target !== "bgColor" && criterion.target !== "textColor") {
          return null;
        }

        const normalizedColor = normalizeWorksheetColor(criterion.color);
        return {
          type: "color",
          target: criterion.target,
          ...(normalizedColor ? { color: normalizedColor } : {}),
        };
      }
      case "oneOf": {
        const normalizedValues = criterion.values
          .filter((value) => typeof value !== "number" || Number.isFinite(value))
          .sort((left, right) => getWorksheetFilterValueKey(left).localeCompare(getWorksheetFilterValueKey(right)));

        const dedupedValues = normalizedValues.filter((value, index) =>
          index === 0 || getWorksheetFilterValueKey(value) !== getWorksheetFilterValueKey(normalizedValues[index - 1]),
        );
        if (dedupedValues.length === 0 && !criterion.includeBlank) {
          return null;
        }

        return {
          type: "oneOf",
          values: dedupedValues,
          includeBlank: criterion.includeBlank ? true : undefined,
        };
      }
      case "compound": {
        const left = this.normalizeFilterCriterion(criterion.criteria[0]);
        const right = this.normalizeFilterCriterion(criterion.criteria[1]);
        if (!left || !right || left.type === "oneOf" || right.type === "oneOf" || left.type === "compound" || right.type === "compound") {
          return null;
        }

        return {
          type: "compound",
          operator: criterion.operator,
          criteria: [left, right],
        };
      }
    }
  },

  filtersEqual(this: WorkbookKernelContext, left: Worksheet["filters"] | undefined, right: Worksheet["filters"] | undefined): boolean {
    if (!left || !right) return left === right;
    const leftBounds = normalizeBounds(left.range);
    const rightBounds = normalizeBounds(right.range);
    if (
      leftBounds.topLeft.row !== rightBounds.topLeft.row
      || leftBounds.topLeft.col !== rightBounds.topLeft.col
      || leftBounds.bottomRight.row !== rightBounds.bottomRight.row
      || leftBounds.bottomRight.col !== rightBounds.bottomRight.col
    ) {
      return false;
    }

    if (!this.filterSortsEqual(left.sort, right.sort)) {
      return false;
    }

    const leftKeys = Object.keys(left.criteria).sort((a, b) => Number(a) - Number(b));
    const rightKeys = Object.keys(right.criteria).sort((a, b) => Number(a) - Number(b));
    if (leftKeys.length !== rightKeys.length) return false;

    return leftKeys.every((key, index) => {
      if (key !== rightKeys[index]) return false;
      return this.filterCriteriaEqual(left.criteria[Number(key)], right.criteria[Number(key)]);
    });
  },

  filterCriteriaEqual(this: WorkbookKernelContext, left: WorksheetFilterCriterion | undefined, right: WorksheetFilterCriterion | undefined): boolean {
    return worksheetFilterCriteriaEqual(left, right);
  },

  tableStyleOptionsEqual(this: WorkbookKernelContext, left: SpreadsheetTableStyleOptions, right: SpreadsheetTableStyleOptions): boolean {
    return (
      left.showHeaderRow === right.showHeaderRow
      && left.showFilterButtons === right.showFilterButtons
      && left.bandedRows === right.bandedRows
      && left.bandedColumns === right.bandedColumns
      && left.firstColumn === right.firstColumn
      && left.lastColumn === right.lastColumn
    );
  },

  filterSortsEqual(this: WorkbookKernelContext, left: WorksheetFilterSort | undefined, right: WorksheetFilterSort | undefined): boolean {
    if (!left || !right) return left === right;
    if (left.kind !== right.kind || left.col !== right.col) return false;
    if (left.kind === "value" && right.kind === "value") {
      return left.order === right.order;
    }
    if (left.kind === "color" && right.kind === "color") {
      return left.target === right.target
        && normalizeWorksheetColor(left.color) === normalizeWorksheetColor(right.color);
    }
    return false;
  },

  evaluateFilterRegionsForSheet(this: WorkbookKernelContext, sheet: Worksheet, tables: Record<string, SpreadsheetTable> = this.state.tables): Record<number, boolean> {
    return evaluateWorksheetFilterRegions(
      sheet,
      getWorksheetFilterRegionsForSheet(sheet, this.getTableAutoFilterTables(tables)),
    );
  },

  reapplyFiltersForDocument(this: WorkbookKernelContext, document: Pick<SpreadsheetDocumentState, "sheets" | "tables">): boolean {
    let changed = false;
    const tables = this.getTableAutoFilterTables(document.tables);
    for (const sheet of Object.values(document.sheets)) {
      const regions = getWorksheetFilterRegionsForSheet(sheet, tables);
      if (regions.length === 0) continue;

      const nextFilteredRows = evaluateWorksheetFilterRegions(sheet, regions);
      if (this.axisMapsEqual(sheet.filteredRows, nextFilteredRows)) continue;
      sheet.filteredRows = nextFilteredRows;
      changed = true;
    }
    return changed;
  },

  axisMapsEqual(this: WorkbookKernelContext, left: Record<number, boolean> | undefined, right: Record<number, boolean> | undefined): boolean {
    const leftKeys = this.trueAxisKeys(left);
    const rightKeys = this.trueAxisKeys(right);
    if (leftKeys.length !== rightKeys.length) return false;
    return leftKeys.every((key, index) => key === rightKeys[index]);
  },

  trueAxisKeys(this: WorkbookKernelContext, map: Record<number, boolean> | undefined): string[] {
    return Object.entries(map ?? {})
      .filter(([, hidden]) => hidden)
      .map(([key]) => String(Number(key)))
      .sort((a, b) => Number(a) - Number(b));
  },

  countVisibleAxisEntries(this: WorkbookKernelContext, hiddenMap: Record<number, boolean>, start: number, end: number): number {
    let visible = 0;
    for (let index = start; index < end; index += 1) {
      if (!hiddenMap[index]) {
        visible += 1;
      }
    }
    return visible;
  },
};
export type StructureMethods = typeof structureMethods;

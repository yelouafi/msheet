import {
  SPREADSHEET_CLIPBOARD_MIME,
  cellValueToClipboardText,
  cloneClipboard,
  cloneClipboardPayload,
  parseTSV,
  stringifyTSV,
  type SpreadsheetClipboard,
  type SpreadsheetClipboardPayload,
  type SpreadsheetPasteSpecialMode,
} from "./clipboard";
import { getStableCellData } from "./cell-data";
import {
  createConditionalFormatEvaluationCache,
  cloneConditionalFormatRule,
  getEffectiveCellData as resolveEffectiveCellData,
  type ConditionalFormatEvaluationCache,
  type ConditionalFormatEvaluationOptions,
  normalizeConditionalFormatFormulaInput,
  normalizeConditionalFormatRules,
} from "@msheet/conditional-formatting";
import { cellKey, colToLetter, coordToLabel, labelToCoord, parseKey } from "@msheet/core/cell-address";
import { cloneCellFormat, normalizeCellFormat } from "@msheet/core/cell-format";
import { createSelection, getSelectionBounds, iterateSelection } from "@msheet/core/selection";
import { normalizeDocumentColor } from "@msheet/core/document-colors";
import { findNamedRangeForBounds, normalizeNamedRangeKey } from "@msheet/core/named-ranges";
import type {
  BorderLineStyle,
  BorderStyle,
  CellCoord,
  CellData,
  CellFormat,
  CellRange,
  CellValue,
  ConditionalFormatColorScaleStop,
  ConditionalFormatCondition,
  ConditionalFormatDataBarStop,
  ConditionalFormatFormulaOperand,
  ConditionalFormatNumberOperand,
  ConditionalFormatRule,
  ConditionalFormatTextOperand,
  CellSource,
  SelectionRange,
  SelectionState,
  Worksheet,
  WorksheetColorTarget,
  WorksheetFilterCriterion,
} from "@msheet/core/types";
import type {
  CellWrite,
  SpreadsheetDocumentState,
  SpreadsheetEngine,
} from "@msheet/workbook";
import {
  getAutofillPlan as resolveAutofillPlan,
  isAutofillVertical,
  type AutofillPlan,
} from "./autofill";
import {
  type HistoryEntry,
  type HistoryState,
  withHistory,
  undo as undoHistory,
  redo as redoHistory,
} from "./history";
import { resolveFormulaDialect } from "@msheet/formula/dialect";
import { resolveBooleanLiteral } from "@msheet/formula/localization";
import {
  applyFormulaAutocompleteSuggestion,
  applyFormulaSignatureOption as applyFormulaSignatureHelpOption,
  buildFormulaRangeReferenceLabel,
  buildFormulaReferenceLabel,
  canonicalizeFormulaInput,
  createInactiveFormulaReferenceEditState,
  extractFormulaRefs,
  getFormulaAutocomplete,
  getFormulaExpression,
  getFormulaInputParts,
  getLocalizedCellEditorInput,
  getFormulaSignatureHelp,
  isFormulaReferenceInput,
  localizeFormulaInput,
  normalizeFormulaReferenceSelection,
  replaceFormulaReferenceEdit,
  renameSheetRefsInFormula,
  resolveFormulaSignatureOptionIndex,
  REF_COLORS,
  startFormulaReferenceEdit,
  translateFormulaReferences,
  type FormulaAutocompleteResult,
  type FormulaRef,
  type FormulaReferenceEditState,
  type FormulaSignatureHelpResult,
  isFormulaInput,
} from "@msheet/formula-language";
import {
  DEFAULT_BORDER_COLOR,
  DEFAULT_BORDER_LINE_STYLE,
  DEFAULT_BORDER_WIDTH,
  createBorderEdgeKey,
  createBorderStyle,
  getBorderEdgeRefsForSide,
  getBorderEdgeOwnerForSide,
  getBorderSidesForPreset,
  getOwnerCellForBorderEdge,
  hasBorderEdgesInBounds,
  isBorderEdgeKeyInBounds,
  normalizeBorderColor,
  normalizeBorderEdge,
  normalizeBorderLineStyle,
  normalizeBorderWidth,
  parseBorderEdgeKey,
  translateBorderEdgeKey,
  withBorderEdgeContribution,
  type BorderPreset,
  type BorderEdgeOwner,
  type BorderSide,
} from "@msheet/core/borders";
import type { NumericBackend, NumericValue } from "@msheet/core/numeric";
import {
  formatNumericForDisplay,
  isNumericValue,
  numericToApproxNumber,
  parseNumericInputDetailsWithSeparators,
  parseNumericInputWithSeparators,
} from "@msheet/core/numeric";
import {
  type DateOrderPreference,
  formatTemporalInput,
  parseTemporalInput,
  type TemporalInputKind,
} from "@msheet/core/temporal";
import {
  expandBoundsToMergedRegions,
  getMergeBounds,
  type MergeSelectionMode,
} from "@msheet/core/merges";
import { areBoundsEqual, doBoundsIntersect, normalizeBounds, type RectBounds } from "@msheet/core/bounds";
import { formatCellDisplayValue } from "@msheet/formula/display-format";
import {
  criterionForCell,
  getCellColorValue,
  getWorksheetFilterCriterionKey,
} from "@msheet/core/worksheet-filters";
import {
  areFilterCriteriaEqual as areWorksheetFilterCriteriaEqual,
  buildDefaultFilterMenuSelection,
  buildFilterMenuCriterionFromDraft,
  filterMenuConditionOperatorNeedsValue,
  getDefaultFilterMenuConditionValueOperator,
  getFilterMenuConditionOperators,
  getInitialFilterMenuDraftState as getInitialWorksheetFilterMenuDraftState,
  isFilterMenuConditionReady,
  type FilterCellDisplayResolver,
  type FilterColumnValueType,
  type FilterHeaderColorOption,
  type FilterHeaderColumnModel,
  type FilterHeaderMenuModel,
  type FilterHeaderModel,
  type FilterHeaderOption,
  type FilterMenuConditionDraft,
  type FilterMenuConditionOperator,
  type FilterMenuConditionOperatorKey,
  type FilterMenuDraftInput,
  type FilterMenuDraftState,
} from "./filter-menu";

export type Direction = "up" | "down" | "left" | "right";

export type {
  FormulaAutocompleteResult,
  FormulaRef,
  FormulaReferenceEditState,
  FormulaSignatureHelpResult,
};

export type {
  FilterCellDisplayResolver,
  FilterColumnValueType,
  FilterHeaderColorOption,
  FilterHeaderColumnModel,
  FilterHeaderMenuModel,
  FilterHeaderModel,
  FilterHeaderOption,
  FilterMenuConditionDraft,
  FilterMenuConditionOperator,
  FilterMenuConditionOperatorKey,
  FilterMenuConditionRelation,
  FilterMenuDraftInput,
  FilterMenuDraftState,
  FilterMenuMode,
} from "./filter-menu";

export type { MergeSelectionMode };

export type FormulaSignatureOption = NonNullable<
  FormulaSignatureHelpResult["signature"]["parameters"][number]["options"]
>[number];

export interface FormulaSignatureOptionState {
  help: FormulaSignatureHelpResult;
  options: readonly FormulaSignatureOption[];
  activeIndex: number;
}

export interface FormulaRefTextSegment {
  text: string;
  color?: string;
}

export interface FormulaReferenceEditInput {
  value: string;
  label: string;
  selectionStart: number;
  selectionEnd: number;
  target: CellCoord;
  current: CellCoord;
  sheetId: string;
  activeState?: FormulaReferenceEditState | null;
  replaceNonFormulaValue?: boolean;
}

export interface FormulaReferenceEditOutput {
  value: string;
  cursor: number;
  referenceState: FormulaReferenceEditState;
}

interface SelectedCellFilterRequest {
  bounds: RectBounds;
  col: number;
  criterion: WorksheetFilterCriterion;
}

export interface SessionState {
  activeSheetId: string;
  selection: SelectionState;
  editingCell: CellCoord | null;
  editingSheetId: string | null;
  editValue: string;
  editCursorPos: number;
  formulaRefAnchor: CellCoord | null;
  formulaRefCurrent: CellCoord | null;
  formulaRefSheetId: string | null;
  formulaRefInsertPos: number;
  formulaRefLength: number;
  undoStack: HistoryEntry[];
  redoStack: HistoryEntry[];
  clipboard: SpreadsheetClipboard | null;
  clipboardMode: "copy" | "cut" | null;
  nextBorderColor: string;
  nextBorderWidth: number;
  nextBorderLineStyle: BorderLineStyle;
  editorSelectionStart: number;
  editorSelectionEnd: number;
}

export interface CellReadOptions {
  sheetId?: string;
  resolveMergeAnchor?: boolean;
  context?: CellReadContext;
  conditionalFormatCache?: ConditionalFormatEvaluationCache;
}

export interface CellReadContext {
  readonly conditionalFormatCache: ConditionalFormatEvaluationCache;
  readonly conditionalFormatOptions: ConditionalFormatEvaluationOptions;
}

export interface CellMergeState {
  anchor: CellCoord;
  isAnchor: boolean;
  isCovered: boolean;
  rowSpan: number;
  colSpan: number;
}

export interface CellReadModel {
  coord: CellCoord;
  anchor: CellCoord;
  bounds: RectBounds;
  cell: CellData | undefined;
  isAnchor: boolean;
  isCovered: boolean;
  isMerged: boolean;
  isActive: boolean;
  isSelected: boolean;
  isEditing: boolean;
}

export type SessionListener = () => void;

const DELTAS: Record<Direction, [number, number]> = {
  up: [-1, 0],
  down: [1, 0],
  left: [0, -1],
  right: [0, 1],
};

const SERIES_EPSILON = 1e-9;
const ALL_BORDER_SIDES: BorderSide[] = ["top", "right", "bottom", "left"];
const CLEAR_CELL_FORMAT: Partial<CellFormat> = {
  bold: undefined,
  italic: undefined,
  underline: undefined,
  strikethrough: undefined,
  fontFamily: undefined,
  fontSize: undefined,
  textColor: undefined,
  bgColor: undefined,
  align: undefined,
  verticalAlign: undefined,
  wrapStyle: undefined,
  displayFormat: undefined,
};

interface SelectedCellUnit {
  anchor: CellCoord;
  bounds: RectBounds;
}

type SeriesInputKind = "number" | TemporalInputKind;

interface ParsedSeriesInput {
  kind: SeriesInputKind;
  value: NumericValue;
}

interface FormulaValuePasteFallback {
  value: CellData["value"];
  source: Exclude<CellSource, { kind: "formula" }>;
}

function mod(value: number, size: number): number {
  return ((value % size) + size) % size;
}

function cellHasContent(cell: CellData | undefined): cell is CellData {
  return !!cell && (cell.input.trim() !== "" || cell.value !== null);
}

function areCellMergeStatesEqual(
  left: CellMergeState | undefined,
  right: CellMergeState,
): boolean {
  return !!left &&
    left.anchor.row === right.anchor.row &&
    left.anchor.col === right.anchor.col &&
    left.isAnchor === right.isAnchor &&
    left.isCovered === right.isCovered &&
    left.rowSpan === right.rowSpan &&
    left.colSpan === right.colSpan;
}

function getUsedBounds(
  sheet: Worksheet,
  config: { rows: number; cols: number },
): RectBounds | null {
  let minRow = Number.POSITIVE_INFINITY;
  let minCol = Number.POSITIVE_INFINITY;
  let maxRow = -1;
  let maxCol = -1;

  for (const [key, cell] of Object.entries(sheet.cells)) {
    if (!cellHasContent(cell)) continue;
    const coord = parseKey(key);
    if (
      coord.row < 0
      || coord.col < 0
      || coord.row >= config.rows
      || coord.col >= config.cols
    ) {
      continue;
    }

    minRow = Math.min(minRow, coord.row);
    minCol = Math.min(minCol, coord.col);
    maxRow = Math.max(maxRow, coord.row);
    maxCol = Math.max(maxCol, coord.col);
  }

  if (maxRow < 0 || maxCol < 0) return null;

  return {
    topLeft: { row: minRow, col: minCol },
    bottomRight: { row: maxRow, col: maxCol },
  };
}

function rowHasContent(
  sheet: Worksheet,
  row: number,
  startCol: number,
  endCol: number,
): boolean {
  for (let col = startCol; col <= endCol; col += 1) {
    if (cellHasContent(sheet.cells[cellKey(row, col)])) {
      return true;
    }
  }
  return false;
}

function columnHasContent(
  sheet: Worksheet,
  col: number,
  startRow: number,
  endRow: number,
): boolean {
  for (let row = startRow; row <= endRow; row += 1) {
    if (cellHasContent(sheet.cells[cellKey(row, col)])) {
      return true;
    }
  }
  return false;
}

function boundsHaveContent(sheet: Worksheet, bounds: RectBounds): boolean {
  for (let row = bounds.topLeft.row; row <= bounds.bottomRight.row; row += 1) {
    if (rowHasContent(sheet, row, bounds.topLeft.col, bounds.bottomRight.col)) {
      return true;
    }
  }
  return false;
}

function isBoundsContainedInRange(bounds: RectBounds, range: SelectionRange | RectBounds): boolean {
  const target = normalizeBounds(bounds);
  const container = normalizeBounds(range);
  return (
    target.topLeft.row >= container.topLeft.row
    && target.bottomRight.row <= container.bottomRight.row
    && target.topLeft.col >= container.topLeft.col
    && target.bottomRight.col <= container.bottomRight.col
  );
}

function isBoundsInSelection(bounds: RectBounds, selection: SelectionState): boolean {
  return selection.ranges.some((range) => isBoundsContainedInRange(bounds, range));
}

function formatCellRange(range: Pick<CellRange, "start" | "end">): string {
  const start = coordToLabel(range.start);
  const end = coordToLabel(range.end);
  return start === end ? start : `${start}:${end}`;
}

function normalizeCellRef(ref: string): string {
  return ref.trim().replace(/\$/g, "");
}

function isCoordInGrid(coord: CellCoord, config: { rows: number; cols: number }): boolean {
  return (
    coord.row >= 0
    && coord.col >= 0
    && coord.row < config.rows
    && coord.col < config.cols
  );
}

function parseCellRangePart(
  part: string,
  config: { rows: number; cols: number },
): SelectionRange | null {
  if (part.includes("!")) return null;

  const refs = part.split(":");
  if (refs.length > 2) return null;

  const start = labelToCoord(normalizeCellRef(refs[0] ?? ""));
  const end = labelToCoord(normalizeCellRef(refs[1] ?? refs[0] ?? ""));
  if (!start || !end) return null;
  if (!isCoordInGrid(start, config) || !isCoordInGrid(end, config)) return null;

  return { start, end };
}

function cellsForCellRange(range: Pick<CellRange, "start" | "end">): CellCoord[] {
  const cells: CellCoord[] = [];
  const startRow = Math.min(range.start.row, range.end.row);
  const endRow = Math.max(range.start.row, range.end.row);
  const startCol = Math.min(range.start.col, range.end.col);
  const endCol = Math.max(range.start.col, range.end.col);

  for (let row = startRow; row <= endRow; row += 1) {
    for (let col = startCol; col <= endCol; col += 1) {
      cells.push({ row, col });
    }
  }

  return cells;
}

function getCurrentRegionBounds(
  sheet: Worksheet,
  activeCell: CellCoord,
  config: { rows: number; cols: number },
): RectBounds | null {
  if (
    activeCell.row < 0
    || activeCell.col < 0
    || activeCell.row >= config.rows
    || activeCell.col >= config.cols
  ) {
    return null;
  }

  const bounds: RectBounds = {
    topLeft: { ...activeCell },
    bottomRight: { ...activeCell },
  };

  let changed = true;
  while (changed) {
    changed = false;

    while (
      bounds.topLeft.row > 0
      && rowHasContent(sheet, bounds.topLeft.row - 1, bounds.topLeft.col, bounds.bottomRight.col)
    ) {
      bounds.topLeft.row -= 1;
      changed = true;
    }

    while (
      bounds.bottomRight.row + 1 < config.rows
      && rowHasContent(sheet, bounds.bottomRight.row + 1, bounds.topLeft.col, bounds.bottomRight.col)
    ) {
      bounds.bottomRight.row += 1;
      changed = true;
    }

    while (
      bounds.topLeft.col > 0
      && columnHasContent(sheet, bounds.topLeft.col - 1, bounds.topLeft.row, bounds.bottomRight.row)
    ) {
      bounds.topLeft.col -= 1;
      changed = true;
    }

    while (
      bounds.bottomRight.col + 1 < config.cols
      && columnHasContent(sheet, bounds.bottomRight.col + 1, bounds.topLeft.row, bounds.bottomRight.row)
    ) {
      bounds.bottomRight.col += 1;
      changed = true;
    }
  }

  return boundsHaveContent(sheet, bounds) ? bounds : null;
}

function isFilterableBounds(bounds: RectBounds, activeCell: CellCoord): boolean {
  return (
    activeCell.row > bounds.topLeft.row
    && activeCell.row <= bounds.bottomRight.row
    && activeCell.col >= bounds.topLeft.col
    && activeCell.col <= bounds.bottomRight.col
  );
}

function getSelectedRangeFilterBounds(selection: SelectionState): RectBounds | null {
  if (selection.ranges.length !== 1) return null;

  const bounds = normalizeBounds(getSelectionBounds(selection));
  return bounds.topLeft.row < bounds.bottomRight.row ? bounds : null;
}

function getCreatableRangeFilterBounds(
  sheet: Worksheet,
  selection: SelectionState,
  config: { rows: number; cols: number },
): RectBounds | null {
  const selectedBounds = getSelectedRangeFilterBounds(selection);
  if (selectedBounds) {
    return selectedBounds;
  }

  if (selection.ranges.length !== 1) return null;

  const currentRegionBounds = getCurrentRegionBounds(sheet, selection.activeCell, config);
  if (!currentRegionBounds) return null;

  return currentRegionBounds.topLeft.row < currentRegionBounds.bottomRight.row
    ? currentRegionBounds
    : null;
}

function getSelectedCellFilterRequest(
  sheet: Worksheet,
  selection: SelectionState,
  config: { rows: number; cols: number },
): SelectedCellFilterRequest | null {
  const activeCell = selection.activeCell;
  const criterion = criterionForCell(sheet.cells[cellKey(activeCell.row, activeCell.col)]);
  if (selection.ranges.length === 1) {
    const selectedBounds = getSelectionBounds(selection);
    if (isFilterableBounds(selectedBounds, activeCell)) {
      return {
        bounds: selectedBounds,
        col: activeCell.col,
        criterion,
      };
    }
  }

  const existingFilterBounds = sheet.filters ? normalizeBounds(sheet.filters.range) : null;
  if (existingFilterBounds && isFilterableBounds(existingFilterBounds, activeCell)) {
    return {
      bounds: existingFilterBounds,
      col: activeCell.col,
      criterion,
    };
  }

  const currentRegionBounds = getCurrentRegionBounds(sheet, activeCell, config);
  if (currentRegionBounds && isFilterableBounds(currentRegionBounds, activeCell)) {
    return {
      bounds: currentRegionBounds,
      col: activeCell.col,
      criterion,
    };
  }

  const usedBounds = getUsedBounds(sheet, config);
  if (!usedBounds || !isFilterableBounds(usedBounds, activeCell)) {
    return null;
  }

  return {
    bounds: usedBounds,
    col: activeCell.col,
    criterion,
  };
}

function canCreateRangeFilterFromSelection(
  sheet: Worksheet | undefined,
  selection: SelectionState,
  config: { rows: number; cols: number },
): boolean {
  if (!sheet) return false;
  const bounds = getCreatableRangeFilterBounds(sheet, selection, config);
  if (!bounds) return false;

  const existingBounds = sheet.filters ? normalizeBounds(sheet.filters.range) : null;
  if (!existingBounds) return true;
  if (!areBoundsEqual(existingBounds, bounds)) return true;
  return Object.keys(sheet.filters?.criteria ?? {}).length > 0;
}

function sortFilterHeaderOptions(options: FilterHeaderOption[]): FilterHeaderOption[] {
  const collator = new Intl.Collator(undefined, {
    numeric: true,
    sensitivity: "base",
  });

  return [...options].sort((left, right) => {
    const leftBlank = left.criterion.type === "blank";
    const rightBlank = right.criterion.type === "blank";
    if (leftBlank !== rightBlank) {
      return leftBlank ? 1 : -1;
    }

    return collator.compare(left.label, right.label);
  });
}

function sortFilterHeaderColorOptions(options: FilterHeaderColorOption[]): FilterHeaderColorOption[] {
  return [...options].sort((left, right) => {
    if (left.target !== right.target) {
      return left.target === "bgColor" ? -1 : 1;
    }
    return left.color.localeCompare(right.color);
  });
}

function inferFilterTypeFromCriterion(
  criterion: WorksheetFilterCriterion | undefined,
): FilterColumnValueType | null {
  if (!criterion) return null;

  switch (criterion.type) {
    case "dateEquals":
    case "dateNotEquals":
    case "dateBefore":
    case "dateOnOrBefore":
    case "dateAfter":
    case "dateOnOrAfter":
      return "date";
    case "greaterThan":
    case "greaterThanOrEqual":
    case "lessThan":
    case "lessThanOrEqual":
      return "number";
    case "equals":
    case "notEquals":
      if (typeof criterion.value === "number") return "number";
      if (typeof criterion.value === "boolean") return "boolean";
      return "text";
    case "oneOf": {
      if (criterion.values.length === 0) return null;
      const valueKinds = new Set(criterion.values.map((value) => typeof value));
      if (valueKinds.size !== 1) return "text";
      if (valueKinds.has("number")) return "number";
      if (valueKinds.has("boolean")) return "boolean";
      return "text";
    }
    case "compound": {
      const childTypes = criterion.criteria
        .map((child) => inferFilterTypeFromCriterion(child))
        .filter((value): value is FilterColumnValueType => value !== null);
      if (childTypes.length === 0) return null;
      if (childTypes.every((type) => type === "date")) return "date";
      if (childTypes.every((type) => type === "number")) return "number";
      if (childTypes.every((type) => type === "boolean")) return "boolean";
      return "text";
    }
    case "blank":
    case "nonBlank":
    case "color":
      return null;
    case "beginsWith":
    case "notBeginsWith":
    case "endsWith":
    case "notEndsWith":
    case "contains":
    case "notContains":
      return "text";
  }
}

function isNumericCellValue(cell: CellData | undefined): boolean {
  const value = cell?.value ?? null;
  return typeof value === "number" || isNumericValue(value);
}

function isDateCell(cell: CellData | undefined): boolean {
  return (
    cell?.source?.kind === "temporal"
    && cell.source.temporalKind !== "time"
    && isNumericCellValue(cell)
  );
}

function inferFilterColumnValueTypeFromCells(
  sheet: Worksheet,
  bounds: RectBounds,
  col: number,
): FilterColumnValueType | null {
  let dateCount = 0;
  let numberCount = 0;
  let booleanCount = 0;
  let textCount = 0;

  for (let row = bounds.topLeft.row + 1; row <= bounds.bottomRight.row; row += 1) {
    const cell = sheet.cells[cellKey(row, col)];
    const value = cell?.value ?? null;
    if (value === null || value === "") continue;

    if (isDateCell(cell)) {
      dateCount += 1;
    } else if (typeof value === "boolean") {
      booleanCount += 1;
    } else if (isNumericCellValue(cell)) {
      numberCount += 1;
    } else {
      textCount += 1;
    }
  }

  if (dateCount > 0 && numberCount === 0 && booleanCount === 0 && textCount === 0) {
    return "date";
  }
  if (numberCount > 0 && dateCount === 0 && booleanCount === 0 && textCount === 0) {
    return "number";
  }
  if (booleanCount > 0 && dateCount === 0 && numberCount === 0 && textCount === 0) {
    return "boolean";
  }
  return null;
}

function inferFilterColumnValueType(
  sheet: Worksheet,
  bounds: RectBounds,
  col: number,
  options: FilterHeaderOption[],
  activeCriterion: WorksheetFilterCriterion | undefined,
): FilterColumnValueType {
  const cellType = inferFilterColumnValueTypeFromCells(sheet, bounds, col);
  if (cellType) return cellType;

  const criterionType = inferFilterTypeFromCriterion(activeCriterion);
  if (criterionType) return criterionType;

  let numberCount = 0;
  let booleanCount = 0;
  let textCount = 0;

  for (const option of options) {
    if (option.criterion.type !== "equals") continue;
    if (typeof option.criterion.value === "number") {
      numberCount += option.count;
    } else if (typeof option.criterion.value === "boolean") {
      booleanCount += option.count;
    } else {
      textCount += option.count;
    }
  }

  if (numberCount > 0 && textCount === 0 && booleanCount === 0) {
    return "number";
  }
  if (booleanCount > 0 && textCount === 0 && numberCount === 0) {
    return "boolean";
  }
  return "text";
}

function parseSeriesInput(
  input: string | undefined,
  numeric: NumericBackend,
  locale?: string,
  dateOrderPreference: DateOrderPreference = "browser",
  decimalSeparator = "",
  thousandsSeparator = "",
): ParsedSeriesInput | null {
  if (input === undefined) return null;
  const trimmed = input.trim();
  if (trimmed === "" || isFormulaInput(trimmed)) return null;

  const numericValue = parseNumericInputWithSeparators(trimmed, {
    locale,
    decimalSeparator,
    thousandsSeparator,
  });
  if (numericValue) {
    return {
      kind: "number",
      value: numericValue,
    };
  }

  const temporal = parseTemporalInput(trimmed, locale, dateOrderPreference);
  if (temporal) {
    return {
      kind: temporal.kind,
      value: numeric.fromNumber(temporal.serialNumber),
    };
  }

  return null;
}

function buildFormulaClipboardValueDisplay(
  srcCell: SpreadsheetClipboard["cells"][string],
  locale: string | undefined,
  dateOrderPreference: DateOrderPreference,
  decimalSeparator: string,
  thousandsSeparator: string,
  functionLanguage: string | undefined,
): { displayText: string; fallback: FormulaValuePasteFallback | null } {
  if (!srcCell) {
    return { displayText: "", fallback: null };
  }

  const rawValueText = srcCell.valueText ?? "";
  if (rawValueText === "") {
    return { displayText: "", fallback: null };
  }

  const numericDetails = parseNumericInputDetailsWithSeparators(rawValueText, {
    decimalSeparator: ".",
    thousandsSeparator: "",
  });
  if (numericDetails) {
    return {
      displayText: formatCellDisplayValue(
        {
          input: srcCell.input,
          value: numericDetails.value,
          format: cloneCellFormat(srcCell.format),
        },
        locale,
        dateOrderPreference,
        decimalSeparator,
        thousandsSeparator,
        functionLanguage,
      ),
      fallback: {
        value: numericDetails.value,
        source: {
          kind: "number",
          fractionDigits: numericDetails.fractionDigits,
          isPercent: numericDetails.isPercent,
        },
      },
    };
  }

  const booleanValue = resolveBooleanLiteral(rawValueText);
  if (booleanValue !== null) {
    return {
      displayText: formatCellDisplayValue(
        {
          input: srcCell.input,
          value: booleanValue,
          format: cloneCellFormat(srcCell.format),
        },
        locale,
        dateOrderPreference,
        decimalSeparator,
        thousandsSeparator,
        functionLanguage,
      ),
      fallback: {
        value: booleanValue,
        source: { kind: "boolean" },
      },
    };
  }

  return { displayText: rawValueText, fallback: null };
}

function isArithmeticSeries(
  values: NumericValue[],
  numeric: NumericBackend,
): boolean {
  if (values.length < 2) return false;
  const step = numeric.sub(values[1], values[0]);
  const stepNumber = numericToApproxNumber(step);
  for (let i = 2; i < values.length; i++) {
    const nextStep = numeric.sub(values[i], values[i - 1]);
    if (Math.abs(numericToApproxNumber(nextStep) - stepNumber) > SERIES_EPSILON) {
      return false;
    }
  }
  return true;
}

function formatSeriesValue(
  value: NumericValue,
  numeric: NumericBackend,
  kind: SeriesInputKind,
  locale?: string,
  dateOrderPreference: DateOrderPreference = "browser",
  decimalSeparator = "",
  thousandsSeparator = "",
): string {
  if (kind !== "number") {
    return formatTemporalInput(numericToApproxNumber(value), kind, locale, dateOrderPreference);
  }
  if (Math.abs(numericToApproxNumber(value)) < SERIES_EPSILON) {
    return formatNumericForDisplay(numeric.fromNumber(0), undefined, {
      locale,
      decimalSeparator,
      thousandsSeparator,
    });
  }
  return formatNumericForDisplay(value, undefined, {
    locale,
    decimalSeparator,
    thousandsSeparator,
  });
}

function intersectRectBounds(left: RectBounds, right: RectBounds): RectBounds | null {
  const top = Math.max(left.topLeft.row, right.topLeft.row);
  const bottom = Math.min(left.bottomRight.row, right.bottomRight.row);
  const leftCol = Math.max(left.topLeft.col, right.topLeft.col);
  const rightCol = Math.min(left.bottomRight.col, right.bottomRight.col);

  if (top > bottom || leftCol > rightCol) return null;
  return {
    topLeft: { row: top, col: leftCol },
    bottomRight: { row: bottom, col: rightCol },
  };
}

function offsetRange(range: SelectionRange, rowOffset: number, colOffset: number): SelectionRange {
  return {
    start: {
      row: range.start.row + rowOffset,
      col: range.start.col + colOffset,
    },
    end: {
      row: range.end.row + rowOffset,
      col: range.end.col + colOffset,
    },
  };
}

function boundsToSelectionRange(bounds: RectBounds, rowOffset = 0, colOffset = 0): SelectionRange {
  return {
    start: {
      row: bounds.topLeft.row + rowOffset,
      col: bounds.topLeft.col + colOffset,
    },
    end: {
      row: bounds.bottomRight.row + rowOffset,
      col: bounds.bottomRight.col + colOffset,
    },
  };
}

/**
 * Headless interaction session layered on top of the document engine.
 * Tracks selection, editing state, clipboard state, and history.
 */
export class SpreadsheetSession {
  private state: SessionState;
  private listeners = new Set<SessionListener>();
  private selectionFocus: CellCoord;

  /**
   * Creates a session bound to a spreadsheet engine instance.
   */
  constructor(private readonly engine: SpreadsheetEngine) {
    const initialSheetId = this.engine.getState().sheetOrder[0];
    this.state = {
      activeSheetId: initialSheetId,
      selection: createSelection({ row: 0, col: 0 }),
      editingCell: null,
      editingSheetId: null,
      editValue: "",
      editCursorPos: 0,
      formulaRefAnchor: null,
      formulaRefCurrent: null,
      formulaRefSheetId: null,
      formulaRefInsertPos: 0,
      formulaRefLength: 0,
      undoStack: [],
      redoStack: [],
      clipboard: null,
      clipboardMode: null,
      nextBorderColor: DEFAULT_BORDER_COLOR,
      nextBorderWidth: DEFAULT_BORDER_WIDTH,
      nextBorderLineStyle: DEFAULT_BORDER_LINE_STYLE,
      editorSelectionStart: 0,
      editorSelectionEnd: 0,
    };
    this.selectionFocus = { row: 0, col: 0 };

    this.engine.subscribe(() => this.syncWithEngine());
    this.syncWithEngine();
  }

  /**
   * Returns the current session state.
   */
  getState(): SessionState {
    return this.state;
  }

  /**
   * Returns the underlying document state from the engine.
   */
  getDocumentState(): SpreadsheetDocumentState {
    return this.engine.getState();
  }

  /**
   * Returns the MIME type used for msheet rich clipboard payloads.
   */
  getClipboardMimeType(): string {
    return SPREADSHEET_CLIPBOARD_MIME;
  }

  /**
   * Formats a cell value with the same plain-text rules used by clipboard export.
   */
  formatCellValueForClipboard(value: CellValue): string {
    return cellValueToClipboardText(value);
  }

  /**
   * Returns the active selection label used by the formula bar name box.
   */
  getSelectionLabel(): string {
    if (this.state.selection.ranges.length !== 1) {
      return coordToLabel(this.state.selection.activeCell);
    }

    const bounds = getSelectionBounds(this.state.selection);
    const start = coordToLabel(bounds.topLeft);
    const end = coordToLabel(bounds.bottomRight);
    return start === end ? start : `${start}:${end}`;
  }

  /**
   * Returns the name-box display label, preferring a named range that matches the selection.
   */
  getSelectionNameBoxLabel(): string {
    if (this.state.selection.ranges.length !== 1) {
      return this.getSelectionLabel();
    }

    const document = this.engine.getState();
    const bounds = getSelectionBounds(this.state.selection);
    const namedRange = findNamedRangeForBounds(
      document.namedRanges,
      this.state.activeSheetId,
      bounds.topLeft,
      bounds.bottomRight,
    );

    return namedRange?.name ?? this.getSelectionLabel();
  }

  /**
   * Returns the formula argument separator for the current spreadsheet dialect.
   */
  getFormulaArgumentSeparator(): string {
    const settings = this.engine.getSettings();
    return resolveFormulaDialect({
      locale: this.engine.getLocale(),
      functionLanguage: settings.functionLanguage,
      decimalSeparator: settings.decimalSeparator,
    }).argumentSeparator;
  }

  /**
   * Formats conditional-format apply ranges using the current spreadsheet address notation.
   */
  formatConditionalFormatRanges(
    ranges: Array<Pick<CellRange, "start" | "end">>,
    separator: string = this.getFormulaArgumentSeparator(),
  ): string {
    return ranges.map(formatCellRange).join(`${separator} `);
  }

  /**
   * Parses conditional-format apply range text into selection ranges.
   */
  parseConditionalFormatRangeText(
    text: string,
    separator: string = this.getFormulaArgumentSeparator(),
  ): SelectionRange[] | null {
    const parts = text.split(separator).map((part) => part.trim());
    if (parts.length === 0 || parts.some((part) => part.length === 0)) return null;

    const ranges: SelectionRange[] = [];
    const { rows, cols } = this.engine.getState().config;
    for (const part of parts) {
      const range = parseCellRangePart(part, { rows, cols });
      if (!range) return null;
      ranges.push(range);
    }
    return ranges;
  }

  /**
   * Returns whether any conditional-format rule intersects the provided ranges.
   */
  conditionalFormatRulesIntersectRanges(
    rules: ConditionalFormatRule[],
    ranges: SelectionRange[],
  ): boolean {
    if (rules.length === 0 || ranges.length === 0) return false;

    const bounds = ranges.map((range) => normalizeBounds(range));
    return rules.some((rule) => (
      rule.ranges.some((range) => {
        const ruleBounds = normalizeBounds(range);
        return bounds.some((selectionBounds) => doBoundsIntersect(ruleBounds, selectionBounds));
      })
    ));
  }

  /**
   * Formats selected ranges as formula reference text for conditional-format formula inputs.
   */
  formatConditionalFormulaReferenceRanges(
    ranges: Array<Pick<CellRange, "start" | "end">>,
    refSheetId: string,
    separator: string = this.getFormulaArgumentSeparator(),
    editingSheetId: string | null = this.state.activeSheetId,
  ): string {
    const document = this.engine.getState();
    const context = {
      sheets: document.sheets,
      namedRanges: document.namedRanges,
      editingSheetId,
    };

    return ranges.map((range) => (
      range.start.row === range.end.row && range.start.col === range.end.col
        ? buildFormulaReferenceLabel(range.start, refSheetId, context)
        : buildFormulaRangeReferenceLabel(range.start, range.end, refSheetId, context)
    )).join(`${separator} `);
  }

  /**
   * Builds formula-reference highlight ranges for conditional-format apply range input.
   */
  getConditionalFormatRangeHighlightRefs(ranges: SelectionRange[] | null): FormulaRef[] {
    if (!ranges) return [];

    return ranges.map((range, index) => ({
      start: 0,
      end: 0,
      label: formatCellRange(range),
      color: REF_COLORS[index % REF_COLORS.length],
      cells: cellsForCellRange(range),
    }));
  }

  /**
   * Builds formula-reference highlight ranges for a conditional-format formula input.
   */
  getConditionalFormulaHighlightRefs(input: string): FormulaRef[] {
    const expression = getFormulaExpression(input);
    if (expression === null) return [];

    const document = this.engine.getState();
    const settings = this.engine.getSettings();
    return extractFormulaRefs(expression, {
      locale: this.engine.getLocale(),
      decimalSeparator: settings.decimalSeparator,
      resolveDefinedName(name) {
        const namedRange = document.namedRanges[normalizeNamedRangeKey(name)];
        if (!namedRange) return undefined;

        const sheet = document.sheets[namedRange.sheetId];
        if (!sheet) return undefined;

        return {
          cells: cellsForCellRange(namedRange),
          sheet: sheet.name,
        };
      },
    });
  }

  /**
   * Returns whether a conditional-format operand is being edited as a formula.
   */
  isConditionalFormulaOperandInput(value: string): boolean {
    return isFormulaReferenceInput(value);
  }

  /**
   * Normalizes a conditional-format formula input to canonical persisted form.
   */
  normalizeConditionalFormulaInputForUi(value: string): string | null {
    const formula = value.trim();
    if (["", "=", "+"].includes(formula)) return null;

    const canonical = canonicalizeFormulaInput(
      formula.startsWith("=") || formula.startsWith("+") ? formula : `=${formula}`,
      this.getFormulaDialectFunctionOptions(),
    );
    return normalizeConditionalFormatFormulaInput(canonical, {
      functionRegistry: this.engine.getFormulaFunctionRegistry(),
    });
  }

  /**
   * Returns whether a conditional-format operand is a valid formula input.
   */
  isValidConditionalFormulaOperandInput(value: string): boolean {
    return this.isConditionalFormulaOperandInput(value)
      && this.normalizeConditionalFormulaInputForUi(value) !== null;
  }

  /**
   * Localizes a canonical conditional-format formula for UI display.
   */
  localizeConditionalFormulaForUi(formula: string): string {
    return localizeFormulaInput(formula, this.getFormulaDialectFunctionOptions());
  }

  /**
   * Keeps formula reference insertion out of app UI code for conditional-format inputs.
   */
  startConditionalFormulaReferenceEdit(
    input: FormulaReferenceEditInput,
  ): FormulaReferenceEditOutput {
    const selection = normalizeFormulaReferenceSelection(input.value, {
      start: input.selectionStart,
      end: input.selectionEnd,
    });
    const edit = startFormulaReferenceEdit({
      value: input.value,
      label: input.label,
      selectionStart: selection.start,
      selectionEnd: selection.end,
      target: input.target,
      current: input.current,
      sheetId: input.sheetId,
      activeState: input.activeState,
      ensureFormulaPrefix: true,
      replaceNonFormulaValue: input.replaceNonFormulaValue,
    });

    return {
      value: edit.value,
      cursor: edit.cursor,
      referenceState: edit.referenceState,
    };
  }

  /**
   * Returns the value shown in the formula bar for the current edit or active cell.
   */
  getFormulaBarDisplayValue(): string {
    if (this.state.editingCell) {
      return this.state.editValue;
    }

    const { activeCell } = this.state.selection;
    const cell = this.engine.getCellData(
      this.state.activeSheetId,
      activeCell.row,
      activeCell.col,
    );

    if (cell?.input === "") {
      return this.formatCellValueForClipboard(cell.value);
    }

    const settings = this.engine.getSettings();
    return getLocalizedCellEditorInput(
      cell,
      this.engine.getLocale(),
      settings.dateOrderPreference,
      settings.decimalSeparator,
      settings.functionLanguage,
      this.engine.getFormulaFunctionRegistry(),
    );
  }

  /**
   * Creates a reusable read context for batched cell reads.
   */
  createCellReadContext(): CellReadContext {
    const conditionalFormatCache = createConditionalFormatEvaluationCache();
    return {
      conditionalFormatCache,
      conditionalFormatOptions: this.getConditionalFormatEvaluationOptions(conditionalFormatCache),
    };
  }

  /**
   * Returns a defensive copy of the active cell coordinate.
   */
  getActiveCell(): CellCoord {
    return { ...this.state.selection.activeCell };
  }

  /**
   * Returns the active cell coordinate formatted as an A1-style label.
   */
  getActiveCellLabel(): string {
    return coordToLabel(this.state.selection.activeCell);
  }

  /**
   * Returns the stored cell data at the active cell coordinate.
   */
  getActiveCellData(): CellData | undefined {
    const { row, col } = this.state.selection.activeCell;
    return this.getStoredCellData(row, col);
  }

  /**
   * Returns the stored cell data for an active-sheet coordinate.
   */
  getStoredCellData(
    row: number,
    col: number,
    sheetId: string = this.state.activeSheetId,
  ): CellData | undefined {
    return this.engine.getCellData(sheetId, row, col);
  }

  /**
   * Returns effective cell data after merge-anchor resolution and conditional formats.
   */
  getEffectiveCellData(
    row: number,
    col: number,
    options: CellReadOptions = {},
  ): CellData | undefined {
    const sheetId = options.sheetId ?? this.state.activeSheetId;
    const sheet = this.engine.getSheet(sheetId);
    const coord = options.resolveMergeAnchor === false
      ? { row, col }
      : this.getCellMergeState(row, col, sheetId).anchor;

    return resolveEffectiveCellData(
      sheet,
      coord,
      options.context?.conditionalFormatOptions
        ?? this.getConditionalFormatEvaluationOptions(options.conditionalFormatCache),
    );
  }

  /**
   * Returns a stable, defensive effective-cell copy for render selectors.
   */
  getStableEffectiveCellData(
    row: number,
    col: number,
    previous?: CellData,
    options: CellReadOptions = {},
  ): CellData | undefined {
    return getStableCellData(previous, this.getEffectiveCellData(row, col, options));
  }

  /**
   * Returns a merge-aware, session-aware read model for a cell coordinate.
   */
  getCellReadModel(
    row: number,
    col: number,
    options: CellReadOptions = {},
  ): CellReadModel {
    const sheetId = options.sheetId ?? this.state.activeSheetId;
    const mergeInfo = this.engine.getMergeInfo(sheetId, { row, col });
    const bounds = mergeInfo
      ? normalizeBounds(mergeInfo.region)
      : {
          topLeft: { row, col },
          bottomRight: { row, col },
        };
    const rowSpan = bounds.bottomRight.row - bounds.topLeft.row + 1;
    const colSpan = bounds.bottomRight.col - bounds.topLeft.col + 1;
    const mergeAnchor = mergeInfo?.anchor ?? { row, col };
    const anchor = options.resolveMergeAnchor === false
      ? { row, col }
      : mergeAnchor;
    const cell = this.getEffectiveCellData(anchor.row, anchor.col, {
      ...options,
      sheetId,
      resolveMergeAnchor: false,
    });
    const isActive =
      sheetId === this.state.activeSheetId &&
      this.state.selection.activeCell.row === anchor.row &&
      this.state.selection.activeCell.col === anchor.col;
    const isEditing =
      this.state.editingSheetId === sheetId &&
      this.state.editingCell?.row === anchor.row &&
      this.state.editingCell?.col === anchor.col;
    const isSelected =
      sheetId === this.state.activeSheetId &&
      isBoundsInSelection(bounds, this.state.selection);

    return {
      coord: { row, col },
      anchor,
      bounds,
      cell,
      isAnchor: mergeInfo?.isAnchor ?? true,
      isCovered: mergeInfo ? !mergeInfo.isAnchor : false,
      isMerged: rowSpan > 1 || colSpan > 1,
      isActive,
      isSelected,
      isEditing,
    };
  }

  /**
   * Returns non-covered cell read models for a bounds range, expanded for merges.
   */
  getCellReadModels(
    bounds: RectBounds,
    options: CellReadOptions = {},
  ): CellReadModel[] {
    const sheetId = options.sheetId ?? this.state.activeSheetId;
    const sheet = this.engine.getSheet(sheetId);
    if (!sheet) return [];

    const renderBounds = expandBoundsToMergedRegions(sheet, normalizeBounds(bounds));
    const cells: CellReadModel[] = [];

    for (let row = renderBounds.topLeft.row; row <= renderBounds.bottomRight.row; row += 1) {
      for (let col = renderBounds.topLeft.col; col <= renderBounds.bottomRight.col; col += 1) {
        const model = this.getCellReadModel(row, col, {
          ...options,
          sheetId,
          resolveMergeAnchor: true,
        });
        if (model.isCovered) continue;
        cells.push(model);
      }
    }

    return cells;
  }

  /**
   * Returns the normalized bounds spanning the current selection.
   */
  getSelectionBounds(): RectBounds {
    return normalizeBounds(getSelectionBounds(this.state.selection));
  }

  /**
   * Returns whether the active session selection has exactly one range.
   */
  hasSingleSelectionRange(): boolean {
    return this.state.selection.ranges.length === 1;
  }

  /**
   * Returns whether a coordinate is the session active cell.
   */
  isActiveCell(row: number, col: number): boolean {
    return this.state.selection.activeCell.row === row && this.state.selection.activeCell.col === col;
  }

  /**
   * Returns the merge bounds for a coordinate, or the single-cell bounds when unmerged.
   */
  getCellMergeBounds(
    row: number,
    col: number,
    sheetId: string = this.state.activeSheetId,
  ): RectBounds {
    return getMergeBounds(this.engine.getSheet(sheetId), { row, col });
  }

  /**
   * Returns the render-facing merge state for a coordinate.
   */
  getCellMergeState(
    row: number,
    col: number,
    sheetId: string = this.state.activeSheetId,
  ): CellMergeState {
    const info = this.engine.getMergeInfo(sheetId, { row, col });
    if (!info) {
      return {
        anchor: { row, col },
        isAnchor: true,
        isCovered: false,
        rowSpan: 1,
        colSpan: 1,
      };
    }

    const bounds = normalizeBounds(info.region);
    return {
      anchor: { ...info.anchor },
      isAnchor: info.isAnchor,
      isCovered: !info.isAnchor,
      rowSpan: bounds.bottomRight.row - bounds.topLeft.row + 1,
      colSpan: bounds.bottomRight.col - bounds.topLeft.col + 1,
    };
  }

  /**
   * Returns a stable merge-state object when the merge geometry has not changed.
   */
  getStableCellMergeState(
    row: number,
    col: number,
    previous?: CellMergeState,
    sheetId: string = this.state.activeSheetId,
  ): CellMergeState {
    const next = this.getCellMergeState(row, col, sheetId);
    if (previous && areCellMergeStatesEqual(previous, next)) return previous;
    return next;
  }

  /**
   * Returns whether a coordinate's merge-aware bounds are inside the current selection.
   */
  isCellSelected(row: number, col: number): boolean {
    return isBoundsInSelection(
      this.getCellMergeBounds(row, col),
      this.state.selection,
    );
  }

  /**
   * Returns whether the current selection can be merged in the requested mode.
   */
  canMergeSelection(mode: MergeSelectionMode = "all"): boolean {
    if (!this.hasSingleSelectionRange()) return false;

    const result = this.engine.canMergeRange(
      this.state.activeSheetId,
      this.getSelectionBounds(),
      mode,
    );
    return result.ok && result.changed !== false;
  }

  /**
   * Returns whether the current single-range selection touches any merged region.
   */
  hasMergeInSelection(): boolean {
    if (!this.hasSingleSelectionRange()) return false;
    return this.engine.hasMergeInRange(
      this.state.activeSheetId,
      this.getSelectionBounds(),
    );
  }

  /**
   * Returns whether the current selection contains any explicit border edges.
   */
  hasBorderInSelection(): boolean {
    const sheet = this.engine.getSheet(this.state.activeSheetId);
    return hasBorderEdgesInBounds(sheet?.borderEdges, this.getSelectionBounds());
  }

  /**
   * Builds an autofill preview plan from the current selection to a target cell.
   */
  getAutofillPlan(target: CellCoord): AutofillPlan | null {
    return resolveAutofillPlan(this.state.selection, target);
  }

  /**
   * Registers a listener that fires when session state changes.
   */
  subscribe(listener: SessionListener): () => void {
    this.listeners.add(listener);
    return () => this.listeners.delete(listener);
  }

  private notify(): void {
    for (const listener of this.listeners) listener();
  }

  private set(partial: Partial<SessionState>): void {
    const next = { ...this.state, ...partial };
    if (shallowEqualSessionState(next, this.state)) return;
    this.state = next;
    this.notify();
  }

  private getHistoryState(): HistoryState {
    return {
      undoStack: this.state.undoStack,
      redoStack: this.state.redoStack,
    };
  }

  private getFormulaDialectFunctionOptions() {
    const settings = this.engine.getSettings();
    return {
      locale: this.engine.getLocale(),
      functionLanguage: settings.functionLanguage,
      decimalSeparator: settings.decimalSeparator,
      functionRegistry: this.engine.getFormulaFunctionRegistry(),
    };
  }

  private getConditionalFormatEvaluationOptions(
    cache?: ConditionalFormatEvaluationCache,
  ): ConditionalFormatEvaluationOptions {
    const document = this.engine.getState();
    const settings = this.engine.getSettings();
    return {
      sheets: document.sheets,
      sheetOrder: document.sheetOrder,
      namedRanges: document.namedRanges,
      locale: this.engine.getLocale(),
      dateOrderPreference: settings.dateOrderPreference,
      decimalSeparator: settings.decimalSeparator,
      thousandsSeparator: settings.thousandsSeparator,
      functionRegistry: this.engine.getFormulaFunctionRegistry(),
      ...(cache ? { cache } : {}),
    };
  }

  private setHistoryState(partial: Partial<HistoryState>): void {
    this.set(partial);
  }

  private withDocumentHistory(action: () => void): void {
    withHistory(
      () => this.engine.createDocumentSnapshot(),
      () => this.getHistoryState(),
      (history) => this.setHistoryState(history),
      action,
    );
  }

  private getSelectedCellUnits(): SelectedCellUnit[] {
    const sheet = this.engine.getSheet(this.state.activeSheetId);
    if (!sheet) return [];

    const units = new Map<string, SelectedCellUnit>();
    for (const coord of iterateSelection(this.state.selection)) {
      const anchor = this.resolveCoord(coord);
      const key = cellKey(anchor.row, anchor.col);
      if (units.has(key)) continue;
      units.set(key, {
        anchor,
        bounds: getMergeBounds(sheet, anchor),
      });
    }

    return [...units.values()];
  }

  private setSelectionFocus(
    coord: CellCoord,
    sheetId: string = this.state.activeSheetId,
  ): CellCoord {
    const resolved = this.resolveVisibleCoord(coord, sheetId);
    this.selectionFocus = resolved;
    return resolved;
  }

  private syncWithEngine(): void {
    const document = this.engine.getState();
    const nextActiveSheetId =
      document.sheets[this.state.activeSheetId]
        ? this.state.activeSheetId
        : document.sheetOrder[0];

    const editingSheetMissing =
      this.state.editingSheetId !== null &&
      !document.sheets[this.state.editingSheetId];

    if (editingSheetMissing) {
      this.setSelectionFocus({ row: 0, col: 0 }, nextActiveSheetId);
      this.set({
        activeSheetId: nextActiveSheetId,
        selection: this.buildSelectionState(
          { row: 0, col: 0 },
          { row: 0, col: 0 },
          nextActiveSheetId,
        ),
        editingCell: null,
        editingSheetId: null,
        editValue: "",
        editCursorPos: 0,
        formulaRefAnchor: null,
        formulaRefCurrent: null,
        formulaRefSheetId: null,
        formulaRefInsertPos: 0,
        formulaRefLength: 0,
        editorSelectionStart: 0,
        editorSelectionEnd: 0,
      });
      return;
    }

    if (nextActiveSheetId !== this.state.activeSheetId) {
      this.setSelectionFocus({ row: 0, col: 0 }, nextActiveSheetId);
      this.set({
        activeSheetId: nextActiveSheetId,
        selection: this.buildSelectionState(
          { row: 0, col: 0 },
          { row: 0, col: 0 },
          nextActiveSheetId,
        ),
      });
      return;
    }

    if (!this.state.editingCell) {
      const visibleActiveCell = this.resolveVisibleCoord(
        this.state.selection.activeCell,
        nextActiveSheetId,
      );
      const selectionChanged =
        visibleActiveCell.row !== this.state.selection.activeCell.row
        || visibleActiveCell.col !== this.state.selection.activeCell.col;
      if (
        selectionChanged ||
        this.state.editorSelectionStart !== 0 ||
        this.state.editorSelectionEnd !== 0
      ) {
        if (selectionChanged) {
          this.setSelectionFocus(visibleActiveCell, nextActiveSheetId);
        }
        this.set({
          ...(selectionChanged
            ? {
                selection: {
                  ...this.state.selection,
                  activeCell: visibleActiveCell,
                },
              }
            : {}),
          editorSelectionStart: 0,
          editorSelectionEnd: 0,
        });
      }
      return;
    }

    const length = this.state.editValue.length;
    let { editorSelectionStart, editorSelectionEnd, editCursorPos } = this.state;
    editorSelectionStart = Math.min(editorSelectionStart, length);
    editorSelectionEnd = Math.min(editorSelectionEnd, length);
    editCursorPos = Math.min(editCursorPos, length);

    if (editCursorPos !== editorSelectionEnd) {
      editorSelectionStart = editCursorPos;
      editorSelectionEnd = editCursorPos;
    }

    this.set({ editorSelectionStart, editorSelectionEnd, editCursorPos });
  }

  private clampSelection(start: number, end: number): { start: number; end: number } {
    const length = this.state.editValue.length;
    const min = Math.max(0, Math.min(start, end, length));
    const max = Math.max(0, Math.min(Math.max(start, end), length));
    return { start: min, end: max };
  }

  private setEditorSelectionState(start: number, end: number): void {
    const next = this.clampSelection(start, end);
    this.set({
      editorSelectionStart: next.start,
      editorSelectionEnd: next.end,
      editCursorPos: next.end,
    });
  }

  private resetFormulaRefState(): Pick<
    SessionState,
    | "formulaRefAnchor"
    | "formulaRefCurrent"
    | "formulaRefSheetId"
    | "formulaRefInsertPos"
    | "formulaRefLength"
  > {
    return this.toRuntimeFormulaRefState(createInactiveFormulaReferenceEditState());
  }

  private getFormulaReferenceEditState(): FormulaReferenceEditState {
    return {
      anchor: this.state.formulaRefAnchor ? { ...this.state.formulaRefAnchor } : null,
      current: this.state.formulaRefCurrent ? { ...this.state.formulaRefCurrent } : null,
      sheetId: this.state.formulaRefSheetId,
      refStart: this.state.formulaRefInsertPos,
      refLength: this.state.formulaRefLength,
    };
  }

  private toRuntimeFormulaRefState(state: FormulaReferenceEditState): Pick<
    SessionState,
    | "formulaRefAnchor"
    | "formulaRefCurrent"
    | "formulaRefSheetId"
    | "formulaRefInsertPos"
    | "formulaRefLength"
  > {
    return {
      formulaRefAnchor: state.anchor ? { ...state.anchor } : null,
      formulaRefCurrent: state.current ? { ...state.current } : null,
      formulaRefSheetId: state.sheetId,
      formulaRefInsertPos: state.refStart,
      formulaRefLength: state.refLength,
    };
  }

  private resetEditingState(activeSheetId: string): Partial<SessionState> {
    return {
      activeSheetId,
      editingCell: null,
      editingSheetId: null,
      editValue: "",
      editCursorPos: 0,
      ...this.resetFormulaRefState(),
      editorSelectionStart: 0,
      editorSelectionEnd: 0,
    };
  }

  private makeRefLabel(coord: CellCoord, refSheetId: string): string {
    const document = this.engine.getState();
    return buildFormulaReferenceLabel(coord, refSheetId, {
      sheets: document.sheets,
      namedRanges: document.namedRanges,
      editingSheetId: this.state.editingSheetId,
    });
  }

  private makeRangeLabel(anchor: CellCoord, end: CellCoord, refSheetId: string): string {
    const document = this.engine.getState();
    return buildFormulaRangeReferenceLabel(anchor, end, refSheetId, {
      sheets: document.sheets,
      namedRanges: document.namedRanges,
      editingSheetId: this.state.editingSheetId,
    });
  }

  private moveActiveCellTo(coord: CellCoord): void {
    this.setActiveCell(coord);
  }

  private resolveCoord(coord: CellCoord, sheetId: string = this.state.activeSheetId): CellCoord {
    return this.engine.getResolvedCoord(sheetId, coord);
  }

  private buildSelectionState(
    anchor: CellCoord,
    extent: CellCoord,
    sheetId: string = this.state.activeSheetId,
  ) {
    const { activeCell, range } = this.buildSelectionRange(anchor, extent, sheetId);
    return {
      activeCell,
      ranges: [range],
    };
  }

  private isWholeAxisSelection(
    anchor: CellCoord,
    extent: CellCoord,
  ): boolean {
    const requested = normalizeBounds({ start: anchor, end: extent });
    const { rows, cols } = this.engine.getState().config;
    const spansAllRows =
      requested.topLeft.row === 0 && requested.bottomRight.row === rows - 1;
    const spansAllCols =
      requested.topLeft.col === 0 && requested.bottomRight.col === cols - 1;
    return spansAllRows || spansAllCols;
  }

  private buildSelectionRange(
    anchor: CellCoord,
    extent: CellCoord,
    sheetId: string = this.state.activeSheetId,
  ): {
    activeCell: CellCoord;
    range: SelectionRange;
  } {
    if (this.isWholeAxisSelection(anchor, extent)) {
      return {
        activeCell: this.resolveVisibleCoord(anchor, sheetId),
        range: {
          start: { ...anchor },
          end: { ...extent },
        },
      };
    }

    const resolvedAnchor = this.resolveVisibleCoord(anchor, sheetId);
    const resolvedExtent = this.resolveVisibleCoord(extent, sheetId);
    const expanded = this.engine.getExpandedBounds(
      sheetId,
      normalizeBounds({ start: resolvedAnchor, end: resolvedExtent }),
    );

    const end = {
      row:
        resolvedExtent.row >= resolvedAnchor.row
          ? expanded.bottomRight.row
          : expanded.topLeft.row,
      col:
        resolvedExtent.col >= resolvedAnchor.col
          ? expanded.bottomRight.col
          : expanded.topLeft.col,
    };

    return {
      activeCell: resolvedAnchor,
      range: { start: resolvedAnchor, end },
    };
  }

  private rangesEqual(a: SelectionRange, b: SelectionRange): boolean {
    return (
      a.start.row === b.start.row &&
      a.start.col === b.start.col &&
      a.end.row === b.end.row &&
      a.end.col === b.end.col
    );
  }

  private getWholeRowSelectionBounds(): RectBounds | null {
    if (this.state.selection.ranges.length !== 1) return null;

    const bounds = normalizeBounds(this.state.selection.ranges[0]);
    const { cols } = this.engine.getState().config;
    return bounds.topLeft.col === 0 && bounds.bottomRight.col === cols - 1
      ? bounds
      : null;
  }

  private getWholeColumnSelectionBounds(): RectBounds | null {
    if (this.state.selection.ranges.length !== 1) return null;

    const bounds = normalizeBounds(this.state.selection.ranges[0]);
    const { rows } = this.engine.getState().config;
    return bounds.topLeft.row === 0 && bounds.bottomRight.row === rows - 1
      ? bounds
      : null;
  }

  private getHiddenAxisMap(
    axis: "row" | "column",
    sheetId: string = this.state.activeSheetId,
    mode: "effective" | "manual" = "effective",
  ): Record<number, boolean> {
    const sheet = this.engine.getSheet(sheetId);
    if (axis === "row" && mode === "effective") {
      return this.engine.getEffectiveHiddenRows(sheetId);
    }

    return axis === "row"
      ? (sheet?.hiddenRows ?? {})
      : (sheet?.hiddenColumns ?? {});
  }

  private findNearestVisibleAxisIndex(
    axis: "row" | "column",
    index: number,
    sheetId: string = this.state.activeSheetId,
  ): number {
    const { rows, cols } = this.engine.getState().config;
    const limit = axis === "row" ? rows : cols;
    const hiddenMap = this.getHiddenAxisMap(axis, sheetId);
    const clamped = Math.max(0, Math.min(index, limit - 1));

    if (!hiddenMap[clamped]) {
      return clamped;
    }

    for (let forward = clamped + 1; forward < limit; forward += 1) {
      if (!hiddenMap[forward]) {
        return forward;
      }
    }

    for (let backward = clamped - 1; backward >= 0; backward -= 1) {
      if (!hiddenMap[backward]) {
        return backward;
      }
    }

    return clamped;
  }

  private findVisibleAxisIndexInDirection(
    axis: "row" | "column",
    startIndex: number,
    direction: -1 | 1,
    sheetId: string = this.state.activeSheetId,
  ): number | null {
    const { rows, cols } = this.engine.getState().config;
    const limit = axis === "row" ? rows : cols;
    const hiddenMap = this.getHiddenAxisMap(axis, sheetId);

    for (
      let index = startIndex;
      index >= 0 && index < limit;
      index += direction
    ) {
      if (!hiddenMap[index]) {
        return index;
      }
    }

    return null;
  }

  private resolveVisibleCoord(
    coord: CellCoord,
    sheetId: string = this.state.activeSheetId,
  ): CellCoord {
    const resolved = this.resolveCoord(coord, sheetId);
    return this.resolveCoord({
      row: this.findNearestVisibleAxisIndex("row", resolved.row, sheetId),
      col: this.findNearestVisibleAxisIndex("column", resolved.col, sheetId),
    }, sheetId);
  }

  private getAdjacentHiddenSegments(
    axis: "row" | "column",
    start: number,
    end: number,
    sheetId: string = this.state.activeSheetId,
    mode: "effective" | "manual" = "effective",
  ): Array<{ start: number; count: number }> {
    const { rows, cols } = this.engine.getState().config;
    const limit = axis === "row" ? rows : cols;
    const hiddenMap = this.getHiddenAxisMap(axis, sheetId, mode);
    const segments: Array<{ start: number; count: number }> = [];

    let beforeStart = start - 1;
    if (beforeStart >= 0 && hiddenMap[beforeStart]) {
      while (beforeStart >= 0 && hiddenMap[beforeStart]) {
        beforeStart -= 1;
      }
      segments.push({
        start: beforeStart + 1,
        count: start - beforeStart - 1,
      });
    }

    let afterEnd = end + 1;
    if (afterEnd < limit && hiddenMap[afterEnd]) {
      while (afterEnd < limit && hiddenMap[afterEnd]) {
        afterEnd += 1;
      }
      segments.push({
        start: end + 1,
        count: afterEnd - end - 1,
      });
    }

    return segments;
  }

  private getContainingSelectionBounds(bounds: RectBounds): RectBounds {
    for (let index = this.state.selection.ranges.length - 1; index >= 0; index--) {
      const rangeBounds = normalizeBounds(this.state.selection.ranges[index]);
      const containsBounds =
        bounds.topLeft.row >= rangeBounds.topLeft.row &&
        bounds.bottomRight.row <= rangeBounds.bottomRight.row &&
        bounds.topLeft.col >= rangeBounds.topLeft.col &&
        bounds.bottomRight.col <= rangeBounds.bottomRight.col;
      if (containsBounds) {
        return rangeBounds;
      }
    }

    return normalizeBounds(getSelectionBounds(this.state.selection));
  }

  private isCoordWithinBounds(coord: CellCoord, bounds: RectBounds): boolean {
    return (
      coord.row >= bounds.topLeft.row
      && coord.row <= bounds.bottomRight.row
      && coord.col >= bounds.topLeft.col
      && coord.col <= bounds.bottomRight.col
    );
  }

  private getBorderClearPatchesForBounds(
    sheet: Worksheet | undefined,
    bounds: RectBounds,
  ): Array<{ key: string; owner: BorderEdgeOwner; style: null }> {
    if (!sheet) return [];

    const patches: Array<{ key: string; owner: BorderEdgeOwner; style: null }> = [];
    for (const [key, edgeState] of Object.entries(sheet.borderEdges)) {
      if (!isBorderEdgeKeyInBounds(key, bounds)) continue;
      const edge = parseBorderEdgeKey(key);
      if (!edge) continue;
      const normalized = normalizeBorderEdge(edgeState);

      for (const owner of ["start", "end"] as const) {
        const contribution = owner === "start" ? normalized.start : normalized.end;
        if (!contribution) continue;
        const ownerCell = getOwnerCellForBorderEdge(edge, owner);
        if (!ownerCell || !this.isCoordWithinBounds(ownerCell, bounds)) continue;
        patches.push({ key, owner, style: null });
      }
    }

    return patches;
  }

  private getClipboardBorderPatches(
    borderEdges: NonNullable<SpreadsheetClipboard["borderEdges"]> | undefined,
    rowOffset: number,
    colOffset: number,
  ): Array<{ key: string; owner: BorderEdgeOwner; style: BorderStyle }> {
    if (!borderEdges) return [];

    const patches: Array<{ key: string; owner: BorderEdgeOwner; style: BorderStyle }> = [];
    for (const [key, edgeState] of Object.entries(borderEdges)) {
      const translated = translateBorderEdgeKey(key, rowOffset, colOffset);
      if (!translated) continue;
      const normalized = normalizeBorderEdge(edgeState);

      if (normalized.start) {
        patches.push({
          key: translated,
          owner: "start",
          style: { ...normalized.start.style },
        });
      }

      if (normalized.end) {
        patches.push({
          key: translated,
          owner: "end",
          style: { ...normalized.end.style },
        });
      }
    }

    return patches;
  }

  private getNavigatedCoord(coord: CellCoord, direction: Direction): CellCoord {
    const { rows, cols } = this.engine.getState().config;
    const info = this.engine.getMergeInfo(this.state.activeSheetId, coord);
    const bounds: RectBounds = info
      ? normalizeBounds(info.region)
      : {
          topLeft: { ...coord },
          bottomRight: { ...coord },
        };

    switch (direction) {
      case "up":
        if (bounds.topLeft.row === 0) return this.resolveVisibleCoord(coord);
        return this.resolveVisibleCoord({
          row:
            this.findVisibleAxisIndexInDirection(
              "row",
              bounds.topLeft.row - 1,
              -1,
            ) ?? bounds.topLeft.row,
          col: Math.min(bounds.topLeft.col, cols - 1),
        });
      case "down":
        if (bounds.bottomRight.row >= rows - 1) return this.resolveVisibleCoord(coord);
        return this.resolveVisibleCoord({
          row:
            this.findVisibleAxisIndexInDirection(
              "row",
              bounds.bottomRight.row + 1,
              1,
            ) ?? bounds.bottomRight.row,
          col: Math.min(bounds.topLeft.col, cols - 1),
        });
      case "left":
        if (bounds.topLeft.col === 0) return this.resolveVisibleCoord(coord);
        return this.resolveVisibleCoord({
          row: Math.min(bounds.topLeft.row, rows - 1),
          col:
            this.findVisibleAxisIndexInDirection(
              "column",
              bounds.topLeft.col - 1,
              -1,
            ) ?? bounds.topLeft.col,
        });
      case "right":
        if (bounds.bottomRight.col >= cols - 1) return this.resolveVisibleCoord(coord);
        return this.resolveVisibleCoord({
          row: Math.min(bounds.topLeft.row, rows - 1),
          col:
            this.findVisibleAxisIndexInDirection(
              "column",
              bounds.bottomRight.col + 1,
              1,
            ) ?? bounds.bottomRight.col,
        });
    }
  }

  private moveActiveCellBy(dRow: number, dCol: number): void {
    if (dRow < 0) {
      this.moveActiveCellTo(this.getNavigatedCoord(this.state.selection.activeCell, "up"));
      return;
    }
    if (dRow > 0) {
      this.moveActiveCellTo(this.getNavigatedCoord(this.state.selection.activeCell, "down"));
      return;
    }
    if (dCol < 0) {
      this.moveActiveCellTo(this.getNavigatedCoord(this.state.selection.activeCell, "left"));
      return;
    }
    if (dCol > 0) {
      this.moveActiveCellTo(this.getNavigatedCoord(this.state.selection.activeCell, "right"));
    }
  }

  private applyClipboardPaste(
    payload: SpreadsheetClipboardPayload,
    replaceClipboardState: boolean,
    mode: "all" | SpreadsheetPasteSpecialMode = "all",
  ): void {
    const { clipboard } = payload;
    const clipboardMode = mode === "all" ? payload.clipboardMode : "copy";
    const { activeCell } = this.state.selection;
    const { topLeft, bottomRight } = clipboard.bounds;
    const rows = bottomRight.row - topLeft.row + 1;
    const cols = bottomRight.col - topLeft.col + 1;
    const targetBounds = normalizeBounds({
      start: activeCell,
      end: {
        row: activeCell.row + rows - 1,
        col: activeCell.col + cols - 1,
      },
    });
    const sourceBounds = normalizeBounds({
      start: topLeft,
      end: bottomRight,
    });
    const sourceBorderClearPatches =
      mode === "all" && clipboardMode === "cut"
        ? this.getBorderClearPatchesForBounds(
            this.engine.getSheet(clipboard.sourceSheetId),
            sourceBounds,
          )
        : [];
    const targetBorderClearPatches =
      mode === "all" || mode === "formats"
        ? this.getBorderClearPatchesForBounds(
            this.engine.getSheet(this.state.activeSheetId),
            targetBounds,
          )
        : [];
    const pastedBorderPatches =
      mode === "all" || mode === "formats"
        ? this.getClipboardBorderPatches(
            clipboard.borderEdges,
            activeCell.row,
            activeCell.col,
          )
        : [];

    if (mode !== "column-width" && this.engine.hasMergeInRange(this.state.activeSheetId, targetBounds)) return;

    const cellWrites: CellWrite[] = [];
    const targetSheet = this.engine.getSheet(this.state.activeSheetId);
    if (mode !== "column-width") {
      if (!targetSheet) return;

      const rowOffset = activeCell.row - topLeft.row;
      const colOffset = activeCell.col - topLeft.col;
      const locale = this.engine.getLocale();
      const {
        dateOrderPreference,
        decimalSeparator,
        thousandsSeparator,
      } = this.engine.getSettings();
      const functionLanguage = this.engine.getFunctionLanguage();

      const pushInputWithExistingFormat = (
        row: number,
        col: number,
        input: string,
      ) => {
        if (input === "") {
          cellWrites.push({
            kind: "clear-input",
            sheetId: this.state.activeSheetId,
            row,
            col,
          });
          return;
        }

        cellWrites.push({
          kind: "input",
          sheetId: this.state.activeSheetId,
          row,
          col,
          input,
          format: targetSheet.cells[cellKey(row, col)]?.format,
        });
      };

      if (mode === "all" && clipboardMode === "cut" && this.engine.getSheet(clipboard.sourceSheetId)) {
        for (const [srcKey] of Object.entries(clipboard.cells)) {
          const [relRow, relCol] = srcKey
            .split(",")
            .map((part) => parseInt(part, 10));
          cellWrites.push({
            kind: "delete",
            sheetId: clipboard.sourceSheetId,
            row: topLeft.row + relRow,
            col: topLeft.col + relCol,
          });
        }
      }

      for (let r = 0; r < rows; r++) {
        for (let c = 0; c < cols; c++) {
          const srcKey = cellKey(r, c);
          if (!(srcKey in clipboard.cells)) continue;

          const row = activeCell.row + r;
          const col = activeCell.col + c;
          const srcCell = clipboard.cells[srcKey];

          if (mode === "formats") {
            cellWrites.push({
              kind: "format",
              sheetId: this.state.activeSheetId,
              row,
              col,
              format: srcCell?.format,
            });
            continue;
          }

          if (mode === "values") {
            if (srcCell === null) {
              cellWrites.push({
                kind: "clear-input",
                sheetId: this.state.activeSheetId,
                row,
                col,
              });
              continue;
            }

            if (isFormulaInput(srcCell.input)) {
              const { displayText, fallback } = buildFormulaClipboardValueDisplay(
                srcCell,
                locale,
                dateOrderPreference,
                decimalSeparator,
                thousandsSeparator,
                functionLanguage,
              );
              if (displayText === "" && !fallback) {
                cellWrites.push({
                  kind: "clear-input",
                  sheetId: this.state.activeSheetId,
                  row,
                  col,
                });
              } else {
                cellWrites.push({
                  kind: "value-input",
                  sheetId: this.state.activeSheetId,
                  row,
                  col,
                  displayText,
                  fallback: fallback ?? undefined,
                  format: targetSheet.cells[cellKey(row, col)]?.format,
                });
              }
              continue;
            }

            pushInputWithExistingFormat(row, col, srcCell.input);
            continue;
          }

          if (mode === "formula") {
            const input =
              srcCell === null
                ? ""
                : translateFormulaReferences(srcCell.input, rowOffset, colOffset);
            pushInputWithExistingFormat(row, col, input);
            continue;
          }

          if (srcCell === null) {
            cellWrites.push({
              kind: "delete",
              sheetId: this.state.activeSheetId,
              row,
              col,
            });
            continue;
          }

          cellWrites.push({
            kind: "input",
            sheetId: this.state.activeSheetId,
            row,
            col,
            input: clipboardMode === "copy"
              ? translateFormulaReferences(srcCell.input, rowOffset, colOffset)
              : srcCell.input,
            format: srcCell.format,
          });
        }
      }
    }

    this.withDocumentHistory(() => {
      if (mode === "column-width") {
        const columnWidths = clipboard.columnWidths ?? {};
        this.engine.setColumnWidths(
          this.state.activeSheetId,
          Array.from({ length: cols }, (_, c) => c)
            .filter((c) => c in columnWidths)
            .map((c) => ({
              col: activeCell.col + c,
              width: columnWidths[c] ?? null,
            })),
        );
        return;
      }

      this.engine.writeCells(cellWrites, {
        formulaPlan: mode === "formats" ? "preserve" : "rebuild",
      });

      if (sourceBorderClearPatches.length > 0) {
        this.engine.patchBorderEdges(
          clipboard.sourceSheetId,
          sourceBorderClearPatches,
        );
      }

      if (targetBorderClearPatches.length > 0 || pastedBorderPatches.length > 0) {
        this.engine.patchBorderEdges(
          this.state.activeSheetId,
          [
            ...targetBorderClearPatches,
            ...pastedBorderPatches,
          ],
        );
      }

      if (mode === "all" || mode === "formats") {
        this.pasteConditionalFormatRules(clipboard, clipboardMode, activeCell);
      }
    });

    this.setSelectionFocus(targetBounds.topLeft);
    const shouldClearClipboard = mode === "all" && clipboardMode === "cut";
    const shouldKeepClipboard = replaceClipboardState || mode !== "all" || clipboardMode === "cut";
    this.set({
      selection: this.buildSelectionState(targetBounds.topLeft, targetBounds.bottomRight),
      ...(shouldKeepClipboard
        ? {
            clipboard: shouldClearClipboard ? null : cloneClipboard(clipboard),
            clipboardMode: shouldClearClipboard ? null : "copy" as const,
          }
        : {}),
    });
  }

  /**
   * Returns whether the current edit value is being treated as a formula.
   */
  isFormulaMode(): boolean {
    return this.state.editingCell !== null && isFormulaInput(this.state.editValue);
  }

  /**
   * Returns whether directional input should insert or extend a formula reference.
   */
  isAtRefInsertPoint(): boolean {
    if (this.state.formulaRefAnchor) return true;
    if (this.state.editCursorPos !== this.state.editValue.length) return false;
    if (this.state.editValue.length === 0) return false;
    const lastChar = this.state.editValue[this.state.editValue.length - 1];
    const argumentSeparator = resolveFormulaDialect({
      locale: this.engine.getLocale(),
      decimalSeparator: this.engine.getSettings().decimalSeparator,
    }).argumentSeparator;
    return (`=+-*/(&><:${argumentSeparator}`).includes(lastChar);
  }

  private getFormulaAssistOptions() {
    const document = this.engine.getState();
    const settings = this.engine.getSettings();
    return {
      locale: this.engine.getLocale() ?? settings.locale,
      functionLanguage: settings.functionLanguage,
      decimalSeparator: settings.decimalSeparator,
      namedRanges: document.namedRanges,
      sheetNames: Object.fromEntries(
        Object.entries(document.sheets).map(([sheetId, sheet]) => [sheetId, sheet.name]),
      ),
      functionRegistry: this.engine.getFormulaFunctionRegistry(),
    };
  }

  private canShowFormulaAssist(): boolean {
    return (
      this.state.editingCell !== null
      && !this.state.formulaRefAnchor
      && this.state.editorSelectionStart === this.state.editorSelectionEnd
    );
  }

  /**
   * Returns autocomplete suggestions for the current formula edit buffer.
   */
  getFormulaAutocompleteResult(): FormulaAutocompleteResult | null {
    if (!this.canShowFormulaAssist()) return null;
    return getFormulaAutocomplete(
      this.state.editValue,
      this.state.editorSelectionEnd,
      this.getFormulaAssistOptions(),
    );
  }

  /**
   * Returns signature help for the function call at the current editor cursor.
   */
  getFormulaSignatureHelpResult(): FormulaSignatureHelpResult | null {
    if (!this.canShowFormulaAssist()) return null;
    return getFormulaSignatureHelp(
      this.state.editValue,
      this.state.editorSelectionEnd,
      this.getFormulaAssistOptions(),
    );
  }

  resolveFormulaSignatureOptionIndex(
    help: FormulaSignatureHelpResult,
    preferredIndex: number = -1,
    input: string = this.state.editValue,
  ): number | null {
    return resolveFormulaSignatureOptionIndex(input, help, preferredIndex);
  }

  getFormulaSignatureOptionState(preferredIndex: number = -1): FormulaSignatureOptionState | null {
    const help = this.getFormulaSignatureHelpResult();
    if (!help || help.activeParameterIndex === null) return null;

    const activeIndex = this.resolveFormulaSignatureOptionIndex(help, preferredIndex);
    if (activeIndex === null) return null;

    const options = help.signature.parameters[help.activeParameterIndex]?.options ?? [];
    if (options.length === 0) return null;

    return {
      help,
      options,
      activeIndex,
    };
  }

  /**
   * Extracts formula references from the current edit buffer for editor highlighting.
   */
  getFormulaRefs(): FormulaRef[] {
    if (!this.state.editingCell) return [];

    const formula = getFormulaExpression(this.state.editValue);
    if (formula === null) return [];

    const document = this.engine.getState();
    const options = this.getFormulaAssistOptions();
    return extractFormulaRefs(formula, {
      locale: options.locale,
      decimalSeparator: options.decimalSeparator,
      resolveDefinedName(name) {
        const namedRange = document.namedRanges[name.trim().toUpperCase()];
        if (!namedRange) return undefined;

        const sheet = document.sheets[namedRange.sheetId];
        if (!sheet) return undefined;

        const cells: CellCoord[] = [];
        for (let row = namedRange.start.row; row <= namedRange.end.row; row += 1) {
          for (let col = namedRange.start.col; col <= namedRange.end.col; col += 1) {
            cells.push({ row, col });
          }
        }

        return {
          cells,
          sheet: sheet.name,
        };
      },
    });
  }

  getFormulaRefTextSegments(refs: FormulaRef[] = this.getFormulaRefs()): FormulaRefTextSegment[] {
    const formula = getFormulaInputParts(this.state.editValue);
    if (!formula || refs.length === 0) {
      return [{ text: this.state.editValue }];
    }

    const segments: FormulaRefTextSegment[] = [];
    const body = formula.expression;
    let pos = 0;

    if (formula.prefixIndex > 0) {
      segments.push({ text: this.state.editValue.slice(0, formula.prefixIndex) });
    }
    segments.push({ text: formula.prefix });

    for (const ref of refs) {
      if (ref.start > pos) {
        segments.push({ text: body.slice(pos, ref.start) });
      }
      segments.push({ text: ref.label, color: ref.color });
      pos = ref.end;
    }
    if (pos < body.length) {
      segments.push({ text: body.slice(pos) });
    }

    return segments;
  }

  applyFormulaAutocomplete(index: number = 0): boolean {
    const result = this.getFormulaAutocompleteResult();
    if (!result || result.suggestions.length === 0) return false;

    const suggestionIndex = Math.max(0, Math.min(result.suggestions.length - 1, index));
    const suggestion = result.suggestions[suggestionIndex];
    if (!suggestion) return false;

    const applied = applyFormulaAutocompleteSuggestion(this.state.editValue, suggestion, result);
    this.set({
      editValue: applied.value,
      editorSelectionStart: applied.cursor,
      editorSelectionEnd: applied.cursor,
      editCursorPos: applied.cursor,
      ...this.resetFormulaRefState(),
    });
    return true;
  }

  applyFormulaSignatureOption(value: string): boolean {
    const help = this.getFormulaSignatureHelpResult();
    if (!help || help.activeParameterIndex === null) return false;

    const activeParameter = help.signature.parameters[help.activeParameterIndex];
    if (!activeParameter?.options?.some((option) => option.value === value)) {
      return false;
    }

    const applied = applyFormulaSignatureHelpOption(this.state.editValue, help, value);
    this.set({
      editValue: applied.value,
      editorSelectionStart: applied.cursor,
      editorSelectionEnd: applied.cursor,
      editCursorPos: applied.cursor,
      ...this.resetFormulaRefState(),
    });
    return true;
  }

  /**
   * Enters edit mode for the active cell, optionally replacing its initial value.
   */
  startEditing(initialValue?: string): void {
    const { activeCell } = this.state.selection;
    const sheet = this.engine.getSheet(this.state.activeSheetId);
    const cell = sheet?.cells[cellKey(activeCell.row, activeCell.col)];
    const value = initialValue ?? getLocalizedCellEditorInput(
      cell,
      this.engine.getLocale(),
      this.engine.getDateOrderPreference(),
      this.engine.getSettings().decimalSeparator,
      this.engine.getFunctionLanguage(),
      this.engine.getFormulaFunctionRegistry(),
    );

    this.set({
      editingCell: activeCell,
      editingSheetId: this.state.activeSheetId,
      editValue: value,
      editCursorPos: value.length,
      ...this.resetFormulaRefState(),
      editorSelectionStart: value.length,
      editorSelectionEnd: value.length,
    });
  }

  /**
   * Focuses the editor selection, defaulting to the current cursor position.
   */
  focusEditor(start?: number, end?: number): void {
    const fallback = this.state.editCursorPos;
    this.setEditorSelectionState(start ?? fallback, end ?? start ?? fallback);
  }

  /**
   * Updates the current editor selection range.
   */
  setEditorSelection(start: number, end: number = start): void {
    if (!this.state.editingCell) return;
    this.setEditorSelectionState(start, end);
  }

  /**
   * Replaces the current edit buffer value.
   */
  setEditValue(value: string): void {
    if (!this.state.editingCell) return;

    if (this.state.formulaRefAnchor) {
      this.finishFormulaRef();
    }

    const nextEnd = Math.min(this.state.editorSelectionEnd, value.length);
    const nextStart = Math.min(this.state.editorSelectionStart, nextEnd);
    this.set({
      editValue: value,
      editorSelectionStart: nextStart,
      editorSelectionEnd: nextEnd,
      editCursorPos: nextEnd,
    });
  }

  /**
   * Inserts text at the current editor selection, starting an edit if needed.
   */
  insertText(text: string): void {
    if (!this.state.editingCell) {
      this.startEditing(text);
      return;
    }

    if (this.state.formulaRefAnchor) {
      this.finishFormulaRef();
    }

    const { start, end } = this.clampSelection(
      this.state.editorSelectionStart,
      this.state.editorSelectionEnd,
    );
    const nextValue =
      this.state.editValue.slice(0, start) +
      text +
      this.state.editValue.slice(end);
    const nextPos = start + text.length;

    this.set({
      editValue: nextValue,
      editorSelectionStart: nextPos,
      editorSelectionEnd: nextPos,
      editCursorPos: nextPos,
    });
  }

  /**
   * Commits the current edit buffer into the backing document.
   */
  commitEdit(): void {
    const { editingCell, editValue, editingSheetId, activeSheetId } = this.state;
    if (!editingCell) return;

    if (this.state.formulaRefAnchor) {
      this.finishFormulaRef();
    }

    const targetSheetId = editingSheetId ?? activeSheetId;
    this.withDocumentHistory(() => {
      this.engine.setCellInput(targetSheetId, editingCell.row, editingCell.col, editValue);
    });

    this.setSelectionFocus(editingCell, targetSheetId);
    this.set({
      ...this.resetEditingState(targetSheetId),
      selection: this.buildSelectionState(editingCell, editingCell, targetSheetId),
    });
  }

  /**
   * Commits the current edit and then moves the active cell by the provided offset.
   */
  commitEditAndMove(dRow: number, dCol: number): void {
    if (!this.state.editingCell) return;
    this.commitEdit();
    this.moveActiveCellBy(dRow, dCol);
  }

  /**
   * Abandons the current edit and restores non-editing session state.
   */
  cancelEdit(): void {
    const targetSheetId = this.state.editingSheetId ?? this.state.activeSheetId;
    this.set(this.resetEditingState(targetSheetId));
  }

  /**
   * Moves the active cell and collapses the selection to that coordinate.
   */
  setActiveCell(coord: CellCoord): void {
    const nextActiveCell = this.setSelectionFocus(coord);
    const selection = this.buildSelectionState(nextActiveCell, nextActiveCell);
    this.set({
      selection,
      editingCell: null,
      editorSelectionStart: 0,
      editorSelectionEnd: 0,
    });
  }

  /**
   * Replaces the current selection with a single range.
   */
  setSelection(anchor: CellCoord, extent: CellCoord): void {
    this.setSelectionFocus(extent);
    const selection = this.buildSelectionState(anchor, extent);
    this.set({
      selection,
    });
  }

  /**
   * Appends a new selection range without discarding the existing ones.
   */
  addSelectionRange(anchor: CellCoord, extent: CellCoord = anchor): void {
    this.setSelectionFocus(extent);
    const { activeCell, range } = this.buildSelectionRange(anchor, extent);
    const ranges = this.state.selection.ranges;
    const nextRanges = ranges.some((existing) => this.rangesEqual(existing, range))
      ? ranges
      : [...ranges, range];

    this.set({
      selection: {
        activeCell,
        ranges: nextRanges,
      },
    });
  }

  defineNamedRange(name: string): boolean {
    if (this.state.selection.ranges.length !== 1) return false;

    const bounds = getSelectionBounds(this.state.selection);
    const existing = this.engine.getNamedRange(name);
    const matchesExistingTarget = existing
      && existing.sheetId === this.state.activeSheetId
      && existing.start.row === bounds.topLeft.row
      && existing.start.col === bounds.topLeft.col
      && existing.end.row === bounds.bottomRight.row
      && existing.end.col === bounds.bottomRight.col;

    if (existing && !matchesExistingTarget) {
      return false;
    }

    return this.engine.defineNamedRange(name, {
      sheetId: this.state.activeSheetId,
      start: bounds.topLeft,
      end: bounds.bottomRight,
    });
  }

  selectNamedRange(name: string): boolean {
    const namedRange = this.engine.getNamedRange(name);
    if (!namedRange || !this.engine.getSheet(namedRange.sheetId)) return false;

    if (this.state.activeSheetId !== namedRange.sheetId) {
      this.setActiveSheet(namedRange.sheetId);
    }
    this.setSelection(namedRange.start, namedRange.end);
    return true;
  }

  /**
   * Extends the last selection range to a new extent coordinate.
   */
  extendSelection(extent: CellCoord): void {
    const lastRange = this.state.selection.ranges[this.state.selection.ranges.length - 1];
    if (!lastRange) {
      this.setSelection(extent, extent);
      return;
    }

    this.setSelectionFocus(extent);
    const { activeCell, range } = this.buildSelectionRange(lastRange.start, extent);
    this.set({
      selection: {
        activeCell,
        ranges: [...this.state.selection.ranges.slice(0, -1), range],
      },
    });
  }

  /**
   * Navigates the active cell or formula reference in the given direction.
   */
  navigate(direction: Direction, shift: boolean = false): void {
    const [dRow, dCol] = DELTAS[direction];

    if (this.state.editingCell && this.isFormulaMode() && this.isAtRefInsertPoint()) {
      this.moveFormulaRef(dRow, dCol, shift);
      return;
    }

    if (this.state.editingCell) return;

    const { activeCell } = this.state.selection;
    if (shift) {
      this.extendSelection(this.getNavigatedCoord(this.selectionFocus, direction));
    } else {
      this.setActiveCell(this.getNavigatedCoord(activeCell, direction));
    }
  }

  /**
   * Moves the active cell horizontally as if tabbing through the grid.
   */
  tab(shift: boolean = false): void {
    this.moveActiveCellTo(
      this.getNavigatedCoord(
        this.state.selection.activeCell,
        shift ? "left" : "right",
      ),
    );
  }

  /**
   * Handles Enter from the grid, either moving upward or entering edit mode.
   */
  enterFromGrid(shift: boolean = false): void {
    if (shift) {
      this.moveActiveCellBy(-1, 0);
    } else if (!this.state.editingCell) {
      this.startEditing();
    }
  }

  /**
   * Starts editing the active cell.
   */
  editCell(): void {
    this.startEditing();
  }

  /**
   * Clears the currently selected cells.
   */
  clearSelection(): void {
    if (this.state.editingCell) return;
    this.withDocumentHistory(() => {
      this.engine.clearCells(this.state.activeSheetId, iterateSelection(this.state.selection));
    });
  }

  /**
   * Clears cell contents and all formatting from the current selection.
   */
  clearSelectedAll(): void {
    if (this.state.editingCell) return;
    const { activeSheetId } = this.state;

    this.withDocumentHistory(() => {
      this.engine.clearCells(activeSheetId, iterateSelection(this.state.selection));
      this.clearSelectedFormattingWithoutHistory(activeSheetId);
    });
  }

  /**
   * Applies partial formatting to the current selection.
   */
  formatSelectedCells(format: Partial<CellFormat>): void {
    this.withDocumentHistory(() => {
      this.engine.formatCells(
        this.state.activeSheetId,
        iterateSelection(this.state.selection),
        format,
      );
    });
  }

  /**
   * Adds a conditional format rule that applies a format when its condition matches.
   */
  addConditionalFormatRule(
    condition: ConditionalFormatCondition,
    format: Partial<CellFormat>,
    ranges: SelectionRange[] = this.state.selection.ranges,
    stopIfTrue = false,
  ): boolean {
    if (this.state.editingCell) return false;
    if (!this.isValidConditionalFormatCondition(condition)) return false;
    const normalizedFormat = this.normalizeConditionalFormatRuleFormat(condition, format);
    if (!normalizedFormat) return false;

    const normalizedRanges = this.normalizeConditionalFormatRanges(ranges);
    if (normalizedRanges.length === 0) return false;

    let added = false;
    this.withDocumentHistory(() => {
      added = this.engine.addConditionalFormatRule(this.state.activeSheetId, {
        ranges: normalizedRanges,
        ...(stopIfTrue ? { stopIfTrue: true } : {}),
        condition,
        format: normalizedFormat,
      }) !== null;
    });
    return added;
  }

  /**
   * Adds a conditional format rule that applies a format when a cell-value condition matches.
   */
  addCellValueConditionalFormatRule(
    condition: ConditionalFormatCondition,
    format: Partial<CellFormat>,
    ranges: SelectionRange[] = this.state.selection.ranges,
    stopIfTrue = false,
  ): boolean {
    if (condition.type !== "cellValue") return false;
    return this.addConditionalFormatRule(condition, format, ranges, stopIfTrue);
  }

  /**
   * Adds a conditional format rule that applies a format when cell values are greater than a threshold.
   */
  addGreaterThanConditionalFormatRule(
    value: number,
    format: Partial<CellFormat>,
    ranges: SelectionRange[] = this.state.selection.ranges,
    stopIfTrue = false,
  ): boolean {
    return this.addCellValueConditionalFormatRule(
      {
        type: "cellValue",
        operator: "greaterThan",
        value,
      },
      format,
      ranges,
      stopIfTrue,
    );
  }

  /**
   * Updates a conditional format rule on the active sheet.
   */
  updateConditionalFormatRule(
    ruleId: string,
    condition: ConditionalFormatCondition,
    format: Partial<CellFormat>,
    ranges?: SelectionRange[],
    stopIfTrue?: boolean,
  ): boolean {
    if (this.state.editingCell) return false;
    if (!this.isValidConditionalFormatCondition(condition)) return false;
    const normalizedFormat = this.normalizeConditionalFormatRuleFormat(condition, format);
    if (!normalizedFormat) return false;

    const sheet = this.engine.getSheet(this.state.activeSheetId);
    const existingRule = sheet?.conditionalFormats?.find((rule) => rule.id === ruleId);
    if (!existingRule) return false;

    const normalizedRanges = this.normalizeConditionalFormatRanges(
      ranges ?? existingRule.ranges.map((range) => ({
        start: { ...range.start },
        end: { ...range.end },
      })),
    );
    if (normalizedRanges.length === 0) return false;

    const nextStopIfTrue = stopIfTrue ?? (existingRule.stopIfTrue === true);
    let updated = false;
    this.withDocumentHistory(() => {
      updated = this.engine.updateConditionalFormatRule(this.state.activeSheetId, ruleId, {
        ranges: normalizedRanges,
        ...(nextStopIfTrue ? { stopIfTrue: true } : {}),
        condition,
        format: normalizedFormat,
      });
    });
    return updated;
  }

  /**
   * Updates a cell-value conditional format rule on the active sheet.
   */
  updateCellValueConditionalFormatRule(
    ruleId: string,
    condition: ConditionalFormatCondition,
    format: Partial<CellFormat>,
    ranges?: SelectionRange[],
    stopIfTrue?: boolean,
  ): boolean {
    if (condition.type !== "cellValue") return false;

    const sheet = this.engine.getSheet(this.state.activeSheetId);
    const existingRule = sheet?.conditionalFormats?.find((rule) => rule.id === ruleId);
    if (!existingRule || existingRule.condition.type !== "cellValue") return false;

    return this.updateConditionalFormatRule(ruleId, condition, format, ranges, stopIfTrue);
  }

  /**
   * Updates a greater-than conditional format rule on the active sheet.
   */
  updateGreaterThanConditionalFormatRule(
    ruleId: string,
    value: number,
    format: Partial<CellFormat>,
    ranges?: SelectionRange[],
    stopIfTrue?: boolean,
  ): boolean {
    return this.updateCellValueConditionalFormatRule(
      ruleId,
      {
        type: "cellValue",
        operator: "greaterThan",
        value,
      },
      format,
      ranges,
      stopIfTrue,
    );
  }

  /**
   * Duplicates a conditional format rule on the active sheet.
   */
  duplicateConditionalFormatRule(ruleId: string): boolean {
    if (this.state.editingCell) return false;

    const sheet = this.engine.getSheet(this.state.activeSheetId);
    if (!sheet?.conditionalFormats?.some((rule) => rule.id === ruleId)) return false;

    let duplicated = false;
    this.withDocumentHistory(() => {
      duplicated = this.engine.duplicateConditionalFormatRule(this.state.activeSheetId, ruleId) !== null;
    });
    return duplicated;
  }

  /**
   * Deletes a conditional format rule from the active sheet.
   */
  deleteConditionalFormatRule(ruleId: string): boolean {
    if (this.state.editingCell) return false;

    const sheet = this.engine.getSheet(this.state.activeSheetId);
    if (!sheet?.conditionalFormats?.some((rule) => rule.id === ruleId)) return false;

    let deleted = false;
    this.withDocumentHistory(() => {
      deleted = this.engine.deleteConditionalFormatRule(this.state.activeSheetId, ruleId);
    });
    return deleted;
  }

  /**
   * Clears conditional format rule coverage from the current selection.
   */
  clearSelectedConditionalFormatRules(): boolean {
    if (this.state.editingCell) return false;

    const normalizedRanges = this.normalizeConditionalFormatRanges(this.state.selection.ranges);
    if (normalizedRanges.length === 0) return false;
    if (!this.activeConditionalFormatRulesIntersectRanges(normalizedRanges)) return false;

    let cleared = false;
    this.withDocumentHistory(() => {
      cleared = this.engine.clearConditionalFormatRulesInRanges(
        this.state.activeSheetId,
        normalizedRanges,
      );
    });
    return cleared;
  }

  /**
   * Clears every conditional format rule on the active sheet.
   */
  clearAllConditionalFormatRules(): boolean {
    if (this.state.editingCell) return false;

    const sheet = this.engine.getSheet(this.state.activeSheetId);
    if (!sheet?.conditionalFormats?.length) return false;

    let cleared = false;
    this.withDocumentHistory(() => {
      cleared = this.engine.clearConditionalFormatRules(this.state.activeSheetId);
    });
    return cleared;
  }

  /**
   * Moves a conditional format rule up or down in active-sheet priority order.
   */
  moveConditionalFormatRule(ruleId: string, direction: "up" | "down"): boolean {
    if (this.state.editingCell) return false;

    const sheet = this.engine.getSheet(this.state.activeSheetId);
    const rules = sheet?.conditionalFormats ?? [];
    const index = rules.findIndex((rule) => rule.id === ruleId);
    if (index < 0) return false;
    if (direction === "up" && index === 0) return false;
    if (direction === "down" && index === rules.length - 1) return false;

    let moved = false;
    this.withDocumentHistory(() => {
      moved = this.engine.moveConditionalFormatRule(this.state.activeSheetId, ruleId, direction);
    });
    return moved;
  }

  private normalizeConditionalFormatRanges(ranges: SelectionRange[]): SelectionRange[] {
    const { rows, cols } = this.engine.getState().config;
    const normalizedRanges: SelectionRange[] = [];

    for (const range of ranges) {
      if (!this.isCoordInGrid(range.start, rows, cols) || !this.isCoordInGrid(range.end, rows, cols)) {
        return [];
      }

      const bounds = normalizeBounds(range);
      normalizedRanges.push({
        start: { ...bounds.topLeft },
        end: { ...bounds.bottomRight },
      });
    }

    return normalizedRanges;
  }

  private activeConditionalFormatRulesIntersectRanges(ranges: SelectionRange[]): boolean {
    const sheet = this.engine.getSheet(this.state.activeSheetId);
    if (!sheet?.conditionalFormats?.length) return false;

    const clearBounds = ranges.map((range) => normalizeBounds(range));
    return sheet.conditionalFormats.some((rule) => (
      rule.ranges.some((range) => {
        const bounds = normalizeBounds(range);
        return clearBounds.some((clearRange) => doBoundsIntersect(bounds, clearRange));
      })
    ));
  }

  private getRelativeClipboardRanges(selection: SessionState["selection"]): SelectionRange[] {
    const bounds = getSelectionBounds(selection);
    return selection.ranges.map((range) => {
      const normalized = normalizeBounds(range);
      return boundsToSelectionRange(
        normalized,
        -bounds.topLeft.row,
        -bounds.topLeft.col,
      );
    });
  }

  private getAbsoluteClipboardRanges(
    clipboard: SpreadsheetClipboard,
    anchor: CellCoord,
  ): SelectionRange[] {
    if (clipboard.ranges?.length) {
      return clipboard.ranges.map((range) => offsetRange(range, anchor.row, anchor.col));
    }

    const rows = clipboard.bounds.bottomRight.row - clipboard.bounds.topLeft.row;
    const cols = clipboard.bounds.bottomRight.col - clipboard.bounds.topLeft.col;
    return [{
      start: { ...anchor },
      end: {
        row: anchor.row + rows,
        col: anchor.col + cols,
      },
    }];
  }

  private getClipboardConditionalFormatRules(
    sheet: Worksheet,
    selection: SessionState["selection"],
  ): ConditionalFormatRule[] {
    const selectionBounds = selection.ranges.map((range) => normalizeBounds(range));
    if (selectionBounds.length === 0) return [];

    const clipboardBounds = getSelectionBounds(selection);
    return normalizeConditionalFormatRules(
      sheet.conditionalFormats,
      { functionRegistry: this.engine.getFormulaFunctionRegistry() },
    )
      .map((rule) => {
        const ranges: SelectionRange[] = [];
        for (const ruleRange of rule.ranges) {
          const ruleBounds = normalizeBounds(ruleRange);
          for (const selectedBounds of selectionBounds) {
            const intersection = intersectRectBounds(ruleBounds, selectedBounds);
            if (!intersection) continue;
            ranges.push(boundsToSelectionRange(
              intersection,
              -clipboardBounds.topLeft.row,
              -clipboardBounds.topLeft.col,
            ));
          }
        }

        if (ranges.length === 0) return null;
        return {
          ...cloneConditionalFormatRule(rule),
          ranges,
        };
      })
      .filter((rule): rule is ConditionalFormatRule => rule !== null)
      .map((rule, priority) => ({ ...rule, priority }));
  }

  private translateConditionalFormatFormulaOperand(
    operand: ConditionalFormatFormulaOperand,
    rowOffset: number,
    colOffset: number,
  ): ConditionalFormatFormulaOperand {
    return {
      kind: "formula",
      formula: translateFormulaReferences(operand.formula, rowOffset, colOffset),
    };
  }

  private translateConditionalFormatNumberOperand(
    operand: ConditionalFormatNumberOperand,
    rowOffset: number,
    colOffset: number,
  ): ConditionalFormatNumberOperand {
    return this.isConditionalFormatFormulaOperand(operand)
      ? this.translateConditionalFormatFormulaOperand(operand, rowOffset, colOffset)
      : operand;
  }

  private translateConditionalFormatTextOperand(
    operand: ConditionalFormatTextOperand,
    rowOffset: number,
    colOffset: number,
  ): ConditionalFormatTextOperand {
    return this.isConditionalFormatFormulaOperand(operand)
      ? this.translateConditionalFormatFormulaOperand(operand, rowOffset, colOffset)
      : operand;
  }

  private translateConditionalFormatColorScaleStop<T extends ConditionalFormatColorScaleStop | ConditionalFormatDataBarStop>(
    stop: T | undefined,
    rowOffset: number,
    colOffset: number,
  ): T | undefined {
    if (!stop || stop.type !== "formula") return stop;
    return {
      type: "formula",
      value: this.translateConditionalFormatFormulaOperand(stop.value, rowOffset, colOffset),
    } as T;
  }

  private translateConditionalFormatCondition(
    condition: ConditionalFormatCondition,
    rowOffset: number,
    colOffset: number,
  ): ConditionalFormatCondition {
    switch (condition.type) {
      case "cellValue":
        if (condition.operator === "between" || condition.operator === "notBetween") {
          return {
            type: "cellValue",
            operator: condition.operator,
            value: this.translateConditionalFormatNumberOperand(condition.value, rowOffset, colOffset),
            value2: this.translateConditionalFormatNumberOperand(condition.value2, rowOffset, colOffset),
          };
        }
        return {
          type: "cellValue",
          operator: condition.operator,
          value: this.translateConditionalFormatNumberOperand(condition.value, rowOffset, colOffset),
        };
      case "text":
        return {
          type: "text",
          operator: condition.operator,
          value: this.translateConditionalFormatTextOperand(condition.value, rowOffset, colOffset),
        };
      case "blank":
      case "error":
      case "duplicateValues":
      case "rankedValues":
      case "averageValues":
        return condition;
      case "colorScale":
        return {
          type: "colorScale",
          minColor: condition.minColor,
          ...(condition.min
            ? { min: this.translateConditionalFormatColorScaleStop(condition.min, rowOffset, colOffset) }
            : {}),
          ...(condition.midColor ? { midColor: condition.midColor } : {}),
          ...(condition.mid
            ? { mid: this.translateConditionalFormatColorScaleStop(condition.mid, rowOffset, colOffset) }
            : {}),
          maxColor: condition.maxColor,
          ...(condition.max
            ? { max: this.translateConditionalFormatColorScaleStop(condition.max, rowOffset, colOffset) }
            : {}),
        };
      case "dataBar":
        return {
          type: "dataBar",
          color: condition.color,
          ...(condition.negativeColor ? { negativeColor: condition.negativeColor } : {}),
          ...(condition.axisColor ? { axisColor: condition.axisColor } : {}),
          ...(condition.min
            ? { min: this.translateConditionalFormatColorScaleStop(condition.min, rowOffset, colOffset) }
            : {}),
          ...(condition.max
            ? { max: this.translateConditionalFormatColorScaleStop(condition.max, rowOffset, colOffset) }
            : {}),
          ...(condition.showValue === false ? { showValue: false } : {}),
        };
      case "formula":
        return {
          type: "formula",
          formula: translateFormulaReferences(condition.formula, rowOffset, colOffset),
        };
      case "date":
        switch (condition.operator) {
          case "today":
          case "yesterday":
          case "tomorrow":
          case "last7Days":
          case "lastWeek":
          case "thisWeek":
          case "nextWeek":
          case "lastMonth":
          case "thisMonth":
          case "nextMonth":
            return condition;
          default:
            return {
              type: "date",
              operator: condition.operator,
              value: this.translateConditionalFormatNumberOperand(condition.value, rowOffset, colOffset),
            };
        }
    }
  }

  private pasteConditionalFormatRules(
    clipboard: SpreadsheetClipboard,
    clipboardMode: "copy" | "cut",
    targetAnchor: CellCoord,
  ): void {
    const sourceRanges = clipboardMode === "cut"
      ? this.getAbsoluteClipboardRanges(clipboard, clipboard.bounds.topLeft)
      : [];
    const targetRanges = this.getAbsoluteClipboardRanges(clipboard, targetAnchor);
    const formulaRowOffset = clipboardMode === "copy"
      ? targetAnchor.row - clipboard.bounds.topLeft.row
      : 0;
    const formulaColOffset = clipboardMode === "copy"
      ? targetAnchor.col - clipboard.bounds.topLeft.col
      : 0;

    if (sourceRanges.length > 0) {
      this.engine.clearConditionalFormatRulesInRanges(clipboard.sourceSheetId, sourceRanges);
    }
    if (targetRanges.length > 0) {
      this.engine.clearConditionalFormatRulesInRanges(this.state.activeSheetId, targetRanges);
    }

    const rules = clipboard.conditionalFormats ?? [];
    for (const rule of [...rules].reverse()) {
      const condition = clipboardMode === "copy"
        ? this.translateConditionalFormatCondition(rule.condition, formulaRowOffset, formulaColOffset)
        : cloneConditionalFormatRule(rule).condition;
      this.engine.addConditionalFormatRule(this.state.activeSheetId, {
        ranges: rule.ranges.map((range) => offsetRange(range, targetAnchor.row, targetAnchor.col)),
        ...(rule.stopIfTrue ? { stopIfTrue: true } : {}),
        condition,
        format: cloneCellFormat(rule.format) ?? {},
      });
    }
  }

  private isCoordInGrid(coord: CellCoord, rows: number, cols: number): boolean {
    return (
      Number.isInteger(coord.row)
      && Number.isInteger(coord.col)
      && coord.row >= 0
      && coord.col >= 0
      && coord.row < rows
      && coord.col < cols
    );
  }

  private isConditionalFormatFormulaOperand(operand: unknown): operand is ConditionalFormatFormulaOperand {
    return (
      typeof operand === "object"
      && operand !== null
      && (operand as { kind?: unknown }).kind === "formula"
      && typeof (operand as { formula?: unknown }).formula === "string"
    );
  }

  private isValidConditionalFormatFormulaOperand(operand: ConditionalFormatFormulaOperand): boolean {
    return normalizeConditionalFormatFormulaInput(operand.formula, {
      functionRegistry: this.engine.getFormulaFunctionRegistry(),
    }) !== null;
  }

  private isValidConditionalFormatNumberOperand(operand: ConditionalFormatNumberOperand): boolean {
    if (typeof operand === "number") return Number.isFinite(operand);
    return (
      this.isConditionalFormatFormulaOperand(operand)
      && this.isValidConditionalFormatFormulaOperand(operand)
    );
  }

  private isValidConditionalFormatTextOperand(operand: ConditionalFormatTextOperand): boolean {
    if (typeof operand === "string") return operand.trim().length > 0;
    return (
      this.isConditionalFormatFormulaOperand(operand)
      && this.isValidConditionalFormatFormulaOperand(operand)
    );
  }

  private isValidConditionalFormatColorScaleStop(
    stop: ConditionalFormatColorScaleStop | undefined,
    allowedAutoTypes: ReadonlySet<
      Extract<ConditionalFormatColorScaleStop["type"], "min" | "mid" | "max">
    >,
  ): boolean {
    if (!stop) return true;
    switch (stop.type) {
      case "min":
      case "mid":
      case "max":
        return allowedAutoTypes.has(stop.type);
      case "number":
        return Number.isFinite(stop.value);
      case "percent":
      case "percentile":
        return Number.isFinite(stop.value) && stop.value >= 0 && stop.value <= 100;
      case "formula":
        return this.isValidConditionalFormatFormulaOperand(stop.value);
    }
  }

  private isValidConditionalFormatDataBarStop(
    stop: ConditionalFormatDataBarStop | undefined,
    allowedAutoTypes: ReadonlySet<Extract<ConditionalFormatDataBarStop["type"], "min" | "max">>,
  ): boolean {
    if (!stop) return true;
    switch (stop.type) {
      case "min":
      case "max":
        return allowedAutoTypes.has(stop.type);
      case "number":
        return Number.isFinite(stop.value);
      case "percent":
      case "percentile":
        return Number.isFinite(stop.value) && stop.value >= 0 && stop.value <= 100;
      case "formula":
        return this.isValidConditionalFormatFormulaOperand(stop.value);
    }
  }

  private normalizeConditionalFormatRuleFormat(
    condition: ConditionalFormatCondition,
    format: Partial<CellFormat>,
  ): CellFormat | undefined {
    const normalizedFormat = normalizeCellFormat(format);
    if (normalizedFormat) return normalizedFormat;
    if (condition.type === "dataBar") return {};
    if (condition.type !== "colorScale") return undefined;

    const minColor = normalizeDocumentColor(condition.minColor);
    return minColor ? { bgColor: minColor } : undefined;
  }

  private isValidConditionalFormatCondition(condition: ConditionalFormatCondition): boolean {
    switch (condition.type) {
      case "cellValue":
        if (!this.isValidConditionalFormatNumberOperand(condition.value)) return false;
        if (condition.operator === "between" || condition.operator === "notBetween") {
          return this.isValidConditionalFormatNumberOperand(condition.value2);
        }
        return true;
      case "text":
        return this.isValidConditionalFormatTextOperand(condition.value);
      case "blank":
        return condition.operator === "blank" || condition.operator === "nonBlank";
      case "error":
        return condition.operator === "error" || condition.operator === "nonError";
      case "duplicateValues":
        return condition.operator === "duplicate" || condition.operator === "unique";
      case "colorScale":
        return !!normalizeDocumentColor(condition.minColor)
          && this.isValidConditionalFormatColorScaleStop(condition.min, new Set(["min"]))
          && (condition.midColor === undefined || !!normalizeDocumentColor(condition.midColor))
          && (condition.midColor === undefined
            ? condition.mid === undefined
            : this.isValidConditionalFormatColorScaleStop(condition.mid, new Set(["mid"])))
          && this.isValidConditionalFormatColorScaleStop(condition.max, new Set(["max"]))
          && !!normalizeDocumentColor(condition.maxColor);
      case "dataBar":
        return !!normalizeDocumentColor(condition.color)
          && (condition.negativeColor === undefined || !!normalizeDocumentColor(condition.negativeColor))
          && (condition.axisColor === undefined || !!normalizeDocumentColor(condition.axisColor))
          && this.isValidConditionalFormatDataBarStop(condition.min, new Set(["min"]))
          && this.isValidConditionalFormatDataBarStop(condition.max, new Set(["max"]));
      case "rankedValues":
        if (condition.direction !== "top" && condition.direction !== "bottom") return false;
        if (condition.mode === "count") {
          return Number.isInteger(condition.value) && condition.value >= 1;
        }
        if (condition.mode === "percent") {
          return Number.isFinite(condition.value) && condition.value > 0 && condition.value <= 100;
        }
        return false;
      case "averageValues":
        return condition.operator === "aboveAverage"
          || condition.operator === "belowAverage"
          || condition.operator === "atOrAboveAverage"
          || condition.operator === "atOrBelowAverage";
      case "formula":
        return normalizeConditionalFormatFormulaInput(condition.formula, {
          functionRegistry: this.engine.getFormulaFunctionRegistry(),
        }) !== null;
      case "date":
        switch (condition.operator) {
          case "today":
          case "yesterday":
          case "tomorrow":
          case "last7Days":
          case "lastWeek":
          case "thisWeek":
          case "nextWeek":
          case "lastMonth":
          case "thisMonth":
          case "nextMonth":
            return true;
          default:
            return this.isValidConditionalFormatNumberOperand(condition.value);
        }
    }
  }

  /**
   * Clears all cell formatting and borders from the current selection while preserving content.
   */
  clearSelectedFormatting(): void {
    const { activeSheetId } = this.state;
    if (!this.hasSelectedFormattingToClear(activeSheetId)) return;

    this.withDocumentHistory(() => {
      this.clearSelectedFormattingWithoutHistory(activeSheetId);
    });
  }

  private hasSelectedFormattingToClear(activeSheetId: string): boolean {
    const sheet = this.engine.getSheet(activeSheetId);
    if (!sheet) return false;

    const selectedUnits = this.getSelectedCellUnits();
    const hasCellFormatting = selectedUnits.some(({ anchor }) => {
      const cell = this.engine.getCellData(activeSheetId, anchor.row, anchor.col);
      return !!cell?.format;
    });
    const hasBorderFormatting = selectedUnits.some(({ bounds }) =>
      ALL_BORDER_SIDES.some((side) =>
        getBorderEdgeRefsForSide(side, bounds).some((edge) => (
          !!sheet.borderEdges[createBorderEdgeKey(edge.axis, edge.line, edge.offset)]
        )),
      ),
    );
    const conditionalFormatRanges = this.normalizeConditionalFormatRanges(this.state.selection.ranges);
    const hasConditionalFormatting = conditionalFormatRanges.length > 0
      && this.activeConditionalFormatRulesIntersectRanges(conditionalFormatRanges);

    return hasCellFormatting || hasBorderFormatting || hasConditionalFormatting;
  }

  private clearSelectedFormattingWithoutHistory(activeSheetId: string): void {
    const sheet = this.engine.getSheet(activeSheetId);
    if (!sheet) return;

    const selectedUnits = this.getSelectedCellUnits();
    const formatPatches = selectedUnits.flatMap(({ anchor }) => {
      const cell = this.engine.getCellData(activeSheetId, anchor.row, anchor.col);
      return cell?.format
        ? [{ coord: anchor, format: CLEAR_CELL_FORMAT }]
        : [];
    });
    const borderPatches = selectedUnits.flatMap(({ bounds }) =>
      ALL_BORDER_SIDES.flatMap((side) =>
        getBorderEdgeRefsForSide(side, bounds).map((edge) => ({
          key: createBorderEdgeKey(edge.axis, edge.line, edge.offset),
          owner: getBorderEdgeOwnerForSide(side),
          style: null,
        })),
      ),
    );
    const conditionalFormatRanges = this.normalizeConditionalFormatRanges(this.state.selection.ranges);
    const shouldClearConditionalFormats = conditionalFormatRanges.length > 0
      && this.activeConditionalFormatRulesIntersectRanges(conditionalFormatRanges);

    if (formatPatches.length > 0) {
      this.engine.formatCellPatches(activeSheetId, formatPatches);
    }
    if (borderPatches.length > 0) {
      this.engine.patchBorderEdges(activeSheetId, borderPatches);
    }
    if (shouldClearConditionalFormats) {
      this.engine.clearConditionalFormatRulesInRanges(activeSheetId, conditionalFormatRanges);
    }
  }

  /**
   * Updates the pending border color used by future border applications.
   */
  setNextBorderColor(color: string): void {
    this.set({ nextBorderColor: normalizeBorderColor(color) });
  }

  /**
   * Updates the pending border width used by future border applications.
   */
  setNextBorderWidth(width: number): void {
    this.set({ nextBorderWidth: normalizeBorderWidth(width) });
  }

  /**
   * Updates the pending border line style used by future border applications.
   */
  setNextBorderLineStyle(lineStyle: BorderLineStyle): void {
    this.set({ nextBorderLineStyle: normalizeBorderLineStyle(lineStyle) });
  }

  /**
   * Applies an Excel-style border preset to the current selection.
   */
  applyBorderPreset(preset: BorderPreset): void {
    const units = this.getSelectedCellUnits();
    if (units.length === 0) return;

    const edgePatches = new Map<string, { key: string; owner: ReturnType<typeof getBorderEdgeOwnerForSide>; style: BorderStyle | null }>();
    const nextStyle = createBorderStyle({
      color: this.state.nextBorderColor,
      width: this.state.nextBorderWidth,
      lineStyle: this.state.nextBorderLineStyle,
    });
    const patchSides = (
      bounds: RectBounds,
      sides: Iterable<BorderSide>,
      style: BorderStyle | null,
    ) => {
      for (const side of sides) {
        for (const edge of getBorderEdgeRefsForSide(side, bounds)) {
          const owner = getBorderEdgeOwnerForSide(side);
          const key = createBorderEdgeKey(edge.axis, edge.line, edge.offset);
          edgePatches.set(`${key}:${owner}`, {
            key,
            owner,
            style: style ? { ...style } : null,
          });
        }
      }
    };

    for (const { bounds } of units) {
      if (preset === "none") {
        patchSides(bounds, ALL_BORDER_SIDES, null);
        continue;
      }

      const sides =
        preset === "all"
          ? ALL_BORDER_SIDES
          : getBorderSidesForPreset(
              preset,
              bounds,
              this.getContainingSelectionBounds(bounds),
            );
      if (sides.length === 0) continue;
      patchSides(bounds, sides, nextStyle);
    }

    if (edgePatches.size === 0) return;

    this.withDocumentHistory(() => {
      this.engine.patchBorderEdges(
        this.state.activeSheetId,
        [...edgePatches.values()],
      );
    });
  }

  /**
   * Merges the current rectangular selection, discarding covered cell contents.
   */
  mergeSelection(mode: MergeSelectionMode = "all"): boolean {
    if (this.state.selection.ranges.length !== 1) return false;

    const selectionRange = this.state.selection.ranges[0];
    const bounds = normalizeBounds(getSelectionBounds(this.state.selection));
    const preflight = this.engine.canMergeRange(this.state.activeSheetId, bounds, mode);
    if (!preflight.ok || preflight.changed === false) return false;

    this.withDocumentHistory(() => {
      this.engine.mergeRange(this.state.activeSheetId, bounds, mode);
    });

    if (mode === "all") {
      this.setSelectionFocus(bounds.topLeft);
      this.set({
        selection: this.buildSelectionState(bounds.topLeft, bounds.topLeft),
      });
      return true;
    }

    this.setSelectionFocus(selectionRange.end);
    this.set({
      selection: this.buildSelectionState(selectionRange.start, selectionRange.end),
    });
    return true;
  }

  /**
   * Splits any merged regions touched by the current selection.
   */
  splitSelection(): boolean {
    if (this.state.selection.ranges.length !== 1) return false;

    const bounds = normalizeBounds(getSelectionBounds(this.state.selection));
    if (!this.engine.hasMergeInRange(this.state.activeSheetId, bounds)) return false;

    this.withDocumentHistory(() => {
      this.engine.splitRange(this.state.activeSheetId, bounds);
    });

    this.setSelectionFocus(this.state.selection.ranges[this.state.selection.ranges.length - 1].end);
    this.set({
      selection: this.buildSelectionState(
        this.state.selection.activeCell,
        this.state.selection.ranges[this.state.selection.ranges.length - 1].end,
      ),
    });
    return true;
  }

  /**
   * Activates a cell and immediately enters edit mode.
   */
  doubleClickCell(coord: CellCoord): void {
    this.moveActiveCellTo(coord);
    this.startEditing();
  }

  /**
   * Toggles a text formatting flag across the current selection.
   */
  toggleFormat(kind: "bold" | "italic" | "underline" | "strikethrough"): void {
    const { activeSheetId, selection } = this.state;
    const cell = this.engine.getCellData(
      activeSheetId,
      selection.activeCell.row,
      selection.activeCell.col,
    );
    if (kind === "bold") {
      this.formatSelectedCells({ bold: !cell?.format?.bold });
    } else if (kind === "italic") {
      this.formatSelectedCells({ italic: !cell?.format?.italic });
    } else if (kind === "underline") {
      this.formatSelectedCells({ underline: !cell?.format?.underline });
    } else {
      this.formatSelectedCells({ strikethrough: !cell?.format?.strikethrough });
    }
  }

  /**
   * Restores the previous document snapshot from session history.
   */
  undo(): void {
    undoHistory(
      () => this.getHistoryState(),
      (history) => this.setHistoryState(history),
      (document) => this.engine.replaceDocument(document),
    );
  }

  /**
   * Reapplies a document snapshot that was previously undone.
   */
  redo(): void {
    redoHistory(
      () => this.getHistoryState(),
      (history) => this.setHistoryState(history),
      (document) => this.engine.replaceDocument(document),
    );
  }

  /**
   * Creates a new sheet and switches the session to it.
   */
  addSheet(): void {
    const id = this.engine.addSheet();
    this.setSelectionFocus({ row: 0, col: 0 }, id);
    this.set({
      activeSheetId: id,
      selection: this.buildSelectionState({ row: 0, col: 0 }, { row: 0, col: 0 }, id),
      ...this.resetEditingState(id),
    });
  }

  /**
   * Removes a sheet and resets selection if it was active or being edited.
   */
  removeSheet(sheetId: string): void {
    const document = this.engine.getState();
    const fallbackSheetId =
      document.sheetOrder.find((id) => id !== sheetId) ?? this.state.activeSheetId;

    const removed = this.engine.removeSheet(sheetId);
    if (!removed) return;

    if (this.state.activeSheetId === sheetId || this.state.editingSheetId === sheetId) {
      this.setSelectionFocus({ row: 0, col: 0 }, fallbackSheetId);
      this.set({
        activeSheetId: fallbackSheetId,
        selection: this.buildSelectionState(
          { row: 0, col: 0 },
          { row: 0, col: 0 },
          fallbackSheetId,
        ),
        ...this.resetEditingState(fallbackSheetId),
      });
    }
  }

  /**
   * Renames a sheet and keeps the in-progress formula editor value in sync.
   */
  renameSheet(sheetId: string, name: string): void {
    const sheet = this.engine.getSheet(sheetId);
    if (!sheet) return;

    const previousName = sheet.name;
    const nextName = name.trim();
    const changed = this.engine.renameSheet(sheetId, name);
    if (!changed || !nextName) return;

    const nextEditValue = renameSheetRefsInFormula(
      this.state.editValue,
      previousName,
      nextName,
      {
        locale: this.engine.getLocale(),
        decimalSeparator: this.engine.getSettings().decimalSeparator,
      },
    );
    if (nextEditValue !== this.state.editValue) {
      this.set({
        editValue: nextEditValue,
        editCursorPos: Math.min(this.state.editCursorPos, nextEditValue.length),
        editorSelectionStart: Math.min(
          this.state.editorSelectionStart,
          nextEditValue.length,
        ),
        editorSelectionEnd: Math.min(
          this.state.editorSelectionEnd,
          nextEditValue.length,
        ),
      });
    }
  }

  /**
   * Switches the active sheet, preserving formula reference mode when editing.
   */
  setActiveSheet(sheetId: string): void {
    if (!this.engine.getSheet(sheetId)) return;
    if (this.isFormulaMode()) {
      this.set({ activeSheetId: sheetId });
      return;
    }

    this.setSelectionFocus({ row: 0, col: 0 }, sheetId);
    this.set({
      activeSheetId: sheetId,
      selection: this.buildSelectionState({ row: 0, col: 0 }, { row: 0, col: 0 }, sheetId),
      ...this.resetEditingState(sheetId),
    });
  }

  /**
   * Sets the width of a column on the active sheet.
   */
  setColumnWidth(col: number, width: number): void {
    this.engine.setColumnWidth(this.state.activeSheetId, col, width);
  }

  /**
   * Sets the height of a row on the active sheet.
   */
  setRowHeight(row: number, height: number): void {
    this.engine.setRowHeight(this.state.activeSheetId, row, height);
  }

  hideRows(): boolean {
    if (this.state.editingCell || this.isFormulaMode()) return false;

    const { cols } = this.engine.getState().config;
    const rowBounds = this.getWholeRowSelectionBounds();
    const startRow = rowBounds?.topLeft.row ?? this.state.selection.activeCell.row;
    const rowCount = rowBounds ? rowBounds.bottomRight.row - rowBounds.topLeft.row + 1 : 1;
    let hidden = false;
    this.withDocumentHistory(() => {
      hidden = this.engine.hideRows(this.state.activeSheetId, startRow, rowCount);
    });
    if (!hidden) return false;

    const nextRow = this.findNearestVisibleAxisIndex("row", startRow);
    if (rowBounds) {
      this.setSelectionFocus({ row: nextRow, col: 0 });
      this.set({
        selection: this.buildSelectionState(
          { row: nextRow, col: 0 },
          { row: nextRow, col: cols - 1 },
        ),
      });
      return true;
    }

    const nextActiveCell = {
      row: nextRow,
      col: this.state.selection.activeCell.col,
    };
    this.setSelectionFocus(nextActiveCell);
    this.set({
      selection: this.buildSelectionState(nextActiveCell, nextActiveCell),
    });
    return true;
  }

  showHiddenRows(): boolean {
    if (this.state.editingCell || this.isFormulaMode()) return false;

    const { cols } = this.engine.getState().config;
    const rowBounds = this.getWholeRowSelectionBounds();
    if (!rowBounds) return false;

    const segments = this.getAdjacentHiddenSegments(
      "row",
      rowBounds.topLeft.row,
      rowBounds.bottomRight.row,
      this.state.activeSheetId,
      "manual",
    );
    if (segments.length === 0) return false;

    let shown = false;
    this.withDocumentHistory(() => {
      for (const segment of segments) {
        shown = this.engine.showRows(
          this.state.activeSheetId,
          segment.start,
          segment.count,
        ) || shown;
      }
    });
    if (!shown) return false;

    this.setSelectionFocus({ row: rowBounds.topLeft.row, col: 0 });
    this.set({
      selection: this.buildSelectionState(
        { row: rowBounds.topLeft.row, col: 0 },
        { row: rowBounds.bottomRight.row, col: cols - 1 },
      ),
    });
    return true;
  }

  getFilterHeaderModel(
    visibleColStart: number,
    visibleColEnd: number,
    resolveDisplayText: FilterCellDisplayResolver,
  ): FilterHeaderModel | null {
    const sheet = this.engine.getSheet(this.state.activeSheetId);
    if (!sheet?.filters) return null;

    const bounds = normalizeBounds(sheet.filters.range);
    const startCol = Math.max(bounds.topLeft.col, visibleColStart);
    const endCol = Math.min(bounds.bottomRight.col, visibleColEnd);
    const columns: FilterHeaderColumnModel[] = [];

    for (let col = startCol; col <= endCol; col += 1) {
      const headerCell = sheet.cells[cellKey(bounds.topLeft.row, col)];
      columns.push({
        col,
        headerLabel: resolveDisplayText(headerCell) || colToLetter(col),
        filtered: !!sheet.filters.criteria[col],
      });
    }

    return { bounds, columns };
  }

  getFilterHeaderMenuModel(
    col: number,
    resolveDisplayText: FilterCellDisplayResolver,
    blanksLabel = "Blanks",
  ): FilterHeaderMenuModel | null {
    const sheet = this.engine.getSheet(this.state.activeSheetId);
    if (!sheet?.filters) return null;

    const bounds = normalizeBounds(sheet.filters.range);
    if (col < bounds.topLeft.col || col > bounds.bottomRight.col) return null;

    const optionsByKey = new Map<string, FilterHeaderOption>();
    for (let row = bounds.topLeft.row + 1; row <= bounds.bottomRight.row; row += 1) {
      const cell = sheet.cells[cellKey(row, col)];
      const criterion = criterionForCell(cell);
      const key = getWorksheetFilterCriterionKey(criterion);
      const existing = optionsByKey.get(key);
      if (existing) {
        existing.count += 1;
        continue;
      }

      optionsByKey.set(key, {
        key,
        label: criterion.type === "blank"
          ? blanksLabel
          : resolveDisplayText(cell) || ("value" in criterion ? String(criterion.value) : blanksLabel),
        count: 1,
        criterion,
      });
    }
    const options = sortFilterHeaderOptions([...optionsByKey.values()]);

    const activeCriterion = sheet.filters.criteria[col];
    const colorOptionsByKey = new Map<string, FilterHeaderColorOption>();
    for (let row = bounds.topLeft.row + 1; row <= bounds.bottomRight.row; row += 1) {
      const cell = sheet.cells[cellKey(row, col)];
      (["bgColor", "textColor"] as const).forEach((target) => {
        const color = getCellColorValue(cell, target);
        if (!color) return;
        const key = `${target}:${color}`;
        if (!colorOptionsByKey.has(key)) {
          colorOptionsByKey.set(key, {
            key,
            target,
            color,
          });
        }
      });
    }

    if (activeCriterion?.type === "color") {
      const color = activeCriterion.color?.toLowerCase();
      if (color) {
        const key = `${activeCriterion.target}:${color}`;
        if (!colorOptionsByKey.has(key)) {
          colorOptionsByKey.set(key, {
            key,
            target: activeCriterion.target,
            color,
          });
        }
      }
    }

    const colorOptions = sortFilterHeaderColorOptions([...colorOptionsByKey.values()]);
    const activeSort = sheet.filters.sort?.col === col ? sheet.filters.sort : undefined;

    return {
      options,
      sortColorOptions: colorOptions,
      filterColorOptions: colorOptions,
      columnValueType: inferFilterColumnValueType(sheet, bounds, col, options, activeCriterion),
      activeCriterion,
      activeSort,
    };
  }

  getFilterConditionOperators(
    columnValueType: FilterColumnValueType,
  ): FilterMenuConditionOperator[] {
    return getFilterMenuConditionOperators(columnValueType);
  }

  filterConditionOperatorNeedsValue(operator: FilterMenuConditionOperatorKey): boolean {
    return filterMenuConditionOperatorNeedsValue(operator);
  }

  getDefaultFilterConditionValueOperator(
    columnValueType: FilterColumnValueType,
  ): FilterMenuConditionOperator {
    return getDefaultFilterMenuConditionValueOperator(columnValueType);
  }

  getDefaultFilterMenuSelectedKeys(options: FilterHeaderOption[]): Set<string> {
    return buildDefaultFilterMenuSelection(options);
  }

  getInitialFilterMenuDraftState(
    options: FilterHeaderOption[],
    filterColorOptions: FilterHeaderColorOption[],
    columnValueType: FilterColumnValueType,
    activeCriterion?: WorksheetFilterCriterion,
  ): FilterMenuDraftState {
    const settings = this.engine.getSettings();
    return getInitialWorksheetFilterMenuDraftState(
      options,
      filterColorOptions,
      columnValueType,
      this.engine.getLocale(),
      settings.dateOrderPreference,
      activeCriterion,
    );
  }

  isFilterConditionReady(draft: FilterMenuConditionDraft): boolean {
    return isFilterMenuConditionReady(draft);
  }

  buildFilterMenuCriterion(
    draft: FilterMenuDraftInput,
    options: FilterHeaderOption[],
    filterColorOptions: FilterHeaderColorOption[],
    columnValueType: FilterColumnValueType,
  ): WorksheetFilterCriterion | null | undefined {
    const settings = this.engine.getSettings();
    return buildFilterMenuCriterionFromDraft(
      draft,
      options,
      filterColorOptions,
      columnValueType,
      this.engine.getLocale(),
      settings.dateOrderPreference,
      settings.decimalSeparator,
      settings.thousandsSeparator,
    );
  }

  areFilterCriteriaEqual(
    left: WorksheetFilterCriterion | null | undefined,
    right: WorksheetFilterCriterion | null | undefined,
  ): boolean {
    return areWorksheetFilterCriteriaEqual(left, right);
  }

  canCreateRangeFilter(): boolean {
    const { activeSheetId, selection } = this.state;
    return canCreateRangeFilterFromSelection(
      this.engine.getSheet(activeSheetId),
      selection,
      this.engine.getState().config,
    );
  }

  createRangeFilterFromSelection(): boolean {
    const sheet = this.engine.getSheet(this.state.activeSheetId);
    const bounds = sheet
      ? getCreatableRangeFilterBounds(sheet, this.state.selection, this.engine.getState().config)
      : null;
    if (!sheet || !bounds) return false;

    return this.applyRangeFilter(bounds, {});
  }

  canFilterBySelectedCellValue(): boolean {
    const sheet = this.engine.getSheet(this.state.activeSheetId);
    if (!sheet) return false;
    return !!getSelectedCellFilterRequest(
      sheet,
      this.state.selection,
      this.engine.getState().config,
    );
  }

  filterBySelectedCellValue(): boolean {
    const sheet = this.engine.getSheet(this.state.activeSheetId);
    if (!sheet) return false;

    const request = getSelectedCellFilterRequest(
      sheet,
      this.state.selection,
      this.engine.getState().config,
    );
    if (!request) return false;

    return this.applyRangeFilter(request.bounds, {
      [request.col]: request.criterion,
    });
  }

  applyRangeFilter(
    bounds: RectBounds,
    criteria: Record<number, WorksheetFilterCriterion>,
  ): boolean {
    if (this.state.editingCell || this.isFormulaMode()) return false;

    let applied = false;
    this.withDocumentHistory(() => {
      applied = this.engine.applyRangeFilter(
        this.state.activeSheetId,
        bounds,
        criteria,
      );
    });

    return applied;
  }

  sortFilterRangeByColumn(
    sortCol: number,
    order: "asc" | "desc" = "asc",
  ): boolean {
    if (this.state.editingCell || this.isFormulaMode()) return false;

    let sorted = false;
    this.withDocumentHistory(() => {
      sorted = this.engine.sortFilterByColumn(
        this.state.activeSheetId,
        sortCol,
        order,
      );
    });

    return sorted;
  }

  sortRangeByColumn(
    bounds: RectBounds,
    sortCol: number,
    order: "asc" | "desc" = "asc",
  ): boolean {
    if (this.state.editingCell || this.isFormulaMode()) return false;

    let sorted = false;
    this.withDocumentHistory(() => {
      sorted = this.engine.sortRangeByColumn(
        this.state.activeSheetId,
        bounds,
        sortCol,
        order,
      );
    });

    return sorted;
  }

  sortFilterRangeByColor(
    sortCol: number,
    target: WorksheetColorTarget,
    color?: string,
  ): boolean {
    if (this.state.editingCell || this.isFormulaMode()) return false;

    let sorted = false;
    this.withDocumentHistory(() => {
      sorted = this.engine.sortFilterByColor(
        this.state.activeSheetId,
        sortCol,
        target,
        color,
      );
    });

    return sorted;
  }

  sortRangeByColor(
    bounds: RectBounds,
    sortCol: number,
    target: WorksheetColorTarget,
    color?: string,
  ): boolean {
    if (this.state.editingCell || this.isFormulaMode()) return false;

    let sorted = false;
    this.withDocumentHistory(() => {
      sorted = this.engine.sortRangeByColor(
        this.state.activeSheetId,
        bounds,
        sortCol,
        target,
        color,
      );
    });

    return sorted;
  }

  setFilterColumnCriterion(
    col: number,
    criterion: WorksheetFilterCriterion,
  ): boolean {
    if (this.state.editingCell || this.isFormulaMode()) return false;

    let updated = false;
    this.withDocumentHistory(() => {
      updated = this.engine.setFilterColumnCriterion(
        this.state.activeSheetId,
        col,
        criterion,
      );
    });

    return updated;
  }

  clearFilterColumn(col: number): boolean {
    if (this.state.editingCell || this.isFormulaMode()) return false;

    let cleared = false;
    this.withDocumentHistory(() => {
      cleared = this.engine.clearFilterColumnCriterion(
        this.state.activeSheetId,
        col,
      );
    });

    return cleared;
  }

  canClearRangeFilters(): boolean {
    const sheet = this.engine.getSheet(this.state.activeSheetId);
    return !!sheet?.filters || Object.keys(sheet?.filteredRows ?? {}).length > 0;
  }

  clearRangeFilters(): boolean {
    if (this.state.editingCell || this.isFormulaMode()) return false;

    let cleared = false;
    this.withDocumentHistory(() => {
      cleared = this.engine.clearRangeFilters(this.state.activeSheetId);
    });

    return cleared;
  }

  reapplyRangeFilters(): boolean {
    if (this.state.editingCell || this.isFormulaMode()) return false;
    return this.engine.reapplyRangeFilters(this.state.activeSheetId);
  }

  hideColumns(): boolean {
    if (this.state.editingCell || this.isFormulaMode()) return false;

    const { rows } = this.engine.getState().config;
    const columnBounds = this.getWholeColumnSelectionBounds();
    const startCol = columnBounds?.topLeft.col ?? this.state.selection.activeCell.col;
    const columnCount = columnBounds ? columnBounds.bottomRight.col - columnBounds.topLeft.col + 1 : 1;
    let hidden = false;
    this.withDocumentHistory(() => {
      hidden = this.engine.hideColumns(this.state.activeSheetId, startCol, columnCount);
    });
    if (!hidden) return false;

    const nextCol = this.findNearestVisibleAxisIndex("column", startCol);
    if (columnBounds) {
      this.setSelectionFocus({ row: 0, col: nextCol });
      this.set({
        selection: this.buildSelectionState(
          { row: 0, col: nextCol },
          { row: rows - 1, col: nextCol },
        ),
      });
      return true;
    }

    const nextActiveCell = {
      row: this.state.selection.activeCell.row,
      col: nextCol,
    };
    this.setSelectionFocus(nextActiveCell);
    this.set({
      selection: this.buildSelectionState(nextActiveCell, nextActiveCell),
    });
    return true;
  }

  showHiddenColumns(): boolean {
    if (this.state.editingCell || this.isFormulaMode()) return false;

    const { rows } = this.engine.getState().config;
    const columnBounds = this.getWholeColumnSelectionBounds();
    if (!columnBounds) return false;

    const segments = this.getAdjacentHiddenSegments(
      "column",
      columnBounds.topLeft.col,
      columnBounds.bottomRight.col,
    );
    if (segments.length === 0) return false;

    let shown = false;
    this.withDocumentHistory(() => {
      for (const segment of segments) {
        shown = this.engine.showColumns(
          this.state.activeSheetId,
          segment.start,
          segment.count,
        ) || shown;
      }
    });
    if (!shown) return false;

    this.setSelectionFocus({ row: 0, col: columnBounds.topLeft.col });
    this.set({
      selection: this.buildSelectionState(
        { row: 0, col: columnBounds.topLeft.col },
        { row: rows - 1, col: columnBounds.bottomRight.col },
      ),
    });
    return true;
  }

  insertRowsAbove(): boolean {
    if (this.state.editingCell || this.isFormulaMode()) return false;

    const { cols } = this.engine.getState().config;
    const rowBounds = this.getWholeRowSelectionBounds();
    const startRow = rowBounds?.topLeft.row ?? this.state.selection.activeCell.row;
    const rowCount = rowBounds ? rowBounds.bottomRight.row - rowBounds.topLeft.row + 1 : 1;
    let inserted = false;
    this.withDocumentHistory(() => {
      inserted = this.engine.insertRows(this.state.activeSheetId, startRow, rowCount);
    });
    if (!inserted) return false;

    if (rowBounds) {
      this.setSelectionFocus({ row: startRow, col: 0 });
      this.set({
        selection: this.buildSelectionState(
          { row: startRow, col: 0 },
          { row: Math.min(startRow + rowCount - 1, this.engine.getState().config.rows - 1), col: cols - 1 },
        ),
      });
      return true;
    }

    const nextActiveCell = { row: startRow, col: this.state.selection.activeCell.col };
    this.setSelectionFocus(nextActiveCell);
    this.set({
      selection: this.buildSelectionState(nextActiveCell, nextActiveCell),
    });
    return true;
  }

  insertRowsBelow(): boolean {
    if (this.state.editingCell || this.isFormulaMode()) return false;

    const { rows, cols } = this.engine.getState().config;
    const rowBounds = this.getWholeRowSelectionBounds();
    const anchorRow = rowBounds?.bottomRight.row ?? this.state.selection.activeCell.row;
    const rowCount = rowBounds ? rowBounds.bottomRight.row - rowBounds.topLeft.row + 1 : 1;
    const startRow = Math.min(anchorRow + 1, rows - 1);
    let inserted = false;
    this.withDocumentHistory(() => {
      inserted = this.engine.insertRows(this.state.activeSheetId, startRow, rowCount);
    });
    if (!inserted) return false;

    if (rowBounds) {
      this.setSelectionFocus({ row: startRow, col: 0 });
      this.set({
        selection: this.buildSelectionState(
          { row: startRow, col: 0 },
          { row: Math.min(startRow + rowCount - 1, rows - 1), col: cols - 1 },
        ),
      });
      return true;
    }

    const nextActiveCell = { row: startRow, col: this.state.selection.activeCell.col };
    this.setSelectionFocus(nextActiveCell);
    this.set({
      selection: this.buildSelectionState(nextActiveCell, nextActiveCell),
    });
    return true;
  }

  deleteRows(): boolean {
    if (this.state.editingCell || this.isFormulaMode()) return false;

    const { rows, cols } = this.engine.getState().config;
    const rowBounds = this.getWholeRowSelectionBounds();
    const startRow = rowBounds?.topLeft.row ?? this.state.selection.activeCell.row;
    const rowCount = rowBounds ? rowBounds.bottomRight.row - rowBounds.topLeft.row + 1 : 1;
    let deleted = false;
    this.withDocumentHistory(() => {
      deleted = this.engine.deleteRows(this.state.activeSheetId, startRow, rowCount);
    });
    if (!deleted) return false;

    if (rowBounds) {
      this.setSelectionFocus({ row: startRow, col: 0 });
      this.set({
        selection: this.buildSelectionState(
          { row: Math.min(startRow, rows - 1), col: 0 },
          {
            row: Math.min(startRow + rowCount - 1, rows - 1),
            col: cols - 1,
          },
        ),
      });
      return true;
    }

    const nextActiveCell = {
      row: Math.min(startRow, rows - 1),
      col: this.state.selection.activeCell.col,
    };
    this.setSelectionFocus(nextActiveCell);
    this.set({
      selection: this.buildSelectionState(nextActiveCell, nextActiveCell),
    });
    return true;
  }

  insertColumnsLeft(): boolean {
    if (this.state.editingCell || this.isFormulaMode()) return false;

    const { rows } = this.engine.getState().config;
    const columnBounds = this.getWholeColumnSelectionBounds();
    const startCol = columnBounds?.topLeft.col ?? this.state.selection.activeCell.col;
    const columnCount = columnBounds ? columnBounds.bottomRight.col - columnBounds.topLeft.col + 1 : 1;
    let inserted = false;
    this.withDocumentHistory(() => {
      inserted = this.engine.insertColumns(this.state.activeSheetId, startCol, columnCount);
    });
    if (!inserted) return false;

    if (columnBounds) {
      this.setSelectionFocus({ row: 0, col: startCol });
      this.set({
        selection: this.buildSelectionState(
          { row: 0, col: startCol },
          { row: rows - 1, col: Math.min(startCol + columnCount - 1, this.engine.getState().config.cols - 1) },
        ),
      });
      return true;
    }

    const nextActiveCell = { row: this.state.selection.activeCell.row, col: startCol };
    this.setSelectionFocus(nextActiveCell);
    this.set({
      selection: this.buildSelectionState(nextActiveCell, nextActiveCell),
    });
    return true;
  }

  insertColumnsRight(): boolean {
    if (this.state.editingCell || this.isFormulaMode()) return false;

    const { rows, cols } = this.engine.getState().config;
    const columnBounds = this.getWholeColumnSelectionBounds();
    const anchorCol = columnBounds?.bottomRight.col ?? this.state.selection.activeCell.col;
    const columnCount = columnBounds ? columnBounds.bottomRight.col - columnBounds.topLeft.col + 1 : 1;
    const startCol = Math.min(anchorCol + 1, cols - 1);
    let inserted = false;
    this.withDocumentHistory(() => {
      inserted = this.engine.insertColumns(this.state.activeSheetId, startCol, columnCount);
    });
    if (!inserted) return false;

    if (columnBounds) {
      this.setSelectionFocus({ row: 0, col: startCol });
      this.set({
        selection: this.buildSelectionState(
          { row: 0, col: startCol },
          { row: rows - 1, col: Math.min(startCol + columnCount - 1, cols - 1) },
        ),
      });
      return true;
    }

    const nextActiveCell = { row: this.state.selection.activeCell.row, col: startCol };
    this.setSelectionFocus(nextActiveCell);
    this.set({
      selection: this.buildSelectionState(nextActiveCell, nextActiveCell),
    });
    return true;
  }

  deleteColumns(): boolean {
    if (this.state.editingCell || this.isFormulaMode()) return false;

    const { rows, cols } = this.engine.getState().config;
    const columnBounds = this.getWholeColumnSelectionBounds();
    const startCol = columnBounds?.topLeft.col ?? this.state.selection.activeCell.col;
    const columnCount = columnBounds ? columnBounds.bottomRight.col - columnBounds.topLeft.col + 1 : 1;
    let deleted = false;
    this.withDocumentHistory(() => {
      deleted = this.engine.deleteColumns(this.state.activeSheetId, startCol, columnCount);
    });
    if (!deleted) return false;

    if (columnBounds) {
      this.setSelectionFocus({ row: 0, col: startCol });
      this.set({
        selection: this.buildSelectionState(
          { row: 0, col: Math.min(startCol, cols - 1) },
          {
            row: rows - 1,
            col: Math.min(startCol + columnCount - 1, cols - 1),
          },
        ),
      });
      return true;
    }

    const nextActiveCell = {
      row: this.state.selection.activeCell.row,
      col: Math.min(startCol, cols - 1),
    };
    this.setSelectionFocus(nextActiveCell);
    this.set({
      selection: this.buildSelectionState(nextActiveCell, nextActiveCell),
    });
    return true;
  }

  /**
   * Copies the current selection into the internal clipboard.
   */
  copy(): void {
    const { selection, activeSheetId } = this.state;
    const sheet = this.engine.getSheet(activeSheetId);
    if (!sheet) return;

    const bounds = getSelectionBounds(selection);
    const cells: SpreadsheetClipboard["cells"] = {};
    const borderEdges: SpreadsheetClipboard["borderEdges"] = {};
    const columnWidths: SpreadsheetClipboard["columnWidths"] = {};
    const conditionalFormats = this.getClipboardConditionalFormatRules(sheet, selection);
    const ranges = this.getRelativeClipboardRanges(selection);
    for (const coord of iterateSelection(selection)) {
      const key = cellKey(coord.row, coord.col);
      const cell = sheet.cells[key];
      const relKey = cellKey(
        coord.row - bounds.topLeft.row,
        coord.col - bounds.topLeft.col,
      );
      cells[relKey] = cell
        ? {
            input: cell.input,
            format: cloneCellFormat(cell.format),
            valueText: cellValueToClipboardText(cell.value),
          }
        : null;
    }

    for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col++) {
      columnWidths[col - bounds.topLeft.col] = sheet.columnWidths[col] ?? null;
    }

    for (const [key, edgeState] of Object.entries(sheet.borderEdges)) {
      if (!isBorderEdgeKeyInBounds(key, bounds)) continue;
      const edge = parseBorderEdgeKey(key);
      if (!edge) continue;
      const relativeKey = translateBorderEdgeKey(
        key,
        -bounds.topLeft.row,
        -bounds.topLeft.col,
      );
      if (!relativeKey) continue;

      const normalized = normalizeBorderEdge(edgeState);
      let relativeEdge = borderEdges[relativeKey];

      for (const owner of ["start", "end"] as const) {
        const contribution = owner === "start"
          ? normalized.start
          : normalized.end;
        if (!contribution) continue;

        const ownerCell = getOwnerCellForBorderEdge(edge, owner);
        if (!ownerCell || !this.isCoordWithinBounds(ownerCell, bounds)) continue;

        relativeEdge = withBorderEdgeContribution(
          relativeEdge,
          owner,
          contribution.style,
          contribution.order,
        ) ?? {};
      }

      if (relativeEdge.start || relativeEdge.end) {
        borderEdges[relativeKey] = relativeEdge;
      }
    }

    this.set({
      clipboard: {
        cells,
        borderEdges,
        conditionalFormats,
        columnWidths,
        ranges,
        bounds,
        sourceSheetId: activeSheetId,
      },
      clipboardMode: "copy",
    });
  }

  /**
   * Marks the copied selection as a cut operation.
   */
  cut(): void {
    this.copy();
    this.set({ clipboardMode: "cut" });
  }

  /**
   * Serializes the current selection's displayed values as TSV text.
   */
  copySelectionAsTSV(): string {
    const { selection, activeSheetId } = this.state;
    const sheet = this.engine.getSheet(activeSheetId);
    if (!sheet) return "";

    const bounds = getSelectionBounds(selection);
    const rows: string[][] = [];

    for (let r = bounds.topLeft.row; r <= bounds.bottomRight.row; r++) {
      const row: string[] = [];
      for (let c = bounds.topLeft.col; c <= bounds.bottomRight.col; c++) {
        const cell = sheet.cells[cellKey(r, c)];
        row.push(cellValueToClipboardText(cell?.value ?? null));
      }
      rows.push(row);
    }

    return stringifyTSV(rows);
  }

  /**
   * Returns a cloned clipboard payload suitable for external paste targets.
   */
  getClipboardPayload(): SpreadsheetClipboardPayload | null {
    const { clipboard, clipboardMode } = this.state;
    if (!clipboard || !clipboardMode) return null;
    return cloneClipboardPayload({ clipboard, clipboardMode });
  }

  /**
   * Pastes raw TSV text into the grid starting at the active cell.
   */
  pasteText(text: string): void {
    const rows = parseTSV(text);
    if (rows.length === 0) return;
    if (rows.length === 1 && rows[0].length === 1 && rows[0][0] === "") return;

    const { activeCell } = this.state.selection;
    const targetBounds = normalizeBounds({
      start: activeCell,
      end: {
        row: activeCell.row + rows.length - 1,
        col: activeCell.col + Math.max(...rows.map((row) => row.length), 1) - 1,
      },
    });
    if (this.engine.hasMergeInRange(this.state.activeSheetId, targetBounds)) return;

    const cellWrites: CellWrite[] = [];
    for (let r = 0; r < rows.length; r++) {
      for (let c = 0; c < rows[r].length; c++) {
        const input = rows[r][c];
        cellWrites.push(input === ""
          ? {
              kind: "delete",
              sheetId: this.state.activeSheetId,
              row: activeCell.row + r,
              col: activeCell.col + c,
            }
          : {
              kind: "input",
              sheetId: this.state.activeSheetId,
              row: activeCell.row + r,
              col: activeCell.col + c,
              input,
            });
      }
    }

    this.withDocumentHistory(() => {
      this.engine.writeCells(cellWrites, { formulaPlan: "rebuild" });
    });

    this.setSelectionFocus(targetBounds.topLeft);
    this.set({
      selection: this.buildSelectionState(targetBounds.topLeft, targetBounds.bottomRight),
    });
  }

  /**
   * Pastes an explicit clipboard payload into the current selection anchor.
   */
  pasteClipboardPayload(payload: SpreadsheetClipboardPayload): void {
    this.applyClipboardPaste(cloneClipboardPayload(payload), true);
  }

  /**
   * Pastes the current internal clipboard contents into the grid.
   */
  paste(): void {
    const payload = this.getClipboardPayload();
    if (!payload) return;
    this.applyClipboardPaste(payload, false);
  }

  /**
   * Pastes a specific clipboard facet into the grid.
   */
  pasteSpecial(mode: SpreadsheetPasteSpecialMode): void {
    const payload = this.getClipboardPayload();
    if (!payload) return;
    this.applyClipboardPaste(payload, false, mode);
  }

  /**
   * Extends the selection with spreadsheet autofill behavior toward a target cell.
   */
  autofillSelectionTo(target: CellCoord): void {
    if (this.state.editingCell) return;
    if (this.state.selection.ranges.length !== 1) return;

    const selectionBounds = normalizeBounds(getSelectionBounds(this.state.selection));
    if (this.engine.hasMergeInRange(this.state.activeSheetId, selectionBounds)) return;

    const plan = this.getAutofillPlan(target);
    if (!plan) return;
    if (this.engine.hasMergeInRange(this.state.activeSheetId, plan.expanded)) return;

    const sheet = this.engine.getSheet(this.state.activeSheetId);
    if (!sheet) return;
    const numeric = this.engine.getNumericBackend();
    const locale = this.engine.getLocale();
    const { dateOrderPreference, decimalSeparator, thousandsSeparator } = this.engine.getSettings();

    const sourceRows = plan.source.bottomRight.row - plan.source.topLeft.row + 1;
    const sourceCols = plan.source.bottomRight.col - plan.source.topLeft.col + 1;
    const isVertical = isAutofillVertical(plan.direction);

    const getSeriesInput = (coord: CellCoord): string | null => {
      if (isVertical) {
        const seriesInputs: ParsedSeriesInput[] = [];
        for (let row = plan.source.topLeft.row; row <= plan.source.bottomRight.row; row++) {
          const value = parseSeriesInput(
            sheet.cells[cellKey(row, coord.col)]?.input,
            numeric,
            locale,
            dateOrderPreference,
            decimalSeparator,
            thousandsSeparator,
          );
          if (value === null) return null;
          seriesInputs.push(value);
        }

        if (!seriesInputs.every((entry) => entry.kind === seriesInputs[0].kind)) return null;
        const kind = seriesInputs[0].kind;
        const values = seriesInputs.map((entry) => entry.value);
        if (!isArithmeticSeries(values, numeric)) return null;

        const step = numeric.sub(values[1], values[0]);
        const distance =
          plan.direction === "down"
            ? coord.row - plan.source.bottomRight.row
            : plan.source.topLeft.row - coord.row;
        const base =
          plan.direction === "down"
            ? values[values.length - 1]
            : values[0];
        const nextValue =
          plan.direction === "down"
            ? numeric.add(base, numeric.mul(step, numeric.fromNumber(distance)))
            : numeric.sub(base, numeric.mul(step, numeric.fromNumber(distance)));
        return formatSeriesValue(
          nextValue,
          numeric,
          kind,
          locale,
          dateOrderPreference,
          decimalSeparator,
          thousandsSeparator,
        );
      }

      const seriesInputs: ParsedSeriesInput[] = [];
      for (let col = plan.source.topLeft.col; col <= plan.source.bottomRight.col; col++) {
        const value = parseSeriesInput(
          sheet.cells[cellKey(coord.row, col)]?.input,
          numeric,
          locale,
          dateOrderPreference,
          decimalSeparator,
          thousandsSeparator,
        );
        if (value === null) return null;
        seriesInputs.push(value);
      }

      if (!seriesInputs.every((entry) => entry.kind === seriesInputs[0].kind)) return null;
      const kind = seriesInputs[0].kind;
      const values = seriesInputs.map((entry) => entry.value);
      if (!isArithmeticSeries(values, numeric)) return null;

      const step = numeric.sub(values[1], values[0]);
      const distance =
        plan.direction === "right"
          ? coord.col - plan.source.bottomRight.col
          : plan.source.topLeft.col - coord.col;
      const base =
        plan.direction === "right"
          ? values[values.length - 1]
          : values[0];
      const nextValue =
        plan.direction === "right"
          ? numeric.add(base, numeric.mul(step, numeric.fromNumber(distance)))
          : numeric.sub(base, numeric.mul(step, numeric.fromNumber(distance)));
      return formatSeriesValue(
        nextValue,
        numeric,
        kind,
        locale,
        dateOrderPreference,
        decimalSeparator,
        thousandsSeparator,
      );
    };

    const cellWrites: CellWrite[] = [];
    for (let row = plan.extension.topLeft.row; row <= plan.extension.bottomRight.row; row++) {
      for (let col = plan.extension.topLeft.col; col <= plan.extension.bottomRight.col; col++) {
        const src = isVertical
          ? {
              row: plan.source.topLeft.row + mod(row - plan.source.topLeft.row, sourceRows),
              col,
            }
          : {
              row,
              col: plan.source.topLeft.col + mod(col - plan.source.topLeft.col, sourceCols),
            };
        const srcCell = sheet.cells[cellKey(src.row, src.col)];
        const seriesInput = getSeriesInput({ row, col });

        if (seriesInput !== null) {
          cellWrites.push({
            kind: "input",
            sheetId: this.state.activeSheetId,
            row,
            col,
            input: seriesInput,
            format: srcCell?.format,
          });
          continue;
        }

        if (!srcCell) {
          cellWrites.push({
            kind: "delete",
            sheetId: this.state.activeSheetId,
            row,
            col,
          });
          continue;
        }

        cellWrites.push({
          kind: "input",
          sheetId: this.state.activeSheetId,
          row,
          col,
          input: translateFormulaReferences(
            srcCell.input,
            row - src.row,
            col - src.col,
          ),
          format: srcCell.format,
        });
      }
    }

    this.withDocumentHistory(() => {
      this.engine.writeCells(cellWrites, { formulaPlan: "rebuild" });
    });

    this.set({
      selection: {
        activeCell: this.state.selection.activeCell,
        ranges: [{ start: plan.expanded.topLeft, end: plan.expanded.bottomRight }],
      },
    });
  }

  /**
   * Inserts a cell reference into the current formula at the cursor position.
   */
  insertFormulaRef(coord: CellCoord): void {
    const target = this.resolveCoord(coord, this.state.activeSheetId);
    const label = this.makeRefLabel(target, this.state.activeSheetId);
    const edit = startFormulaReferenceEdit({
      value: this.state.editValue,
      label,
      selectionStart: this.state.editCursorPos,
      target,
      sheetId: this.state.activeSheetId,
      activeState: this.getFormulaReferenceEditState(),
    });

    this.set({
      editValue: edit.value,
      editCursorPos: edit.cursor,
      ...this.toRuntimeFormulaRefState(edit.referenceState),
      editorSelectionStart: edit.cursor,
      editorSelectionEnd: edit.cursor,
    });
  }

  /**
   * Extends the in-progress formula reference to cover a range.
   */
  extendFormulaRef(coord: CellCoord): void {
    if (!this.state.formulaRefAnchor) return;

    const refSheet = this.state.formulaRefSheetId ?? this.state.activeSheetId;
    const anchor = this.state.formulaRefAnchor;
    const target = this.resolveCoord(coord, refSheet);
    const refText =
      anchor.row === target.row && anchor.col === target.col
        ? this.makeRefLabel(anchor, refSheet)
        : this.makeRangeLabel(anchor, target, refSheet);
    const edit = replaceFormulaReferenceEdit({
      value: this.state.editValue,
      label: refText,
      state: this.getFormulaReferenceEditState(),
      current: target,
    });
    if (!edit) return;

    this.set({
      editValue: edit.value,
      editCursorPos: edit.cursor,
      ...this.toRuntimeFormulaRefState(edit.referenceState),
      editorSelectionStart: edit.cursor,
      editorSelectionEnd: edit.cursor,
    });
  }

  /**
   * Moves the active formula reference cursor, optionally extending a range.
   */
  moveFormulaRef(dRow: number, dCol: number, extend: boolean): void {
    const { rows, cols } = this.engine.getState().config;
    const from = this.state.formulaRefCurrent ?? this.state.editingCell;
    if (!from) return;

    const target = this.resolveCoord({
      row: Math.max(0, Math.min(rows - 1, from.row + dRow)),
      col: Math.max(0, Math.min(cols - 1, from.col + dCol)),
    }, this.state.formulaRefSheetId ?? this.state.activeSheetId);

    if (!this.state.formulaRefAnchor) {
      this.insertFormulaRef(target);
      return;
    }

    if (extend) {
      this.extendFormulaRef(target);
      return;
    }

    const refSheet = this.state.formulaRefSheetId ?? this.state.activeSheetId;
    const label = this.makeRefLabel(target, refSheet);
    const edit = startFormulaReferenceEdit({
      value: this.state.editValue,
      label,
      selectionStart: this.state.editCursorPos,
      target,
      sheetId: refSheet,
      activeState: this.getFormulaReferenceEditState(),
    });

    this.set({
      editValue: edit.value,
      editCursorPos: edit.cursor,
      ...this.toRuntimeFormulaRefState(edit.referenceState),
      editorSelectionStart: edit.cursor,
      editorSelectionEnd: edit.cursor,
    });
  }

  /**
   * Ends formula reference insertion mode while keeping the cursor in place.
   */
  finishFormulaRef(): void {
    this.set({
      formulaRefAnchor: null,
      formulaRefCurrent: null,
      formulaRefSheetId: null,
      editorSelectionStart: this.state.editCursorPos,
      editorSelectionEnd: this.state.editCursorPos,
    });
  }

  /**
   * Returns the active worksheet.
   */
  getActiveSheet() {
    return this.engine.getSheet(this.state.activeSheetId)!;
  }

  /**
   * Returns the stored cell data for a coordinate, if present.
   */
  getCellData(sheetId: string, row: number, col: number) {
    return this.engine.getCellData(sheetId, row, col);
  }
}

function shallowEqualSessionState(a: SessionState, b: SessionState): boolean {
  return (
    a.activeSheetId === b.activeSheetId &&
    a.selection === b.selection &&
    a.editingCell === b.editingCell &&
    a.editingSheetId === b.editingSheetId &&
    a.editValue === b.editValue &&
    a.editCursorPos === b.editCursorPos &&
    a.formulaRefAnchor === b.formulaRefAnchor &&
    a.formulaRefCurrent === b.formulaRefCurrent &&
    a.formulaRefSheetId === b.formulaRefSheetId &&
    a.formulaRefInsertPos === b.formulaRefInsertPos &&
    a.formulaRefLength === b.formulaRefLength &&
    a.undoStack === b.undoStack &&
    a.redoStack === b.redoStack &&
    a.clipboard === b.clipboard &&
    a.clipboardMode === b.clipboardMode &&
    a.nextBorderColor === b.nextBorderColor &&
    a.nextBorderWidth === b.nextBorderWidth &&
    a.nextBorderLineStyle === b.nextBorderLineStyle &&
    a.editorSelectionStart === b.editorSelectionStart &&
    a.editorSelectionEnd === b.editorSelectionEnd
  );
}

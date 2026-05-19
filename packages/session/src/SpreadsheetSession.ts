import {
  SPREADSHEET_CLIPBOARD_MIME,
  cellValueToClipboardText,
  type SpreadsheetClipboard,
  type SpreadsheetClipboardInsertShift,
  type SpreadsheetClipboardPayload,
  type SpreadsheetPasteSpecialMode,
} from "./clipboard";
import { getStableCellData } from "./cell-data";
import {
  createConditionalFormatEvaluationCache,
  getEffectiveCellData as resolveEffectiveCellData,
  type ConditionalFormatEvaluationCache,
  type ConditionalFormatEvaluationOptions,
} from "@msheet/conditional-formatting";
import { cellKey, colToLetter, coordToLabel } from "@msheet/core/cell-address";
import { createSelection, getSelectionBounds, iterateSelection } from "@msheet/core/selection";
import { findNamedRangeForBounds } from "@msheet/core/named-ranges";
import type {
  BorderLineStyle,
  BorderStyle,
  CellCoord,
  CellData,
  CellFormat,
  CellWrapStyle,
  CellRange,
  CellValue,
  ConditionalFormatCondition,
  ConditionalFormatRule,
  SelectionRange,
  SelectionState,
  SpreadsheetTable,
  SpreadsheetTableStyleOptions,
  SpreadsheetTableTotalRowCommand,
  SpreadsheetTableTotalFunction,
  WorksheetColorTarget,
  WorksheetFilterCriterion,
  WorksheetFilterTarget,
} from "@msheet/core/types";
import { DEFAULT_CELL_FONT_SIZE } from "@msheet/core/cell-format";
import type {
  CellWrite,
  CreateSpreadsheetTableOptions,
  SpreadsheetFindErrorCode,
  SpreadsheetFindMatch,
  SpreadsheetFindNextResult,
  SpreadsheetFindOptions,
  SpreadsheetGoToErrorCode,
  SpreadsheetGoToResult,
  SpreadsheetGoToTarget,
  SpreadsheetSpecialCellOptions,
  SpreadsheetSpecialCellValueType,
  SpreadsheetSpecialCellKind,
  SpreadsheetDocumentState,
  SpreadsheetEngine,
  SpreadsheetSettings,
  SpreadsheetTableRemoveDuplicatesResult,
  SpreadsheetTableSortKey,
  SpreadsheetTableSortResult,
} from "@msheet/workbook";
import {
  replaceSpreadsheetFindText,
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
  withHistoryResult,
  undo as undoHistory,
  redo as redoHistory,
} from "./history";
import { resolveFormulaDialect } from "@msheet/formula/dialect";
import {
  applyFormulaAutocompleteSuggestion,
  applyFormulaSignatureOption as applyFormulaSignatureHelpOption,
  buildFormulaRangeReferenceLabel,
  buildFormulaReferenceLabel,
  createInactiveFormulaReferenceEditState,
  extractFormulaRefs,
  getFormulaAutocomplete,
  getFormulaExpression,
  getFormulaInputParts,
  getLocalizedCellEditorInput,
  getFormulaSignatureHelp,
  isFormulaReferenceInput,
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
  hasBorderEdgesInBounds,
  normalizeBorderColor,
  normalizeBorderLineStyle,
  normalizeBorderWidth,
  type BorderPreset,
  type BorderSide,
} from "@msheet/core/borders";
import type { NumericBackend, NumericValue } from "@msheet/core/numeric";
import {
  formatNumericForDisplay,
  numericToApproxNumber,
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
import {
  isCoordInBounds,
  isSingleCellBounds,
  normalizeBounds,
  type RectBounds,
} from "@msheet/core/bounds";
import {
  findSpreadsheetTableByName,
  getSpreadsheetTableBounds,
  getSpreadsheetTableDataBodyBounds,
  getSpreadsheetTableTotalRowBounds,
  getSpreadsheetTableVisibleBounds,
  normalizeSpreadsheetTableStyleOptions,
  normalizeSpreadsheetTableNameKey,
} from "@msheet/core/tables";
import { worksheetFilterTargetsEqual } from "@msheet/core/worksheet-filters";
import type { StructuredReferenceNode } from "@msheet/formula/ast";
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
  type FilterHeaderMenuCommand,
  type FilterHeaderMenuCommandModel,
  type FilterHeaderMenuBaseModel,
  type FilterHeaderMenuDraftModel,
  type FilterHeaderMenuModel,
  type FilterHeaderModel,
  type FilterHeaderOption,
  type FilterMenuConditionDraft,
  type FilterMenuConditionOperatorModel,
  type FilterMenuConditionOperator,
  type FilterMenuConditionOperatorKey,
  type FilterMenuDraftInput,
  type FilterMenuDraftState,
} from "./filter-menu";
import {
  createCellDisplayResolver as createCellDisplayResolverForSettings,
  getCellDisplayTextAlign as getResolvedCellDisplayTextAlign,
  getCellDisplayTextColor as getResolvedCellDisplayTextColor,
  type CellDisplayResolver,
  type FormattedCellDisplay,
} from "./cell-display";
import {
  conditionalFormatRulesIntersectRanges as doConditionalFormatRulesIntersectRanges,
  formatConditionalFormatRanges as formatConditionalFormatRangeList,
  parseConditionalFormatRangeText as parseConditionalFormatRangeTextValue,
  normalizeConditionalFormatRanges as normalizeConditionalFormatRangesForGrid,
} from "./conditional-format-ranges";
import {
  formatConditionalFormulaReferenceRanges as formatConditionalFormulaReferenceRangeList,
  getConditionalFormatRangeHighlightRefs as buildConditionalFormatRangeHighlightRefs,
  getConditionalFormulaHighlightRefs as buildConditionalFormulaHighlightRefs,
  localizeConditionalFormulaForUi as localizeConditionalFormulaInputForUi,
  normalizeConditionalFormulaInputForUi as normalizeConditionalFormulaInputValueForUi,
  startConditionalFormulaReferenceEdit as startConditionalFormulaReferenceEditValue,
} from "./conditional-format-formulas";
import {
  isValidConditionalFormatCondition as validateConditionalFormatCondition,
  normalizeConditionalFormatRuleFormat as normalizeConditionalFormatFormat,
} from "./conditional-format-validation";
import {
  buildFilterHeaderMenuModelForRegion,
  buildFilterHeaderMenuModel,
  buildFilterHeaderModels,
  buildFilterHeaderModel,
} from "./filter-header-model";
import {
  DISPLAY_FORMAT_PERCENT_VALUE,
  getCurrencyDisplayFormatValue,
  getResolvedCurrencySymbol,
  stepDisplayFormatDecimalPlaces,
} from "./display-format-menu";
import {
  createGridContextMenuModel,
  type GridContextMenuCommand,
  type GridContextMenuKind,
  type GridContextMenuModel,
} from "./grid-context-menu-model";
import * as clipboardActions from "./clipboard-actions";
import * as filterActions from "./filter-actions";
import * as structuralActions from "./structural-actions";

export type Direction = "up" | "down" | "left" | "right";
export type SpreadsheetGoToSpecialKind =
  | "currentRegion"
  | "lastCell"
  | "visibleCellsOnly"
  | SpreadsheetSpecialCellKind;

export type SpreadsheetGoToSpecialOptions = SpreadsheetSpecialCellOptions;
export type SpreadsheetGoToCommand =
  | {
      kind: "goTo";
      target: string;
    }
  | {
      kind: "goToSpecial";
      options?: SpreadsheetGoToSpecialOptions;
      specialKind: SpreadsheetGoToSpecialKind;
    };
export interface SpreadsheetGoToDialogViewModel {
  namedRangeNames: string[];
  recentTargets: string[];
}
export type SpreadsheetNameBoxCommand = {
  kind: "commitNameBoxValue";
  value: string;
};
export type SpreadsheetNameBoxCommitMode =
  | "defineNamedRange"
  | "goTo"
  | "noop";
export type SpreadsheetNameBoxCommitResult =
  | {
      ok: true;
      mode: SpreadsheetNameBoxCommitMode;
    }
  | {
      ok: false;
      code: SpreadsheetGoToErrorCode;
    };
export type SpreadsheetFindSessionOptions = Omit<SpreadsheetFindOptions, "sheetId" | "startAfter">;
export type SpreadsheetReplaceSessionOptions =
  Omit<SpreadsheetFindSessionOptions, "lookIn"> & {
    replacement: string;
  };
export type SpreadsheetReplaceResult =
  | {
      ok: true;
      match: SpreadsheetFindMatch;
      replacementCount: number;
    }
  | {
      ok: false;
      code: SpreadsheetFindErrorCode;
    };
export type SpreadsheetReplaceAllResult =
  | {
      ok: true;
      replacementCount: number;
    }
  | {
      ok: false;
      code: SpreadsheetFindErrorCode;
    };
export type SpreadsheetFindDialogCommand =
  | {
      kind: "findAll";
      options: SpreadsheetFindSessionOptions;
    }
  | {
      kind: "findNext";
      options: SpreadsheetFindSessionOptions;
    }
  | {
      kind: "replaceAll";
      options: SpreadsheetReplaceSessionOptions;
    }
  | {
      kind: "replaceMatch";
      match: SpreadsheetFindMatch;
      options: SpreadsheetReplaceSessionOptions;
    }
  | {
      kind: "replaceNext";
      options: SpreadsheetReplaceSessionOptions;
    }
  | {
      kind: "selectFindMatch";
      match: SpreadsheetFindMatch;
    };
export type SpreadsheetFindDialogCommandResult<
  T extends SpreadsheetFindDialogCommand = SpreadsheetFindDialogCommand,
> = T extends { kind: "findAll" }
  ? SpreadsheetFindMatch[]
  : T extends { kind: "findNext" }
    ? SpreadsheetFindNextResult
    : T extends { kind: "replaceAll" }
      ? SpreadsheetReplaceAllResult
      : T extends { kind: "replaceMatch" | "replaceNext" }
        ? SpreadsheetReplaceResult
        : T extends { kind: "selectFindMatch" }
          ? boolean
          : never;

export type SpreadsheetCreateTableErrorCode =
  | SpreadsheetGoToErrorCode
  | "invalidTableRange";

export type SpreadsheetCreateTableResult =
  | {
      ok: true;
      table: SpreadsheetTable;
    }
  | {
      ok: false;
      code: SpreadsheetCreateTableErrorCode;
    };

export interface SpreadsheetCreateTableCommand {
  kind: "createTableFromReference";
  hasHeaders: boolean;
  reference: string;
}

interface ActiveTableBodyRowContext {
  table: SpreadsheetTable;
  bodyStartRow: number;
  rowIndex: number;
  rowCount: number;
}

interface ActiveTableColumnContext {
  table: SpreadsheetTable;
  columnIndex: number;
  columnCount: number;
}

interface ActiveTableTabContext {
  table: SpreadsheetTable;
  tableBounds: RectBounds;
  dataBodyBounds: RectBounds;
}

const GO_TO_SPECIAL_CELL_LABELS: Record<SpreadsheetSpecialCellKind, string> = {
  blanks: "Blanks",
  constants: "Constants",
  formulas: "Formulas",
  errors: "Errors",
};

function isSpecialCellPredicateKind(
  kind: SpreadsheetGoToSpecialKind,
): kind is SpreadsheetSpecialCellKind {
  return (
    kind === "blanks"
    || kind === "constants"
    || kind === "formulas"
    || kind === "errors"
  );
}

function stripFormulaPrefix(input: string): string {
  return input.trim().replace(/^=/, "").trim();
}

function formatAbsoluteCoordLabel(coord: CellCoord): string {
  return `$${colToLetter(coord.col)}$${coord.row + 1}`;
}

function formatAbsoluteRangeLabel(bounds: RectBounds): string {
  const normalized = normalizeBounds(bounds);
  const start = formatAbsoluteCoordLabel(normalized.topLeft);
  const end = formatAbsoluteCoordLabel(normalized.bottomRight);
  return start === end ? start : `${start}:${end}`;
}

function cellsForBounds(bounds: RectBounds): CellCoord[] {
  const cells: CellCoord[] = [];
  for (let row = bounds.topLeft.row; row <= bounds.bottomRight.row; row += 1) {
    for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
      cells.push({ row, col });
    }
  }
  return cells;
}

function findCurrentStructuredReferenceTable(
  tables: Record<string, SpreadsheetTable>,
  currentSheetId: string,
  currentCell: CellCoord | undefined,
): SpreadsheetTable | undefined {
  if (!currentCell) return undefined;

  return Object.values(tables).find((table) => {
    if (table.sheetId !== currentSheetId) return false;
    const visibleBounds = getSpreadsheetTableVisibleBounds(table);
    return !!visibleBounds && isCoordInBounds(visibleBounds, currentCell);
  });
}

function resolveStructuredReferenceColumnIndex(
  table: SpreadsheetTable,
  columnName: string,
): number {
  const key = normalizeSpreadsheetTableNameKey(columnName);
  return table.columns.findIndex((column) =>
    normalizeSpreadsheetTableNameKey(column.name) === key
  );
}

function resolveStructuredReferenceColumnBounds(
  table: SpreadsheetTable,
  baseBounds: RectBounds,
  columnNames: readonly string[],
): RectBounds | null {
  if (columnNames.length === 0) return baseBounds;

  const indexes = columnNames.map((name) => resolveStructuredReferenceColumnIndex(table, name));
  if (indexes.some((index) => index < 0)) return null;

  const tableBounds = getSpreadsheetTableBounds(table);
  const startCol = tableBounds.topLeft.col + Math.min(...indexes);
  const endCol = tableBounds.topLeft.col + Math.max(...indexes);
  if (startCol > baseBounds.bottomRight.col || endCol < baseBounds.topLeft.col) {
    return null;
  }

  return {
    topLeft: {
      row: baseBounds.topLeft.row,
      col: Math.max(startCol, baseBounds.topLeft.col),
    },
    bottomRight: {
      row: baseBounds.bottomRight.row,
      col: Math.min(endCol, baseBounds.bottomRight.col),
    },
  };
}

function getStructuredReferenceAreaBounds(
  table: SpreadsheetTable,
  reference: StructuredReferenceNode,
  currentCell: CellCoord | undefined,
): RectBounds | null {
  const tableBounds = getSpreadsheetTableBounds(table);
  const visibleBounds = getSpreadsheetTableVisibleBounds(table);
  const area = reference.area ?? "data";

  switch (area) {
    case "all":
      return visibleBounds;
    case "data":
      return getSpreadsheetTableDataBodyBounds(table);
    case "headers":
      return table.hasHeaders && visibleBounds?.topLeft.row === tableBounds.topLeft.row
        ? {
            topLeft: { ...tableBounds.topLeft },
            bottomRight: {
              row: tableBounds.topLeft.row,
              col: tableBounds.bottomRight.col,
            },
          }
        : null;
    case "totals":
      return getSpreadsheetTableTotalRowBounds(table);
    case "thisRow": {
      const bodyBounds = getSpreadsheetTableDataBodyBounds(table);
      if (!currentCell || !bodyBounds || !isCoordInBounds(bodyBounds, currentCell)) {
        return null;
      }
      return {
        topLeft: {
          row: currentCell.row,
          col: tableBounds.topLeft.col,
        },
        bottomRight: {
          row: currentCell.row,
          col: tableBounds.bottomRight.col,
        },
      };
    }
  }
}

function resolveStructuredReferenceHighlightRef(
  reference: StructuredReferenceNode,
  document: SpreadsheetDocumentState,
  currentSheetId: string,
  currentCell: CellCoord | undefined,
): { cells: CellCoord[]; sheet?: string } | null {
  const table = reference.tableName
    ? findSpreadsheetTableByName(document.tables, reference.tableName)
    : findCurrentStructuredReferenceTable(document.tables, currentSheetId, currentCell);
  if (!table) return null;

  const areaBounds = getStructuredReferenceAreaBounds(table, reference, currentCell);
  if (!areaBounds) return null;

  const bounds = resolveStructuredReferenceColumnBounds(table, areaBounds, reference.columns);
  if (!bounds) return null;

  return {
    cells: cellsForBounds(bounds),
    sheet: document.sheets[table.sheetId]?.name,
  };
}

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
  FilterHeaderMenuCommand,
  FilterHeaderMenuCommandModel,
  FilterHeaderMenuDraftModel,
  FilterHeaderMenuModel,
  FilterHeaderModel,
  FilterHeaderOption,
  FilterMenuConditionOperatorModel,
  FilterMenuConditionDraft,
  FilterMenuConditionOperator,
  FilterMenuConditionOperatorKey,
  FilterMenuConditionRelation,
  FilterMenuDraftInput,
  FilterMenuDraftState,
  FilterMenuMode,
} from "./filter-menu";

export type {
  GridContextMenuCommand,
  GridContextMenuCommandItem,
  GridContextMenuCommandItemKind,
  GridContextMenuItem,
  GridContextMenuKind,
  GridContextMenuModel,
  GridContextMenuPasteSpecialItem,
  GridContextMenuPasteSpecialModeItem,
  GridContextMenuSection,
  GridContextMenuSectionKind,
  GridContextMenuTableStructuralItem,
} from "./grid-context-menu-model";

export type { FilterHeaderColumnModel } from "./filter-menu";

export type { MergeSelectionMode };

export type FormulaSignatureOption = NonNullable<
  FormulaSignatureHelpResult["signature"]["parameters"][number]["options"]
>[number];

export interface FormulaSignatureOptionState {
  help: FormulaSignatureHelpResult;
  options: readonly FormulaSignatureOption[];
  activeIndex: number;
}

export interface FormulaAssistState {
  autocompleteIndex: number;
  signatureOptionIndex: number;
}

export interface FormulaAutocompleteAssistModel {
  activeIndex: number;
  result: FormulaAutocompleteResult | null;
}

export interface FormulaSignatureHelpAssistModel {
  activeOptionIndex: number;
  result: FormulaSignatureHelpResult | null;
}

export interface FormulaAssistModel {
  argumentSeparator: string;
  autocomplete: FormulaAutocompleteAssistModel;
  signatureHelp: FormulaSignatureHelpAssistModel;
}

export interface FormulaAssistKeyInput {
  key: string;
}

export type SpreadsheetEditorCommand =
  | {
      kind: "applyFormulaAutocomplete";
      index?: number;
    }
  | {
      kind: "applyFormulaSignatureOption";
      value: string;
    }
  | {
      kind: "commitEdit";
    }
  | {
      coord: CellCoord;
      kind: "doubleClickCell";
    }
  | {
      key: string;
      kind: "handleFormulaAssistKey";
    }
  | {
      initialValue?: string;
      kind: "startEditing";
    }
  | {
      index: number;
      kind: "setFormulaAutocompleteIndex";
    }
  | {
      index: number;
      kind: "setFormulaSignatureOptionIndex";
    }
  | {
      end?: number;
      kind: "setEditorSelection";
      preserveFormulaAutocomplete?: boolean;
      start: number;
    }
  | {
      kind: "updateEditValue";
      selectionEnd?: number;
      selectionStart: number;
      startIfNotEditing?: boolean;
      value: string;
    };

export interface SpreadsheetEditorCommandResult {
  handled: boolean;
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

export type SpreadsheetSessionDisplaySettings = Pick<
  SpreadsheetSettings,
  | "dateOrderPreference"
  | "decimalSeparator"
  | "functionLanguage"
  | "locale"
  | "thousandsSeparator"
>;

export type SpreadsheetReferenceHighlightSource =
  | {
      kind: "conditionalFormat";
      target: "applyRange";
      ranges: SelectionRange[] | null;
    }
  | {
      kind: "conditionalFormat";
      target: "formulaInput";
      input: string;
    };

export type SpreadsheetReferenceHighlightCommand =
  | {
      kind: "setReferenceHighlightSource";
      source: SpreadsheetReferenceHighlightSource;
    }
  | {
      kind: "clearReferenceHighlightSource";
      sourceKind?: SpreadsheetReferenceHighlightSource["kind"];
    };

export type SpreadsheetConditionalFormatRuleCommand =
  | {
      kind: "addConditionalFormatRule";
      condition: ConditionalFormatCondition;
      format: Partial<CellFormat>;
      ranges?: SelectionRange[];
      stopIfTrue?: boolean;
    }
  | {
      kind: "addCellValueConditionalFormatRule";
      condition: ConditionalFormatCondition;
      format: Partial<CellFormat>;
      ranges?: SelectionRange[];
      stopIfTrue?: boolean;
    }
  | {
      kind: "addGreaterThanConditionalFormatRule";
      format: Partial<CellFormat>;
      ranges?: SelectionRange[];
      stopIfTrue?: boolean;
      value: number;
    }
  | {
      kind: "updateConditionalFormatRule";
      condition: ConditionalFormatCondition;
      format: Partial<CellFormat>;
      ranges?: SelectionRange[];
      ruleId: string;
      stopIfTrue?: boolean;
    }
  | {
      kind: "updateCellValueConditionalFormatRule";
      condition: ConditionalFormatCondition;
      format: Partial<CellFormat>;
      ranges?: SelectionRange[];
      ruleId: string;
      stopIfTrue?: boolean;
    }
  | {
      kind: "updateGreaterThanConditionalFormatRule";
      format: Partial<CellFormat>;
      ranges?: SelectionRange[];
      ruleId: string;
      stopIfTrue?: boolean;
      value: number;
    }
  | {
      kind: "duplicateConditionalFormatRule";
      ruleId: string;
    }
  | {
      kind: "deleteConditionalFormatRule";
      ruleId: string;
    }
  | {
      kind: "clearSelectedConditionalFormatRules";
    }
  | {
      kind: "clearAllConditionalFormatRules";
    }
  | {
      direction: "up" | "down";
      kind: "moveConditionalFormatRule";
      ruleId: string;
    };

export interface SpreadsheetFilterHeaderMenuSource {
  target: WorksheetFilterTarget;
  col: number;
}

export interface SpreadsheetTableTotalRowCommandModel {
  createSetTotalCommand: (
    totalFunction: SpreadsheetTableTotalFunction,
  ) => SpreadsheetTableTotalRowCommand;
  dispatchCommand: (command: SpreadsheetTableTotalRowCommand) => boolean;
}

export type SpreadsheetTableStructureCommand =
  | {
      bounds: RectBounds;
      kind: "resizeTable";
      tableId: string;
    }
  | {
      columnIdOrIndex: string | number;
      kind: "setTableColumnTotal";
      tableId: string;
      totalFunction: SpreadsheetTableTotalFunction;
    };

export type SpreadsheetToolbarSettings = Pick<
  SpreadsheetSettings,
  | "currencySymbol"
  | "dateOrderPreference"
  | "decimalSeparator"
  | "functionLanguage"
  | "locale"
  | "thousandsSeparator"
>;

export type SpreadsheetToolbarSettingsCommand = {
  kind: "setToolbarSettings";
  settings: Partial<SpreadsheetToolbarSettings>;
};

export type SpreadsheetCustomColorCommand = {
  kind: "rememberCustomColor";
  color: string;
};

export type SpreadsheetToolbarHistoryClipboardCommand =
  | {
      kind: "copy";
    }
  | {
      kind: "cut";
    }
  | {
      kind: "paste";
    }
  | {
      kind: "pasteText";
      text: string;
    }
  | {
      kind: "pasteSpecial";
      mode: SpreadsheetPasteSpecialMode;
    }
  | {
      kind: "redo";
    }
  | {
      kind: "undo";
    };

export interface SpreadsheetToolbarHistoryClipboardCommandResult {
  handled: boolean;
  clipboardText?: string;
}

export interface SpreadsheetToolbarFilterViewModel {
  canClearFilters: boolean;
  canCreateFilter: boolean;
  primary: SpreadsheetToolbarFilterPrimary;
}

export type SpreadsheetToolbarFilterCommand =
  | {
      kind: "clearRangeFilters";
    }
  | {
      kind: "createRangeFilterFromSelection";
    };

export type SpreadsheetToolbarFilterPrimaryState =
  | "clearFilter"
  | "createFilter"
  | "editingUnavailable"
  | "unavailable";

export interface SpreadsheetToolbarFilterPrimary {
  active: boolean;
  command: SpreadsheetToolbarFilterCommand;
  enabled: boolean;
  state: SpreadsheetToolbarFilterPrimaryState;
}

export type SpreadsheetToolbarClearCommandKind =
  | "clearAll"
  | "clearContent"
  | "clearFormatting";

export interface SpreadsheetToolbarClearCommand {
  kind: SpreadsheetToolbarClearCommandKind;
}

export type SpreadsheetToolbarClearOptionId =
  | "all"
  | "content"
  | "formatting";

export interface SpreadsheetToolbarClearOption {
  command: SpreadsheetToolbarClearCommand;
  enabled: boolean;
  id: SpreadsheetToolbarClearOptionId;
}

export interface SpreadsheetToolbarClearViewModel {
  enabled: boolean;
  options: readonly SpreadsheetToolbarClearOption[];
  primary: SpreadsheetToolbarClearOption;
}

export type SpreadsheetToolbarFreezePaneOptionId =
  | "freeze-panes"
  | "freeze-top-row"
  | "freeze-first-column"
  | "unfreeze";

export type SpreadsheetToolbarFreezePaneCommandKind =
  | "freezePanesAtActiveCell"
  | "freezeTopRow"
  | "freezeFirstColumn"
  | "unfreezePanes";

export interface SpreadsheetToolbarFreezePaneCommand {
  kind: SpreadsheetToolbarFreezePaneCommandKind;
}

export interface SpreadsheetToolbarFreezePaneOption {
  active: boolean;
  command: SpreadsheetToolbarFreezePaneCommand;
  enabled: boolean;
  id: SpreadsheetToolbarFreezePaneOptionId;
}

export interface SpreadsheetToolbarFreezePaneViewModel {
  enabled: boolean;
  frozenColumns: number;
  frozenRows: number;
  hasFrozenPanes: boolean;
  options: readonly SpreadsheetToolbarFreezePaneOption[];
}

export type SpreadsheetToolbarMergeCommand =
  | {
      kind: "mergeSelection";
      mode: MergeSelectionMode;
    }
  | {
      kind: "splitSelection";
    };

export type SpreadsheetToolbarMergePrimaryState =
  | "allUnavailable"
  | "editingUnavailable"
  | "selectedCells"
  | "singleRangeUnavailable"
  | "splitSelection";

export type SpreadsheetToolbarMergeMenuState =
  | "available"
  | "editingUnavailable"
  | "noOptions"
  | "singleRangeUnavailable";

export interface SpreadsheetToolbarMergePrimary {
  active: boolean;
  command: SpreadsheetToolbarMergeCommand;
  enabled: boolean;
  state: SpreadsheetToolbarMergePrimaryState;
}

export interface SpreadsheetToolbarMergeMenu {
  enabled: boolean;
  state: SpreadsheetToolbarMergeMenuState;
}

export interface SpreadsheetToolbarMergeOption {
  command: SpreadsheetToolbarMergeCommand;
  enabled: boolean;
  mode: MergeSelectionMode;
}

export interface SpreadsheetToolbarMergeViewModel {
  canMergeAll: boolean;
  canMergeHorizontally: boolean;
  canMergeVertically: boolean;
  hasMerge: boolean;
  hasSingleSelectionRange: boolean;
  menu: SpreadsheetToolbarMergeMenu;
  options: readonly SpreadsheetToolbarMergeOption[];
  primary: SpreadsheetToolbarMergePrimary;
}

export interface SpreadsheetToolbarSettingsViewModel {
  settings: SpreadsheetToolbarSettings;
}

export interface SpreadsheetToolbarTableViewModel {
  activeTable: SpreadsheetTable | null;
  convertToRangeCommand: SpreadsheetToolbarTableCommand | null;
  styleOptions: SpreadsheetToolbarTableStyleOptionsViewModel | null;
}

export type SpreadsheetToolbarTableStyleOptionId =
  | "bandedColumns"
  | "bandedRows"
  | "filterButton"
  | "firstColumn"
  | "headerRow"
  | "lastColumn"
  | "totalRow";

export type SpreadsheetToolbarTableCommand =
  | {
      kind: "removeTable";
      tableId: string;
    }
  | {
      kind: "removeTableDuplicates";
      columnIndexes: readonly number[];
      tableId: string;
    }
  | {
      kind: "renameTable";
      name: string;
      tableId: string;
    }
  | {
      kind: "setTableStyleOption";
      option: keyof SpreadsheetTableStyleOptions;
      tableId: string;
      value: boolean;
    }
  | {
      kind: "setTableTotalRow";
      tableId: string;
      value: boolean;
    }
  | {
      kind: "sortTableByColumns";
      sortKeys: readonly SpreadsheetTableSortKey[];
      tableId: string;
    };

export interface SpreadsheetToolbarTableStyleOption {
  checked: boolean;
  command: SpreadsheetToolbarTableCommand;
  enabled: boolean;
  id: SpreadsheetToolbarTableStyleOptionId;
}

export interface SpreadsheetToolbarTableStyleOptionsViewModel {
  options: readonly SpreadsheetToolbarTableStyleOption[];
}

export interface SpreadsheetToolbarActionsViewModel {
  clear: SpreadsheetToolbarClearViewModel;
  filter: SpreadsheetToolbarFilterViewModel;
  freeze: SpreadsheetToolbarFreezePaneViewModel;
  isEditing: boolean;
  merge: SpreadsheetToolbarMergeViewModel;
  settings: SpreadsheetToolbarSettingsViewModel;
  table: SpreadsheetToolbarTableViewModel;
}

export interface SpreadsheetToolbarFormattingViewModel {
  activeCellData: CellData | undefined;
  activeCellFormat: CellFormat | undefined;
  activeCellLabel: string;
  currencySymbol: SpreadsheetToolbarSettings["currencySymbol"];
  customColors: string[];
  currentDisplayFormat: string | undefined;
  currentFontFamily: string | undefined;
  currentFontSize: number;
  currentWrapStyle: CellWrapStyle;
  dateOrderPreference: SpreadsheetToolbarSettings["dateOrderPreference"];
  decimalSeparator: SpreadsheetToolbarSettings["decimalSeparator"];
  displayFormatShortcuts: readonly SpreadsheetToolbarDisplayFormatShortcut[];
  functionLanguage: SpreadsheetToolbarSettings["functionLanguage"];
  horizontalAligns: readonly SpreadsheetToolbarHorizontalAlignOption[];
  locale: SpreadsheetToolbarSettings["locale"];
  resolvedCurrencySymbol: string;
  textStyles: readonly SpreadsheetToolbarTextStyleOption[];
  thousandsSeparator: SpreadsheetToolbarSettings["thousandsSeparator"];
  verticalAligns: readonly SpreadsheetToolbarVerticalAlignOption[];
  wrapStyles: readonly SpreadsheetToolbarWrapStyleOption[];
}

export type SpreadsheetToolbarTextStyleKind =
  | "bold"
  | "italic"
  | "strikethrough"
  | "underline";

export type SpreadsheetToolbarHorizontalAlign = NonNullable<CellFormat["align"]>;
export type SpreadsheetToolbarVerticalAlign = NonNullable<CellFormat["verticalAlign"]>;

export type SpreadsheetToolbarFormattingCommand =
  | {
      kind: "setDisplayFormat";
      displayFormat: string | undefined;
    }
  | {
      kind: "setBackgroundColor";
      color: string | undefined;
    }
  | {
      kind: "setFontFamily";
      fontFamily: string | undefined;
    }
  | {
      kind: "setFontSize";
      fontSize: number | undefined;
    }
  | {
      kind: "setHorizontalAlign";
      align: SpreadsheetToolbarHorizontalAlign;
    }
  | {
      kind: "setTextColor";
      color: string | undefined;
    }
  | {
      kind: "stepDisplayFormatDecimalPlaces";
      delta: -1 | 1;
    }
  | {
      kind: "setVerticalAlign";
      verticalAlign: SpreadsheetToolbarVerticalAlign;
    }
  | {
      kind: "setWrapStyle";
      wrapStyle: CellWrapStyle;
    }
  | {
      kind: "toggleTextStyle";
      style: SpreadsheetToolbarTextStyleKind;
    };

export type SpreadsheetToolbarDisplayFormatShortcutId =
  | "currency"
  | "decreaseDecimalPlaces"
  | "increaseDecimalPlaces"
  | "percent";

export interface SpreadsheetToolbarDisplayFormatShortcut {
  active: boolean;
  command: SpreadsheetToolbarFormattingCommand;
  enabled: boolean;
  id: SpreadsheetToolbarDisplayFormatShortcutId;
}

export interface SpreadsheetToolbarHorizontalAlignOption {
  active: boolean;
  align: SpreadsheetToolbarHorizontalAlign;
  command: SpreadsheetToolbarFormattingCommand;
  enabled: boolean;
}

export interface SpreadsheetToolbarTextStyleOption {
  active: boolean;
  command: SpreadsheetToolbarFormattingCommand;
  enabled: boolean;
  style: SpreadsheetToolbarTextStyleKind;
}

export interface SpreadsheetToolbarVerticalAlignOption {
  active: boolean;
  command: SpreadsheetToolbarFormattingCommand;
  enabled: boolean;
  verticalAlign: SpreadsheetToolbarVerticalAlign;
}

export interface SpreadsheetToolbarWrapStyleOption {
  active: boolean;
  command: SpreadsheetToolbarFormattingCommand;
  enabled: boolean;
  wrapStyle: CellWrapStyle;
}

export interface SpreadsheetToolbarBorderViewModel {
  hasSelectionBorders: boolean;
  nextBorderColor: string;
  nextBorderLineStyle: BorderLineStyle;
  nextBorderWidth: number;
}

export type SpreadsheetToolbarBorderCommand =
  | {
      kind: "applyBorderPreset";
      preset: BorderPreset;
    }
  | {
      kind: "setNextBorderColor";
      color: string;
    }
  | {
      kind: "setNextBorderLineStyle";
      lineStyle: BorderLineStyle;
    }
  | {
      kind: "setNextBorderWidth";
      width: number;
    };

export interface SpreadsheetToolbarFormattingModel {
  border: SpreadsheetToolbarBorderViewModel;
  formatting: SpreadsheetToolbarFormattingViewModel;
}

export type SpreadsheetSheetTabCommand =
  | {
      kind: "addSheet";
    }
  | {
      kind: "removeSheet";
      sheetId: string;
    }
  | {
      kind: "renameSheet";
      name: string;
      sheetId: string;
    }
  | {
      kind: "setActiveSheet";
      sheetId: string;
    };

export interface SpreadsheetSheetTabViewModel {
  id: string;
  name: string;
}

export interface SpreadsheetSheetTabsViewModel {
  activeSheetId: string;
  sheetTabs: SpreadsheetSheetTabViewModel[];
}

export type SpreadsheetConditionalFormatPanelFormatSettings = SpreadsheetToolbarSettings;

export interface SpreadsheetConditionalFormatPanelViewModel {
  allRules: ConditionalFormatRule[];
  customColors: string[];
  formatSettings: SpreadsheetConditionalFormatPanelFormatSettings;
  rangeSeparator: string;
}

export interface SpreadsheetConditionalFormatRulesMenuAvailability {
  clearAll: boolean;
  clearSelected: boolean;
}

export interface SpreadsheetConditionalFormatSelectionViewModel {
  activeSheetId: string;
  rulesMenuAvailability: SpreadsheetConditionalFormatRulesMenuAvailability;
  selectionRangeText: string;
  selectionRanges: SelectionRange[];
}

function cloneFilterHeaderMenuSource(
  source: SpreadsheetFilterHeaderMenuSource,
): SpreadsheetFilterHeaderMenuSource {
  return {
    col: source.col,
    target: { ...source.target },
  };
}

function areFilterHeaderMenuSourcesEqual(
  left: SpreadsheetFilterHeaderMenuSource | null,
  right: SpreadsheetFilterHeaderMenuSource | null,
): boolean {
  if (left === right) return true;
  if (!left || !right) return false;
  return left.col === right.col && worksheetFilterTargetsEqual(left.target, right.target);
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
  clipboardOverlayVisible: boolean;
  nextBorderColor: string;
  nextBorderWidth: number;
  nextBorderLineStyle: BorderLineStyle;
  editorSelectionStart: number;
  editorSelectionEnd: number;
  formulaAutocompleteIndex: number;
  formulaSignatureOptionIndex: number;
  recentGoToTargets: string[];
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
const EMPTY_CONDITIONAL_FORMAT_RULES: ConditionalFormatRule[] = [];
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

function mod(value: number, size: number): number {
  return ((value % size) + size) % size;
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

/**
 * Headless interaction session layered on top of the document engine.
 * Tracks selection, editing state, clipboard state, and history.
 */
export class SpreadsheetSession {
  private state: SessionState;
  private listeners = new Set<SessionListener>();
  private referenceHighlightSource: SpreadsheetReferenceHighlightSource | null = null;
  private activeFilterHeaderMenuSource: SpreadsheetFilterHeaderMenuSource | null = null;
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
      clipboardOverlayVisible: false,
      nextBorderColor: DEFAULT_BORDER_COLOR,
      nextBorderWidth: DEFAULT_BORDER_WIDTH,
      nextBorderLineStyle: DEFAULT_BORDER_LINE_STYLE,
      editorSelectionStart: 0,
      editorSelectionEnd: 0,
      formulaAutocompleteIndex: -1,
      formulaSignatureOptionIndex: -1,
      recentGoToTargets: [],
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
   * Returns the configured grid dimensions for the workbook.
   */
  getGridSize(): { cols: number; rows: number } {
    const { cols, rows } = this.engine.getState().config;
    return { cols, rows };
  }

  /**
   * Returns spreadsheet display/formatting settings used by UI renderers.
   */
  getDisplaySettings(): SpreadsheetSessionDisplaySettings {
    const {
      dateOrderPreference,
      decimalSeparator,
      functionLanguage,
      locale,
      thousandsSeparator,
    } = this.engine.getSettings();

    return {
      dateOrderPreference,
      decimalSeparator,
      functionLanguage,
      locale,
      thousandsSeparator,
    };
  }

  /**
   * Returns spreadsheet settings used by app toolbar controls.
   */
  getToolbarSettings(): SpreadsheetToolbarSettings {
    const {
      currencySymbol,
      dateOrderPreference,
      decimalSeparator,
      functionLanguage,
      locale,
      thousandsSeparator,
    } = this.engine.getSettings();

    return {
      currencySymbol,
      dateOrderPreference,
      decimalSeparator,
      functionLanguage,
      locale,
      thousandsSeparator,
    };
  }

  /**
   * Returns the semantic toolbar action state for app chrome.
   */
  getToolbarActionsViewModel(): SpreadsheetToolbarActionsViewModel {
    const sheet = this.engine.getSheet(this.state.activeSheetId);
    const frozenColumns = sheet?.frozenColumns ?? 0;
    const frozenRows = sheet?.frozenRows ?? 0;
    const isEditing = this.state.editingCell !== null;
    const activeTable = this.getActiveVisibleTable();

    return {
      clear: this.createToolbarClearViewModel(isEditing),
      filter: this.createToolbarFilterViewModel(isEditing),
      freeze: this.createToolbarFreezePaneViewModel(frozenRows, frozenColumns, isEditing),
      isEditing,
      merge: this.createToolbarMergeViewModel(isEditing),
      settings: {
        settings: this.getToolbarSettings(),
      },
      table: {
        activeTable,
        convertToRangeCommand: activeTable
          ? { kind: "removeTable", tableId: activeTable.id }
          : null,
        styleOptions: this.createToolbarTableStyleOptionsViewModel(activeTable),
      },
    };
  }

  private createToolbarClearViewModel(isEditing: boolean): SpreadsheetToolbarClearViewModel {
    const enabled = !isEditing;
    const options: SpreadsheetToolbarClearOption[] = [
      {
        command: { kind: "clearContent" },
        enabled,
        id: "content",
      },
      {
        command: { kind: "clearFormatting" },
        enabled,
        id: "formatting",
      },
      {
        command: { kind: "clearAll" },
        enabled,
        id: "all",
      },
    ];

    return {
      enabled,
      options,
      primary: options[1],
    };
  }

  private createToolbarFilterViewModel(isEditing: boolean): SpreadsheetToolbarFilterViewModel {
    const canClearFilters = this.canClearRangeFilters();
    const canCreateFilter = this.canCreateRangeFilter();
    const active = canClearFilters;
    const enabled = !isEditing && (canClearFilters || canCreateFilter);
    const state: SpreadsheetToolbarFilterPrimaryState = isEditing
      ? "editingUnavailable"
      : canClearFilters
        ? "clearFilter"
        : canCreateFilter
          ? "createFilter"
          : "unavailable";
    const command: SpreadsheetToolbarFilterCommand = canClearFilters
      ? { kind: "clearRangeFilters" }
      : { kind: "createRangeFilterFromSelection" };

    return {
      canClearFilters,
      canCreateFilter,
      primary: {
        active,
        command,
        enabled,
        state,
      },
    };
  }

  private createToolbarFreezePaneViewModel(
    frozenRows: number,
    frozenColumns: number,
    isEditing: boolean,
  ): SpreadsheetToolbarFreezePaneViewModel {
    const enabled = !isEditing;
    const hasFrozenPanes = frozenRows > 0 || frozenColumns > 0;

    return {
      enabled,
      frozenColumns,
      frozenRows,
      hasFrozenPanes,
      options: [
        {
          active: frozenRows > 0 && frozenColumns > 0,
          command: { kind: "freezePanesAtActiveCell" },
          enabled,
          id: "freeze-panes",
        },
        {
          active: frozenRows === 1 && frozenColumns === 0,
          command: { kind: "freezeTopRow" },
          enabled,
          id: "freeze-top-row",
        },
        {
          active: frozenRows === 0 && frozenColumns === 1,
          command: { kind: "freezeFirstColumn" },
          enabled,
          id: "freeze-first-column",
        },
        {
          active: false,
          command: { kind: "unfreezePanes" },
          enabled: enabled && hasFrozenPanes,
          id: "unfreeze",
        },
      ],
    };
  }

  private createToolbarMergeViewModel(isEditing: boolean): SpreadsheetToolbarMergeViewModel {
    const hasSingleSelectionRange = this.hasSingleSelectionRange();
    const rawCanMergeAll = this.canMergeSelection("all");
    const rawCanMergeHorizontally = this.canMergeSelection("horizontal");
    const rawCanMergeVertically = this.canMergeSelection("vertical");
    const rawHasMerge = this.hasMergeInSelection();
    const enabled = !isEditing;
    const canMergeAll = enabled && rawCanMergeAll;
    const canMergeHorizontally = enabled && rawCanMergeHorizontally;
    const canMergeVertically = enabled && rawCanMergeVertically;
    const hasMerge = enabled && rawHasMerge;
    const canOpenMenu =
      enabled &&
      hasSingleSelectionRange &&
      (rawCanMergeAll || rawCanMergeHorizontally || rawCanMergeVertically);
    const primaryCommand: SpreadsheetToolbarMergeCommand = rawHasMerge
      ? { kind: "splitSelection" }
      : { kind: "mergeSelection", mode: "all" };
    const primaryState: SpreadsheetToolbarMergePrimaryState = isEditing
      ? "editingUnavailable"
      : rawHasMerge
        ? "splitSelection"
        : !hasSingleSelectionRange
          ? "singleRangeUnavailable"
          : rawCanMergeAll
            ? "selectedCells"
            : "allUnavailable";
    const menuState: SpreadsheetToolbarMergeMenuState = isEditing
      ? "editingUnavailable"
      : !hasSingleSelectionRange
        ? "singleRangeUnavailable"
        : canOpenMenu
          ? "available"
          : "noOptions";

    return {
      canMergeAll,
      canMergeHorizontally,
      canMergeVertically,
      hasMerge,
      hasSingleSelectionRange,
      menu: {
        enabled: canOpenMenu,
        state: menuState,
      },
      options: [
        {
          command: { kind: "mergeSelection", mode: "all" },
          enabled: canMergeAll,
          mode: "all",
        },
        {
          command: { kind: "mergeSelection", mode: "horizontal" },
          enabled: canMergeHorizontally,
          mode: "horizontal",
        },
        {
          command: { kind: "mergeSelection", mode: "vertical" },
          enabled: canMergeVertically,
          mode: "vertical",
        },
      ],
      primary: {
        active: hasMerge,
        command: primaryCommand,
        enabled: enabled && (rawHasMerge || rawCanMergeAll),
        state: primaryState,
      },
    };
  }

  private createToolbarTableStyleOptionsViewModel(
    table: SpreadsheetTable | null,
  ): SpreadsheetToolbarTableStyleOptionsViewModel | null {
    if (!table) return null;

    const style = normalizeSpreadsheetTableStyleOptions(undefined, table.style);
    const tableId = table.id;

    return {
      options: [
        {
          checked: style.showHeaderRow,
          command: {
            kind: "setTableStyleOption",
            option: "showHeaderRow",
            tableId,
            value: !style.showHeaderRow,
          },
          enabled: table.hasHeaders,
          id: "headerRow",
        },
        {
          checked: !!table.showTotals,
          command: {
            kind: "setTableTotalRow",
            tableId,
            value: !table.showTotals,
          },
          enabled: true,
          id: "totalRow",
        },
        {
          checked: style.bandedRows,
          command: {
            kind: "setTableStyleOption",
            option: "bandedRows",
            tableId,
            value: !style.bandedRows,
          },
          enabled: true,
          id: "bandedRows",
        },
        {
          checked: style.bandedColumns,
          command: {
            kind: "setTableStyleOption",
            option: "bandedColumns",
            tableId,
            value: !style.bandedColumns,
          },
          enabled: true,
          id: "bandedColumns",
        },
        {
          checked: style.firstColumn,
          command: {
            kind: "setTableStyleOption",
            option: "firstColumn",
            tableId,
            value: !style.firstColumn,
          },
          enabled: true,
          id: "firstColumn",
        },
        {
          checked: style.lastColumn,
          command: {
            kind: "setTableStyleOption",
            option: "lastColumn",
            tableId,
            value: !style.lastColumn,
          },
          enabled: true,
          id: "lastColumn",
        },
        {
          checked: style.showFilterButtons,
          command: {
            kind: "setTableStyleOption",
            option: "showFilterButtons",
            tableId,
            value: !style.showFilterButtons,
          },
          enabled: style.showHeaderRow,
          id: "filterButton",
        },
      ],
    };
  }

  /**
   * Returns the semantic toolbar formatting state for app chrome.
   */
  getToolbarFormattingViewModel(): SpreadsheetToolbarFormattingModel {
    const toolbarSettings = this.getToolbarSettings();
    const activeCellData = this.getActiveCellData();
    const activeCellFormat = activeCellData?.format;
    const resolvedCurrencySymbol = getResolvedCurrencySymbol(
      toolbarSettings.locale,
      toolbarSettings.currencySymbol,
    );

    return {
      border: {
        hasSelectionBorders: this.hasBorderInSelection(),
        nextBorderColor: this.state.nextBorderColor,
        nextBorderLineStyle: this.state.nextBorderLineStyle,
        nextBorderWidth: this.state.nextBorderWidth,
      },
      formatting: {
        activeCellData,
        activeCellFormat,
        activeCellLabel: this.getActiveCellLabel(),
        currencySymbol: toolbarSettings.currencySymbol,
        customColors: this.engine.getCustomColors(),
        currentDisplayFormat: activeCellFormat?.displayFormat,
        currentFontFamily: activeCellFormat?.fontFamily,
        currentFontSize: activeCellFormat?.fontSize ?? DEFAULT_CELL_FONT_SIZE,
        currentWrapStyle: activeCellFormat?.wrapStyle ?? "overflow",
        dateOrderPreference: toolbarSettings.dateOrderPreference,
        decimalSeparator: toolbarSettings.decimalSeparator,
        displayFormatShortcuts: this.createToolbarDisplayFormatShortcuts(
          activeCellFormat,
          resolvedCurrencySymbol,
        ),
        functionLanguage: toolbarSettings.functionLanguage,
        horizontalAligns: this.createToolbarHorizontalAlignOptions(activeCellFormat),
        locale: toolbarSettings.locale,
        resolvedCurrencySymbol,
        textStyles: this.createToolbarTextStyleOptions(activeCellFormat),
        thousandsSeparator: toolbarSettings.thousandsSeparator,
        verticalAligns: this.createToolbarVerticalAlignOptions(activeCellFormat),
        wrapStyles: this.createToolbarWrapStyleOptions(activeCellFormat),
      },
    };
  }

  private createToolbarDisplayFormatShortcuts(
    activeCellFormat: CellFormat | undefined,
    currencySymbol: string,
  ): SpreadsheetToolbarDisplayFormatShortcut[] {
    const currentDisplayFormat = activeCellFormat?.displayFormat;
    const currencyDisplayFormat = getCurrencyDisplayFormatValue(currencySymbol);
    const currencyRoundedDisplayFormat = getCurrencyDisplayFormatValue(currencySymbol, true);

    return [
      {
        active: currentDisplayFormat === currencyDisplayFormat
          || currentDisplayFormat === currencyRoundedDisplayFormat,
        command: {
          kind: "setDisplayFormat",
          displayFormat: currencyDisplayFormat,
        },
        enabled: true,
        id: "currency",
      },
      {
        active: currentDisplayFormat === DISPLAY_FORMAT_PERCENT_VALUE,
        command: {
          kind: "setDisplayFormat",
          displayFormat: DISPLAY_FORMAT_PERCENT_VALUE,
        },
        enabled: true,
        id: "percent",
      },
      {
        active: false,
        command: {
          kind: "stepDisplayFormatDecimalPlaces",
          delta: -1,
        },
        enabled: true,
        id: "decreaseDecimalPlaces",
      },
      {
        active: false,
        command: {
          kind: "stepDisplayFormatDecimalPlaces",
          delta: 1,
        },
        enabled: true,
        id: "increaseDecimalPlaces",
      },
    ];
  }

  private createToolbarHorizontalAlignOptions(
    activeCellFormat: CellFormat | undefined,
  ): SpreadsheetToolbarHorizontalAlignOption[] {
    return (["left", "center", "right"] as const).map((align) => ({
      active: activeCellFormat?.align === align,
      align,
      command: { kind: "setHorizontalAlign", align },
      enabled: true,
    }));
  }

  private createToolbarTextStyleOptions(
    activeCellFormat: CellFormat | undefined,
  ): SpreadsheetToolbarTextStyleOption[] {
    return [
      {
        active: !!activeCellFormat?.bold,
        command: { kind: "toggleTextStyle", style: "bold" },
        enabled: true,
        style: "bold",
      },
      {
        active: !!activeCellFormat?.italic,
        command: { kind: "toggleTextStyle", style: "italic" },
        enabled: true,
        style: "italic",
      },
      {
        active: !!activeCellFormat?.underline,
        command: { kind: "toggleTextStyle", style: "underline" },
        enabled: true,
        style: "underline",
      },
      {
        active: !!activeCellFormat?.strikethrough,
        command: { kind: "toggleTextStyle", style: "strikethrough" },
        enabled: true,
        style: "strikethrough",
      },
    ];
  }

  private createToolbarVerticalAlignOptions(
    activeCellFormat: CellFormat | undefined,
  ): SpreadsheetToolbarVerticalAlignOption[] {
    return (["top", "middle", "bottom"] as const).map((verticalAlign) => ({
      active: activeCellFormat?.verticalAlign === verticalAlign,
      command: { kind: "setVerticalAlign", verticalAlign },
      enabled: true,
      verticalAlign,
    }));
  }

  private createToolbarWrapStyleOptions(
    activeCellFormat: CellFormat | undefined,
  ): SpreadsheetToolbarWrapStyleOption[] {
    const currentWrapStyle = activeCellFormat?.wrapStyle ?? "overflow";
    return (["overflow", "wrap", "clip"] as const).map((wrapStyle) => ({
      active: currentWrapStyle === wrapStyle,
      command: { kind: "setWrapStyle", wrapStyle },
      enabled: true,
      wrapStyle,
    }));
  }

  /**
   * Updates workbook settings through the session boundary.
   */
  setSettings(settings: Partial<SpreadsheetSettings>): void {
    this.engine.setSettings(settings);
  }

  executeToolbarSettingsCommand(command: SpreadsheetToolbarSettingsCommand): boolean {
    switch (command.kind) {
      case "setToolbarSettings":
        this.setSettings(command.settings);
        return true;
    }
  }

  dispatchToolbarSettingsCommand(command: unknown): boolean {
    if (!isSpreadsheetToolbarSettingsCommand(command)) return false;

    const handled = this.executeToolbarSettingsCommand(command);
    if (handled) {
      this.dismissClipboardOverlay();
    }
    return handled;
  }

  /**
   * Remembers a custom color through the session boundary.
   */
  rememberCustomColor(color: string): void {
    this.engine.rememberCustomColor(color);
  }

  executeCustomColorCommand(command: SpreadsheetCustomColorCommand): boolean {
    switch (command.kind) {
      case "rememberCustomColor":
        this.rememberCustomColor(command.color);
        return true;
    }
  }

  dispatchCustomColorCommand(command: unknown): boolean {
    if (!isSpreadsheetCustomColorCommand(command)) return false;

    const handled = this.executeCustomColorCommand(command);
    if (handled) {
      this.dismissClipboardOverlay();
    }
    return handled;
  }

  /**
   * Creates a display resolver using the current spreadsheet display settings.
   */
  createCellDisplayResolver(): CellDisplayResolver {
    const {
      dateOrderPreference,
      decimalSeparator,
      functionLanguage,
      locale,
      thousandsSeparator,
    } = this.getDisplaySettings();

    return createCellDisplayResolverForSettings(
      locale,
      dateOrderPreference,
      decimalSeparator,
      thousandsSeparator,
      functionLanguage,
    );
  }

  /**
   * Returns the semantic text alignment for a cell's displayed value.
   */
  getCellDisplayTextAlign(cell: CellData | undefined): "left" | "center" | "right" {
    return getResolvedCellDisplayTextAlign(cell);
  }

  /**
   * Returns the display text color, including value-derived colors such as errors.
   */
  getCellDisplayTextColor(
    cell: CellData | undefined,
    display?: FormattedCellDisplay,
  ): string {
    return getResolvedCellDisplayTextColor(cell, display, "");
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
    return formatConditionalFormatRangeList(ranges, separator);
  }

  /**
   * Parses conditional-format apply range text into selection ranges.
   */
  parseConditionalFormatRangeText(
    text: string,
    separator: string = this.getFormulaArgumentSeparator(),
  ): SelectionRange[] | null {
    return parseConditionalFormatRangeTextValue(
      text,
      separator,
      this.engine.getState().config,
    );
  }

  /**
   * Returns whether any conditional-format rule intersects the provided ranges.
   */
  conditionalFormatRulesIntersectRanges(
    rules: ConditionalFormatRule[],
    ranges: SelectionRange[],
  ): boolean {
    return doConditionalFormatRulesIntersectRanges(rules, ranges);
  }

  /**
   * Returns the semantic conditional-format panel state for app chrome.
   */
  getConditionalFormatPanelViewModel(): SpreadsheetConditionalFormatPanelViewModel {
    return {
      allRules: this.getActiveConditionalFormatRules(),
      customColors: this.engine.getCustomColors(),
      formatSettings: this.getToolbarSettings(),
      rangeSeparator: this.getFormulaArgumentSeparator(),
    };
  }

  /**
   * Returns availability for conditional-format rule menu actions.
   */
  getConditionalFormatRulesMenuAvailability(
    ranges: SelectionRange[] = this.state.selection.ranges,
  ): SpreadsheetConditionalFormatRulesMenuAvailability {
    const currentRules = this.getActiveConditionalFormatRules();

    return {
      clearAll: currentRules.length > 0,
      clearSelected: this.conditionalFormatRulesIntersectRanges(currentRules, ranges),
    };
  }

  /**
   * Returns the active conditional-format selection read model.
   */
  getConditionalFormatSelectionViewModel(
    rangeSeparator: string = this.getFormulaArgumentSeparator(),
  ): SpreadsheetConditionalFormatSelectionViewModel {
    const selectionRanges = this.state.selection.ranges;

    return {
      activeSheetId: this.state.activeSheetId,
      rulesMenuAvailability: this.getConditionalFormatRulesMenuAvailability(selectionRanges),
      selectionRangeText: this.formatConditionalFormatRanges(selectionRanges, rangeSeparator),
      selectionRanges,
    };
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
    return formatConditionalFormulaReferenceRangeList(
      ranges,
      refSheetId,
      separator,
      editingSheetId,
      document,
    );
  }

  /**
   * Builds formula-reference highlight ranges for conditional-format apply range input.
   */
  getConditionalFormatRangeHighlightRefs(ranges: SelectionRange[] | null): FormulaRef[] {
    return buildConditionalFormatRangeHighlightRefs(ranges, REF_COLORS);
  }

  /**
   * Builds formula-reference highlight ranges for a conditional-format formula input.
   */
  getConditionalFormulaHighlightRefs(input: string): FormulaRef[] {
    const document = this.engine.getState();
    const settings = this.engine.getSettings();
    return buildConditionalFormulaHighlightRefs(input, {
      document,
      locale: this.engine.getLocale(),
      decimalSeparator: settings.decimalSeparator,
    });
  }

  /**
   * Sets the active non-cell-editor source used for grid reference highlights.
   */
  setReferenceHighlightSource(source: SpreadsheetReferenceHighlightSource): void {
    this.referenceHighlightSource = cloneReferenceHighlightSource(source);
    this.notify();
  }

  /**
   * Clears the active reference highlight source.
   */
  clearReferenceHighlightSource(kind?: SpreadsheetReferenceHighlightSource["kind"]): void {
    if (kind !== undefined && this.referenceHighlightSource?.kind !== kind) return;
    if (!this.referenceHighlightSource) return;
    this.referenceHighlightSource = null;
    this.notify();
  }

  executeReferenceHighlightCommand(command: SpreadsheetReferenceHighlightCommand): boolean {
    switch (command.kind) {
      case "setReferenceHighlightSource":
        this.setReferenceHighlightSource(command.source);
        return true;
      case "clearReferenceHighlightSource":
        this.clearReferenceHighlightSource(command.sourceKind);
        return true;
    }
  }

  dispatchReferenceHighlightCommand(command: unknown): boolean {
    if (!isSpreadsheetReferenceHighlightCommand(command)) return false;
    return this.executeReferenceHighlightCommand(command);
  }

  /**
   * Returns the currently active grid reference highlights.
   */
  getActiveReferenceHighlights(): FormulaRef[] {
    const formulaRefs = this.getFormulaRefs();
    if (formulaRefs.length > 0) return formulaRefs;
    if (!this.referenceHighlightSource) return [];

    if (this.referenceHighlightSource.target === "applyRange") {
      return this.getConditionalFormatRangeHighlightRefs(
        this.referenceHighlightSource.ranges,
      );
    }

    return this.getConditionalFormulaHighlightRefs(this.referenceHighlightSource.input);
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
    return normalizeConditionalFormulaInputValueForUi(value, {
      dialectOptions: this.getFormulaDialectFunctionOptions(),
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
    return localizeConditionalFormulaInputForUi(formula, this.getFormulaDialectFunctionOptions());
  }

  /**
   * Keeps formula reference insertion out of app UI code for conditional-format inputs.
   */
  startConditionalFormulaReferenceEdit(
    input: FormulaReferenceEditInput,
  ): FormulaReferenceEditOutput {
    return startConditionalFormulaReferenceEditValue(input);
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

  private rememberGoToTarget(label: string): string[] {
    return [
      label,
      ...this.state.recentGoToTargets.filter((target) => target !== label),
    ].slice(0, 12);
  }

  private buildSelectionStateFromRanges(
    ranges: SelectionRange[],
    sheetId: string,
  ): SelectionState {
    let activeCell: CellCoord | null = null;
    const selectionRanges: SelectionRange[] = [];

    for (const range of ranges) {
      const selection = this.buildSelectionRange(range.start, range.end, sheetId);
      activeCell ??= selection.activeCell;
      selectionRanges.push(selection.range);
    }

    return {
      activeCell: activeCell ?? this.state.selection.activeCell,
      ranges: selectionRanges,
    };
  }

  private applyGoToTarget(target: SpreadsheetGoToTarget): SpreadsheetGoToResult {
    const selection = target.kind === "special"
      ? this.buildSelectionStateFromRanges(target.ranges, target.sheetId)
      : this.buildSelectionState(target.range.start, target.range.end, target.sheetId);
    this.selectionFocus = selection.activeCell;
    this.set({
      ...this.resetEditingState(target.sheetId),
      selection,
      recentGoToTargets: target.kind === "special"
        ? this.state.recentGoToTargets
        : this.rememberGoToTarget(target.label),
    });

    return { ok: true, target };
  }

  private selectionRangeFromBounds(bounds: RectBounds): SelectionRange {
    return {
      start: { ...bounds.topLeft },
      end: { ...bounds.bottomRight },
    };
  }

  private getGoToSpecialSearchRanges(sheetId: string): SelectionRange[] {
    const { selection } = this.state;
    if (selection.ranges.length !== 1) {
      return selection.ranges.map((range) => ({
        start: { ...range.start },
        end: { ...range.end },
      }));
    }

    const selectedBounds = normalizeBounds(selection.ranges[0]);
    if (!isSingleCellBounds(selectedBounds)) {
      return [this.selectionRangeFromBounds(selectedBounds)];
    }

    const usedRange = this.engine.getUsedRange(sheetId);
    if (usedRange) {
      return [this.selectionRangeFromBounds(usedRange)];
    }

    return [{
      start: { ...selection.activeCell },
      end: { ...selection.activeCell },
    }];
  }

  private getGoToSpecialCellRanges(
    sheetId: string,
    kind: SpreadsheetSpecialCellKind,
    options?: SpreadsheetGoToSpecialOptions,
  ): SelectionRange[] {
    return this.getGoToSpecialSearchRanges(sheetId).flatMap((range) => (
      this.engine.findCellsByKind(sheetId, normalizeBounds(range), kind, options)
    ));
  }

  private getGoToSpecialVisibleCellRanges(sheetId: string): SelectionRange[] {
    return this.getGoToSpecialSearchRanges(sheetId).flatMap((range) => (
      this.engine.findVisibleCells(sheetId, normalizeBounds(range))
    ));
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

  private withDocumentHistoryResult<T>(
    action: () => T,
    shouldRecord?: (result: T) => boolean,
  ): T {
    return withHistoryResult(
      () => this.engine.createDocumentSnapshot(),
      () => this.getHistoryState(),
      (history) => this.setHistoryState(history),
      action,
      shouldRecord,
    );
  }

  private createTableFromBounds(
    sheetId: string,
    bounds: RectBounds,
    options: CreateSpreadsheetTableOptions,
  ): SpreadsheetTable | null {
    const tableBounds = normalizeBounds(bounds);
    const table = this.withDocumentHistoryResult(
      () => this.engine.createTableFromRange(
        sheetId,
        tableBounds,
        options,
      ),
      (created) => created !== null,
    );
    if (!table) return null;

    this.setSelectionFocus(tableBounds.topLeft, sheetId);
    this.set({
      activeSheetId: sheetId,
      selection: this.buildSelectionState(tableBounds.topLeft, tableBounds.bottomRight, sheetId),
      ...this.resetEditingState(sheetId),
    });
    return table;
  }

  private getActiveConditionalFormatRules(): ConditionalFormatRule[] {
    return this.engine.getSheet(this.state.activeSheetId)?.conditionalFormats
      ?? EMPTY_CONDITIONAL_FORMAT_RULES;
  }

  private getActiveVisibleTable(): SpreadsheetTable | null {
    if (this.state.editingCell) return null;
    return findCurrentStructuredReferenceTable(
      this.engine.getState().tables,
      this.state.activeSheetId,
      this.state.selection.activeCell,
    ) ?? null;
  }

  private getActiveTableBodyRowContext(): ActiveTableBodyRowContext | null {
    if (this.state.editingCell || this.isFormulaMode() || this.state.selection.ranges.length !== 1) {
      return null;
    }

    const activeCell = this.state.selection.activeCell;
    const selectionBounds = normalizeBounds(getSelectionBounds(this.state.selection));
    const tables = Object.values(this.engine.getState().tables);
    for (const table of tables) {
      if (table.sheetId !== this.state.activeSheetId) continue;

      const tableBounds = getSpreadsheetTableBounds(table);
      if (
        activeCell.row < tableBounds.topLeft.row
        || activeCell.row > tableBounds.bottomRight.row
        || activeCell.col < tableBounds.topLeft.col
        || activeCell.col > tableBounds.bottomRight.col
      ) {
        continue;
      }

      const dataBodyBounds = getSpreadsheetTableDataBodyBounds(table);
      if (!dataBodyBounds) continue;
      if (
        activeCell.row < dataBodyBounds.topLeft.row
        || activeCell.row > dataBodyBounds.bottomRight.row
      ) {
        continue;
      }

      const clippedStartRow = Math.max(selectionBounds.topLeft.row, dataBodyBounds.topLeft.row);
      const clippedEndRow = Math.min(selectionBounds.bottomRight.row, dataBodyBounds.bottomRight.row);
      if (clippedStartRow > clippedEndRow) continue;

      return {
        table,
        bodyStartRow: dataBodyBounds.topLeft.row,
        rowIndex: clippedStartRow - dataBodyBounds.topLeft.row,
        rowCount: clippedEndRow - clippedStartRow + 1,
      };
    }

    return null;
  }

  private getActiveTableColumnContext(): ActiveTableColumnContext | null {
    if (this.state.editingCell || this.isFormulaMode() || this.state.selection.ranges.length !== 1) {
      return null;
    }

    const activeCell = this.state.selection.activeCell;
    const selectionBounds = normalizeBounds(getSelectionBounds(this.state.selection));
    const tables = Object.values(this.engine.getState().tables);
    for (const table of tables) {
      if (table.sheetId !== this.state.activeSheetId) continue;

      const tableBounds = getSpreadsheetTableBounds(table);
      const visibleBounds = getSpreadsheetTableVisibleBounds(table);
      if (!visibleBounds || !isCoordInBounds(visibleBounds, activeCell)) continue;

      const clippedStartCol = Math.max(selectionBounds.topLeft.col, tableBounds.topLeft.col);
      const clippedEndCol = Math.min(selectionBounds.bottomRight.col, tableBounds.bottomRight.col);
      if (clippedStartCol > clippedEndCol) continue;

      return {
        table,
        columnIndex: clippedStartCol - tableBounds.topLeft.col,
        columnCount: clippedEndCol - clippedStartCol + 1,
      };
    }

    return null;
  }

  private getActiveTableTabContext(): ActiveTableTabContext | null {
    if (this.state.editingCell || this.isFormulaMode() || this.state.selection.ranges.length !== 1) {
      return null;
    }

    const selectionBounds = normalizeBounds(getSelectionBounds(this.state.selection));
    if (!isSingleCellBounds(selectionBounds)) return null;

    const activeCell = this.state.selection.activeCell;
    const tables = Object.values(this.engine.getState().tables);
    for (const table of tables) {
      if (table.sheetId !== this.state.activeSheetId) continue;

      const tableBounds = getSpreadsheetTableBounds(table);
      if (!isCoordInBounds(tableBounds, activeCell)) continue;

      const dataBodyBounds = getSpreadsheetTableDataBodyBounds(table);
      if (!dataBodyBounds || !isCoordInBounds(dataBodyBounds, activeCell)) continue;

      return { table, tableBounds, dataBodyBounds };
    }

    return null;
  }

  private findVisibleAxisIndexWithin(
    axis: "row" | "column",
    startIndex: number,
    direction: -1 | 1,
    minIndex: number,
    maxIndex: number,
    sheetId: string = this.state.activeSheetId,
  ): number | null {
    const hiddenMap = this.getHiddenAxisMap(axis, sheetId);
    for (
      let index = startIndex;
      index >= minIndex && index <= maxIndex;
      index += direction
    ) {
      if (!hiddenMap[index]) return index;
    }

    return null;
  }

  private selectSingleCell(coord: CellCoord, sheetId: string = this.state.activeSheetId): void {
    const activeCell = this.setSelectionFocus(coord, sheetId);
    this.set({
      activeSheetId: sheetId,
      selection: this.buildSelectionState(activeCell, activeCell, sheetId),
      ...this.resetEditingState(sheetId),
    });
  }

  private tabWithinActiveTable(shift: boolean): boolean {
    const context = this.getActiveTableTabContext();
    if (!context) return false;

    const { table, tableBounds, dataBodyBounds } = context;
    const { activeCell } = this.state.selection;

    if (shift) {
      const previousCol = this.findVisibleAxisIndexWithin(
        "column",
        activeCell.col - 1,
        -1,
        tableBounds.topLeft.col,
        tableBounds.bottomRight.col,
        table.sheetId,
      );
      if (previousCol !== null) {
        this.selectSingleCell({ row: activeCell.row, col: previousCol }, table.sheetId);
        return true;
      }

      const previousRow = this.findVisibleAxisIndexWithin(
        "row",
        activeCell.row - 1,
        -1,
        dataBodyBounds.topLeft.row,
        dataBodyBounds.bottomRight.row,
        table.sheetId,
      );
      if (previousRow !== null) {
        const lastVisibleCol = this.findVisibleAxisIndexWithin(
          "column",
          tableBounds.bottomRight.col,
          -1,
          tableBounds.topLeft.col,
          tableBounds.bottomRight.col,
          table.sheetId,
        );
        if (lastVisibleCol === null) return false;
        this.selectSingleCell({
          row: previousRow,
          col: lastVisibleCol,
        }, table.sheetId);
        return true;
      }

      return false;
    }

    const nextCol = this.findVisibleAxisIndexWithin(
      "column",
      activeCell.col + 1,
      1,
      tableBounds.topLeft.col,
      tableBounds.bottomRight.col,
      table.sheetId,
    );
    if (nextCol !== null) {
      this.selectSingleCell({ row: activeCell.row, col: nextCol }, table.sheetId);
      return true;
    }

    const nextRow = this.findVisibleAxisIndexWithin(
      "row",
      activeCell.row + 1,
      1,
      dataBodyBounds.topLeft.row,
      dataBodyBounds.bottomRight.row,
      table.sheetId,
    );
    if (nextRow !== null) {
      const firstVisibleCol = this.findVisibleAxisIndexWithin(
        "column",
        tableBounds.topLeft.col,
        1,
        tableBounds.topLeft.col,
        tableBounds.bottomRight.col,
        table.sheetId,
      );
      if (firstVisibleCol === null) return false;
      this.selectSingleCell({
        row: nextRow,
        col: firstVisibleCol,
      }, table.sheetId);
      return true;
    }

    const insertIndex = dataBodyBounds.bottomRight.row - dataBodyBounds.topLeft.row + 1;
    const updatedTable = this.withDocumentHistoryResult(
      () => this.engine.insertTableRows(table.id, insertIndex, 1),
      (updated) => updated !== null,
    );
    if (!updatedTable) return false;

    const nextDataBodyBounds = getSpreadsheetTableDataBodyBounds(updatedTable);
    if (!nextDataBodyBounds) return false;

    const nextTableBounds = getSpreadsheetTableBounds(updatedTable);
    const firstVisibleCol = this.findVisibleAxisIndexWithin(
      "column",
      nextTableBounds.topLeft.col,
      1,
      nextTableBounds.topLeft.col,
      nextTableBounds.bottomRight.col,
      updatedTable.sheetId,
    );
    if (firstVisibleCol === null) return false;

    this.selectSingleCell({
      row: nextDataBodyBounds.bottomRight.row,
      col: firstVisibleCol,
    }, updatedTable.sheetId);
    return true;
  }

  private selectTableRows(table: SpreadsheetTable, startRow: number, rowCount: number): void {
    const bounds = getSpreadsheetTableBounds(table);
    const endRow = Math.max(startRow, Math.min(startRow + rowCount - 1, bounds.bottomRight.row));
    const anchor = {
      row: startRow,
      col: bounds.topLeft.col,
    };
    const extent = {
      row: endRow,
      col: bounds.bottomRight.col,
    };
    this.setSelectionFocus(anchor, table.sheetId);
    this.set({
      activeSheetId: table.sheetId,
      selection: this.buildSelectionState(anchor, extent, table.sheetId),
      ...this.resetEditingState(table.sheetId),
    });
  }

  private selectTableColumns(
    table: SpreadsheetTable,
    startColumnIndex: number,
    columnCount: number,
  ): void {
    const bounds = getSpreadsheetTableBounds(table);
    const visibleBounds = getSpreadsheetTableVisibleBounds(table) ?? bounds;
    const startCol = bounds.topLeft.col + startColumnIndex;
    const endCol = Math.max(startCol, Math.min(startCol + columnCount - 1, bounds.bottomRight.col));
    const anchor = {
      row: visibleBounds.topLeft.row,
      col: startCol,
    };
    const extent = {
      row: visibleBounds.bottomRight.row,
      col: endCol,
    };
    this.setSelectionFocus(anchor, table.sheetId);
    this.set({
      activeSheetId: table.sheetId,
      selection: this.buildSelectionState(anchor, extent, table.sheetId),
      ...this.resetEditingState(table.sheetId),
    });
  }

  private getFilterActionContext(): filterActions.FilterActionContext {
    return {
      engine: this.engine,
      activeSheetId: this.state.activeSheetId,
      selection: this.state.selection,
      blocked: !!this.state.editingCell || this.isFormulaMode(),
      withDocumentHistory: (action) => this.withDocumentHistory(action),
    };
  }

  private getStructuralActionContext(): structuralActions.StructuralActionContext {
    return {
      engine: this.engine,
      activeSheetId: this.state.activeSheetId,
      selection: this.state.selection,
      blocked: !!this.state.editingCell || this.isFormulaMode(),
      withDocumentHistory: (action) => this.withDocumentHistory(action),
      setSelectionFocus: (coord) => this.setSelectionFocus(coord),
      setSelection: (selection) => this.set({ selection }),
      buildSelectionState: (anchor, extent) => this.buildSelectionState(anchor, extent),
    };
  }

  private getClipboardActionContext(): clipboardActions.ClipboardActionContext {
    return {
      engine: this.engine,
      activeSheetId: this.state.activeSheetId,
      selection: this.state.selection,
      clipboard: this.state.clipboard,
      clipboardMode: this.state.clipboardMode,
      withDocumentHistory: (action) => this.withDocumentHistory(action),
      setSelectionFocus: (coord) => this.setSelectionFocus(coord),
      setState: (partial) => this.set(partial),
      buildSelectionState: (anchor, extent) => this.buildSelectionState(anchor, extent),
    };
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

  private setEditorSelectionState(
    start: number,
    end: number,
    preserveFormulaAutocomplete = false,
  ): void {
    const next = this.clampSelection(start, end);
    this.set({
      editorSelectionStart: next.start,
      editorSelectionEnd: next.end,
      editCursorPos: next.end,
      ...(preserveFormulaAutocomplete
        ? this.resetFormulaSignatureOptionState()
        : this.resetFormulaAssistState()),
    });
  }

  private resetFormulaAutocompleteState(): Pick<
    SessionState,
    "formulaAutocompleteIndex"
  > {
    return {
      formulaAutocompleteIndex: -1,
    };
  }

  private resetFormulaSignatureOptionState(): Pick<
    SessionState,
    "formulaSignatureOptionIndex"
  > {
    return {
      formulaSignatureOptionIndex: -1,
    };
  }

  private resetFormulaAssistState(): Pick<
    SessionState,
    "formulaAutocompleteIndex" | "formulaSignatureOptionIndex"
  > {
    return {
      ...this.resetFormulaAutocompleteState(),
      ...this.resetFormulaSignatureOptionState(),
    };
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
      ...this.resetFormulaAssistState(),
    };
  }

  private makeRefLabel(coord: CellCoord, refSheetId: string): string {
    const document = this.engine.getState();
    return buildFormulaReferenceLabel(coord, refSheetId, {
      sheets: document.sheets,
      namedRanges: document.namedRanges,
      tables: document.tables,
      editingSheetId: this.state.editingSheetId,
      editingCell: this.state.editingCell,
    });
  }

  private makeRangeLabel(anchor: CellCoord, end: CellCoord, refSheetId: string): string {
    const document = this.engine.getState();
    return buildFormulaRangeReferenceLabel(anchor, end, refSheetId, {
      sheets: document.sheets,
      namedRanges: document.namedRanges,
      tables: document.tables,
      editingSheetId: this.state.editingSheetId,
      editingCell: this.state.editingCell,
    });
  }

  private getRangeReferenceLabel(startCoord: CellCoord, endCoord: CellCoord): string {
    const start = coordToLabel(startCoord);
    const end = coordToLabel(endCoord);
    return start === end ? start : `${start}:${end}`;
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

  private prepareHeaderSelection(): boolean {
    if (this.isFormulaMode()) return false;

    if (this.state.editingCell) {
      this.commitEdit();
    }
    return true;
  }

  private isSelectionWholeColumn(
    selection: SelectionState,
    col: number,
    rows: number,
  ): boolean {
    return selection.ranges.some((range) => {
      const bounds = normalizeBounds(range);
      return (
        bounds.topLeft.row === 0
        && bounds.bottomRight.row === rows - 1
        && col >= bounds.topLeft.col
        && col <= bounds.bottomRight.col
      );
    });
  }

  private isSelectionWholeRow(
    selection: SelectionState,
    row: number,
    cols: number,
  ): boolean {
    return selection.ranges.some((range) => {
      const bounds = normalizeBounds(range);
      return (
        bounds.topLeft.col === 0
        && bounds.bottomRight.col === cols - 1
        && row >= bounds.topLeft.row
        && row <= bounds.bottomRight.row
      );
    });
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
      tables: document.tables,
      currentSheetId: this.state.editingSheetId ?? this.state.activeSheetId,
      currentCell: this.state.editingCell,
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

  getFormulaAssistState(): FormulaAssistState {
    return {
      autocompleteIndex: this.state.formulaAutocompleteIndex,
      signatureOptionIndex: this.state.formulaSignatureOptionIndex,
    };
  }

  getFormulaAssistModel(): FormulaAssistModel {
    const {
      autocompleteIndex,
      signatureOptionIndex,
    } = this.getFormulaAssistState();
    const autocompleteResult = autocompleteIndex >= 0
      ? this.getFormulaAutocompleteResult()
      : null;
    const signatureHelpResult = this.getFormulaSignatureHelpResult();

    return {
      argumentSeparator: this.getFormulaArgumentSeparator(),
      autocomplete: {
        activeIndex: autocompleteResult
          ? Math.max(
              0,
              Math.min(autocompleteIndex, autocompleteResult.suggestions.length - 1),
            )
          : 0,
        result: autocompleteResult,
      },
      signatureHelp: {
        activeOptionIndex: signatureHelpResult
          ? this.resolveFormulaSignatureOptionIndex(
              signatureHelpResult,
              signatureOptionIndex,
            ) ?? -1
          : -1,
        result: signatureHelpResult,
      },
    };
  }

  setFormulaAutocompleteIndex(index: number): void {
    this.set({
      formulaAutocompleteIndex: Math.max(0, index),
      formulaSignatureOptionIndex: -1,
    });
  }

  setFormulaSignatureOptionIndex(index: number): void {
    this.set({
      formulaSignatureOptionIndex: Math.max(0, index),
      formulaAutocompleteIndex: -1,
    });
  }

  dismissFormulaAutocomplete(): void {
    this.set(this.resetFormulaAutocompleteState());
  }

  resetFormulaAssist(): void {
    this.set(this.resetFormulaAssistState());
  }

  handleFormulaAssistKey(input: FormulaAssistKeyInput): boolean {
    const { autocompleteIndex, signatureOptionIndex } = this.getFormulaAssistState();
    const autocompleteResult = autocompleteIndex >= 0
      ? this.getFormulaAutocompleteResult()
      : null;

    if (autocompleteResult && autocompleteResult.suggestions.length > 0) {
      switch (input.key) {
        case "ArrowDown":
          this.setFormulaAutocompleteIndex(
            (autocompleteIndex + 1) % autocompleteResult.suggestions.length,
          );
          return true;
        case "ArrowUp":
          this.setFormulaAutocompleteIndex(
            (
              autocompleteIndex
              + autocompleteResult.suggestions.length
              - 1
            ) % autocompleteResult.suggestions.length,
          );
          return true;
        case "Enter":
        case "Tab":
          return this.applyFormulaAutocomplete();
        case "Escape":
          this.dismissFormulaAutocomplete();
          return true;
        default:
          return false;
      }
    }

    const optionState = this.getFormulaSignatureOptionState(signatureOptionIndex);
    if (!optionState) return false;

    switch (input.key) {
      case "ArrowDown":
        this.setFormulaSignatureOptionIndex(
          (optionState.activeIndex + 1) % optionState.options.length,
        );
        return true;
      case "ArrowUp":
        this.setFormulaSignatureOptionIndex(
          (
            optionState.activeIndex
            + optionState.options.length
            - 1
          ) % optionState.options.length,
        );
        return true;
      case "Enter":
      case "Tab":
        return this.applyFormulaSignatureOption(
          optionState.options[optionState.activeIndex]?.value ?? "",
        );
      default:
        return false;
    }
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
    const currentSheetId = this.state.editingSheetId ?? this.state.activeSheetId;
    const currentCell = this.state.editingCell ?? undefined;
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
      resolveStructuredReference(reference) {
        return resolveStructuredReferenceHighlightRef(
          reference,
          document,
          currentSheetId,
          currentCell,
        );
      },
    });
  }

  getFormulaRefTextSegments(
    refs: readonly FormulaRef[] = this.getFormulaRefs(),
  ): FormulaRefTextSegment[] {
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

  applyFormulaAutocomplete(index: number = this.state.formulaAutocompleteIndex): boolean {
    if (index < 0) return false;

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
      ...this.resetFormulaAssistState(),
    });
    if (suggestion.continueAutocomplete && this.getFormulaAutocompleteResult()) {
      this.set({
        formulaAutocompleteIndex: 0,
        formulaSignatureOptionIndex: -1,
      });
    }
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
      ...this.resetFormulaAssistState(),
    });
    return true;
  }

  executeEditorCommand(command: SpreadsheetEditorCommand): SpreadsheetEditorCommandResult {
    switch (command.kind) {
      case "applyFormulaAutocomplete": {
        const applied = command.index === undefined
          ? this.applyFormulaAutocomplete()
          : this.applyFormulaAutocomplete(command.index);
        if (applied) {
          this.dismissClipboardOverlay();
        }
        return { handled: applied };
      }
      case "applyFormulaSignatureOption": {
        const applied = this.applyFormulaSignatureOption(command.value);
        if (applied) {
          this.dismissClipboardOverlay();
        }
        return { handled: applied };
      }
      case "commitEdit":
        if (!this.state.editingCell) return { handled: false };
        this.commitEdit();
        this.dismissClipboardOverlay();
        return { handled: true };
      case "doubleClickCell":
        this.doubleClickCell(command.coord);
        this.dismissClipboardOverlay();
        return { handled: true };
      case "handleFormulaAssistKey": {
        const handled = this.handleFormulaAssistKey({ key: command.key });
        if (handled && (command.key === "Enter" || command.key === "Tab")) {
          this.dismissClipboardOverlay();
        }
        return { handled };
      }
      case "setEditorSelection": {
        if (!this.state.editingCell) return { handled: false };
        const end = command.end ?? command.start;
        if (
          this.state.editorSelectionStart === command.start
          && this.state.editorSelectionEnd === end
        ) {
          return { handled: false };
        }
        this.setEditorSelection(
          command.start,
          end,
          command.preserveFormulaAutocomplete === true,
        );
        this.dismissClipboardOverlay();
        return { handled: true };
      }
      case "setFormulaAutocompleteIndex":
        this.setFormulaAutocompleteIndex(command.index);
        return { handled: true };
      case "setFormulaSignatureOptionIndex":
        this.setFormulaSignatureOptionIndex(command.index);
        return { handled: true };
      case "startEditing":
        this.startEditing(command.initialValue);
        this.dismissClipboardOverlay();
        return { handled: true };
      case "updateEditValue": {
        if (!this.state.editingCell) {
          if (!command.startIfNotEditing) return { handled: false };
          this.startEditing(command.value);
        } else {
          this.setEditValue(command.value);
        }
        this.setEditorSelection(
          command.selectionStart,
          command.selectionEnd ?? command.selectionStart,
          true,
        );
        this.setFormulaAutocompleteIndex(0);
        this.dismissClipboardOverlay();
        return { handled: true };
      }
    }
  }

  dispatchEditorCommand(command: unknown): SpreadsheetEditorCommandResult {
    if (!isSpreadsheetEditorCommand(command)) return { handled: false };
    return this.executeEditorCommand(command);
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
      ...this.resetFormulaAssistState(),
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
  setEditorSelection(
    start: number,
    end: number = start,
    preserveFormulaAutocomplete = false,
  ): void {
    if (!this.state.editingCell) return;
    this.setEditorSelectionState(start, end, preserveFormulaAutocomplete);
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
      ...this.resetFormulaAssistState(),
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
      ...this.resetFormulaAssistState(),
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
    if (dRow === 0 && dCol !== 0 && this.tabWithinActiveTable(dCol < 0)) {
      return;
    }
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
      ...this.resetFormulaAssistState(),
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

  /**
   * Selects every visible spreadsheet cell from the grid headers.
   */
  selectAllHeaders(rows: number, cols: number): boolean {
    if (!this.prepareHeaderSelection()) return false;

    this.setSelection(
      { row: 0, col: 0 },
      { row: rows - 1, col: cols - 1 },
    );
    return true;
  }

  /**
   * Selects a whole column from the grid column header.
   */
  selectColumnHeader(
    col: number,
    rows: number,
    shift = false,
    additive = false,
  ): boolean {
    if (!this.prepareHeaderSelection()) return false;

    if (shift) {
      const anchorCol = this.state.selection.activeCell.col;
      this.setSelection(
        { row: 0, col: anchorCol },
        { row: rows - 1, col },
      );
    } else if (additive) {
      this.addSelectionRange(
        { row: 0, col },
        { row: rows - 1, col },
      );
    } else {
      this.setSelection(
        { row: 0, col },
        { row: rows - 1, col },
      );
    }

    return true;
  }

  /**
   * Selects a whole row from the grid row header.
   */
  selectRowHeader(
    row: number,
    cols: number,
    shift = false,
    additive = false,
  ): boolean {
    if (!this.prepareHeaderSelection()) return false;

    if (shift) {
      const anchorRow = this.state.selection.activeCell.row;
      this.setSelection(
        { row: anchorRow, col: 0 },
        { row, col: cols - 1 },
      );
    } else if (additive) {
      this.addSelectionRange(
        { row, col: 0 },
        { row, col: cols - 1 },
      );
    } else {
      this.setSelection(
        { row, col: 0 },
        { row, col: cols - 1 },
      );
    }

    return true;
  }

  /**
   * Extends the active column-header selection during header drag.
   */
  extendColumnHeaderSelection(col: number, rows: number): boolean {
    if (!this.prepareHeaderSelection()) return false;

    this.extendSelection({ row: rows - 1, col });
    return true;
  }

  /**
   * Extends the active row-header selection during header drag.
   */
  extendRowHeaderSelection(row: number, cols: number): boolean {
    if (!this.prepareHeaderSelection()) return false;

    this.extendSelection({ row, col: cols - 1 });
    return true;
  }

  /**
   * Ensures a column context menu opens with the clicked column selected.
   */
  prepareColumnHeaderContextMenuSelection(col: number, rows: number): boolean {
    if (this.state.editingCell || this.isFormulaMode()) {
      return false;
    }

    if (!this.isSelectionWholeColumn(this.state.selection, col, rows)) {
      return this.selectColumnHeader(col, rows, false, false);
    }

    return true;
  }

  /**
   * Ensures a row context menu opens with the clicked row selected.
   */
  prepareRowHeaderContextMenuSelection(row: number, cols: number): boolean {
    if (this.state.editingCell || this.isFormulaMode()) {
      return false;
    }

    if (!this.isSelectionWholeRow(this.state.selection, row, cols)) {
      return this.selectRowHeader(row, cols, false, false);
    }

    return true;
  }

  /**
   * Ensures a body context menu opens with the target cell represented.
   */
  prepareBodyContextMenuSelection(coord: CellCoord, selected: boolean): boolean {
    if (this.state.editingCell || this.isFormulaMode()) {
      return false;
    }

    if (!selected) {
      this.setActiveCell(coord);
    }
    return true;
  }

  /**
   * Selects a table hit-test range from the renderer/runtime.
   */
  selectTableRange(bounds: RectBounds, additive = false): boolean {
    if (this.isFormulaMode()) return false;

    if (this.state.editingCell) {
      this.commitEdit();
    }

    if (additive) {
      this.addSelectionRange(bounds.topLeft, bounds.bottomRight);
    } else {
      this.setSelection(bounds.topLeft, bounds.bottomRight);
    }
    return true;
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
   * Creates a document table from the current selection.
   * A single-cell selection expands to the cell's current region, matching spreadsheet UI behavior.
   */
  createTableFromSelection(
    options: CreateSpreadsheetTableOptions = {},
  ): SpreadsheetTable | null {
    if (this.state.selection.ranges.length !== 1) return null;

    const selectionBounds = normalizeBounds(getSelectionBounds(this.state.selection));
    const bounds = isSingleCellBounds(selectionBounds)
      ? this.engine.getCurrentRegion(this.state.activeSheetId, this.state.selection.activeCell)
      : selectionBounds;
    if (!bounds) return null;

    return this.createTableFromBounds(this.state.activeSheetId, bounds, options);
  }

  /**
   * Creates a document table from the current region around the active cell.
   */
  createTableFromCurrentRegion(
    options: CreateSpreadsheetTableOptions = {},
  ): SpreadsheetTable | null {
    const bounds = this.engine.getCurrentRegion(
      this.state.activeSheetId,
      this.state.selection.activeCell,
    );
    if (!bounds) return null;

    return this.createTableFromBounds(this.state.activeSheetId, bounds, options);
  }

  /**
   * Returns the Excel-style absolute reference used to prefill Create Table.
   */
  getCreateTableRangeLabel(): string {
    const selectionBounds = this.state.selection.ranges.length === 1
      ? normalizeBounds(getSelectionBounds(this.state.selection))
      : null;
    const bounds = selectionBounds && isSingleCellBounds(selectionBounds)
      ? this.engine.getCurrentRegion(this.state.activeSheetId, this.state.selection.activeCell)
      : selectionBounds;
    const fallback = {
      topLeft: { ...this.state.selection.activeCell },
      bottomRight: { ...this.state.selection.activeCell },
    };

    return `=${formatAbsoluteRangeLabel(bounds ?? fallback)}`;
  }

  /**
   * Creates a document table from a user-entered reference such as =$A$1:$C$8.
   */
  createTableFromReference(
    input: string,
    options: CreateSpreadsheetTableOptions = {},
  ): SpreadsheetCreateTableResult {
    const target = this.engine.resolveGoToTarget(
      stripFormulaPrefix(input),
      this.state.activeSheetId,
    );
    if (!target.ok) return target;
    if (target.target.kind === "special") {
      return { ok: false, code: "invalidReference" };
    }

    const table = this.createTableFromBounds(
      target.target.sheetId,
      normalizeBounds(target.target.range),
      options,
    );
    if (!table) return { ok: false, code: "invalidTableRange" };

    return { ok: true, table };
  }

  executeCreateTableCommand(command: SpreadsheetCreateTableCommand): SpreadsheetCreateTableResult {
    switch (command.kind) {
      case "createTableFromReference":
        return this.createTableFromReference(command.reference, {
          hasHeaders: command.hasHeaders,
        });
    }
  }

  dispatchCreateTableCommand(command: unknown): SpreadsheetCreateTableResult {
    if (!isSpreadsheetCreateTableCommand(command)) {
      return { ok: false, code: "invalidReference" };
    }

    const result = this.executeCreateTableCommand(command);
    if (result.ok) {
      this.dismissClipboardOverlay();
    }
    return result;
  }

  resizeTable(tableIdOrName: string, bounds: RectBounds): SpreadsheetTable | null {
    const tableBounds = normalizeBounds(bounds);
    const table = this.withDocumentHistoryResult(
      () => this.engine.resizeTable(tableIdOrName, tableBounds),
      (resized) => resized !== null,
    );
    if (!table) return null;

    this.setSelectionFocus(tableBounds.topLeft, table.sheetId);
    this.set({
      activeSheetId: table.sheetId,
      selection: this.buildSelectionState(tableBounds.topLeft, tableBounds.bottomRight, table.sheetId),
      ...this.resetEditingState(table.sheetId),
    });
    return table;
  }

  setTableTotalRow(tableIdOrName: string, showTotals: boolean): SpreadsheetTable | null {
    return this.withDocumentHistoryResult(
      () => this.engine.setTableTotalRow(tableIdOrName, showTotals),
      (table) => table !== null,
    );
  }

  setTableColumnTotal(
    tableIdOrName: string,
    columnIdOrIndex: string | number,
    totalFunction: SpreadsheetTableTotalFunction,
  ): SpreadsheetTable | null {
    return this.withDocumentHistoryResult(
      () => this.engine.setTableColumnTotal(tableIdOrName, columnIdOrIndex, totalFunction),
      (table) => table !== null,
    );
  }

  executeTableStructureCommand(
    command: SpreadsheetTableStructureCommand,
  ): SpreadsheetTable | null {
    switch (command.kind) {
      case "resizeTable":
        return this.resizeTable(command.tableId, command.bounds);
      case "setTableColumnTotal":
        return this.setTableColumnTotal(
          command.tableId,
          command.columnIdOrIndex,
          command.totalFunction,
        );
    }
  }

  dispatchTableStructureCommand(
    command: SpreadsheetTableStructureCommand,
  ): SpreadsheetTable | null {
    const table = this.executeTableStructureCommand(command);
    if (table) {
      this.dismissClipboardOverlay();
    }
    return table;
  }

  executeTableTotalRowCommand(command: SpreadsheetTableTotalRowCommand): SpreadsheetTable | null {
    switch (command.kind) {
      case "setTableColumnTotal":
        return this.setTableColumnTotal(
          command.tableId,
          command.columnIndex,
          command.totalFunction,
        );
    }
  }

  dispatchTableTotalRowCommand(command: SpreadsheetTableTotalRowCommand): boolean {
    const table = this.executeTableTotalRowCommand(command);
    if (table) {
      this.dismissClipboardOverlay();
    }
    return table !== null;
  }

  getTableTotalRowCommandModel(
    tableId: string,
    columnIndex: number,
  ): SpreadsheetTableTotalRowCommandModel {
    return {
      createSetTotalCommand: (totalFunction) => ({
        kind: "setTableColumnTotal",
        tableId,
        columnIndex,
        totalFunction,
      }),
      dispatchCommand: (command) => this.dispatchTableTotalRowCommand(command),
    };
  }

  setTableStyleOptions(
    tableIdOrName: string,
    options: Partial<SpreadsheetTableStyleOptions>,
  ): SpreadsheetTable | null {
    return this.withDocumentHistoryResult(
      () => this.engine.setTableStyleOptions(tableIdOrName, options),
      (table) => table !== null,
    );
  }

  executeToolbarTableCommand(command: SpreadsheetToolbarTableCommand): boolean {
    switch (command.kind) {
      case "removeTable":
        return this.removeTable(command.tableId);
      case "removeTableDuplicates":
        return this.removeTableDuplicates(command.tableId, command.columnIndexes) !== null;
      case "renameTable":
        return this.renameTable(command.tableId, command.name);
      case "setTableStyleOption":
        return this.setTableStyleOptions(command.tableId, {
          [command.option]: command.value,
        }) !== null;
      case "setTableTotalRow":
        return this.setTableTotalRow(command.tableId, command.value) !== null;
      case "sortTableByColumns":
        return this.sortTableByColumns(command.tableId, command.sortKeys) !== null;
    }
  }

  dispatchToolbarTableCommand(command: unknown): boolean {
    if (!isSpreadsheetToolbarTableCommand(command)) return false;

    const changed = this.executeToolbarTableCommand(command);
    if (changed) {
      this.dismissClipboardOverlay();
    }
    return changed;
  }

  renameTable(tableIdOrName: string, name: string): boolean {
    return this.withDocumentHistoryResult(
      () => this.engine.renameTable(tableIdOrName, name),
      (renamed) => renamed,
    );
  }

  removeTable(tableIdOrName: string): boolean {
    return this.withDocumentHistoryResult(
      () => this.engine.removeTable(tableIdOrName),
      (removed) => removed,
    );
  }

  removeTableDuplicates(
    tableIdOrName: string,
    columnIndexes: readonly number[],
  ): SpreadsheetTableRemoveDuplicatesResult | null {
    const result = this.withDocumentHistoryResult(
      () => this.engine.removeTableDuplicates(tableIdOrName, columnIndexes),
      (removed) => !!removed && removed.removedRowCount > 0,
    );
    if (!result || result.removedRowCount <= 0) return result;

    const bounds = getSpreadsheetTableVisibleBounds(result.table)
      ?? getSpreadsheetTableBounds(result.table);
    this.setSelectionFocus(bounds.topLeft, result.table.sheetId);
    this.set({
      activeSheetId: result.table.sheetId,
      selection: this.buildSelectionState(bounds.topLeft, bounds.bottomRight, result.table.sheetId),
      ...this.resetEditingState(result.table.sheetId),
    });
    return result;
  }

  sortTableByColumns(
    tableIdOrName: string,
    sortKeys: readonly SpreadsheetTableSortKey[],
  ): SpreadsheetTableSortResult | null {
    const result = this.withDocumentHistoryResult(
      () => this.engine.sortTableByColumns(tableIdOrName, sortKeys),
      (sorted) => !!sorted && (sorted.rowOrderChanged || sorted.sortStateChanged),
    );
    if (!result) return null;

    const bounds = getSpreadsheetTableVisibleBounds(result.table)
      ?? getSpreadsheetTableBounds(result.table);
    this.setSelectionFocus(bounds.topLeft, result.table.sheetId);
    this.set({
      activeSheetId: result.table.sheetId,
      selection: this.buildSelectionState(bounds.topLeft, bounds.bottomRight, result.table.sheetId),
      ...this.resetEditingState(result.table.sheetId),
    });
    return result;
  }

  canEditActiveTableRows(): boolean {
    return this.getActiveTableBodyRowContext() !== null;
  }

  canEditActiveTableColumns(): boolean {
    return this.getActiveTableColumnContext() !== null;
  }

  insertTableRowsAbove(): boolean {
    const context = this.getActiveTableBodyRowContext();
    if (!context) return false;

    const table = this.withDocumentHistoryResult(
      () => this.engine.insertTableRows(context.table.id, context.rowIndex, context.rowCount),
      (updated) => updated !== null,
    );
    if (!table) return false;

    this.selectTableRows(table, context.bodyStartRow + context.rowIndex, context.rowCount);
    return true;
  }

  insertTableRowsBelow(): boolean {
    const context = this.getActiveTableBodyRowContext();
    if (!context) return false;

    const insertIndex = context.rowIndex + context.rowCount;
    const table = this.withDocumentHistoryResult(
      () => this.engine.insertTableRows(context.table.id, insertIndex, context.rowCount),
      (updated) => updated !== null,
    );
    if (!table) return false;

    this.selectTableRows(table, context.bodyStartRow + insertIndex, context.rowCount);
    return true;
  }

  deleteTableRows(): boolean {
    const context = this.getActiveTableBodyRowContext();
    if (!context) return false;

    const table = this.withDocumentHistoryResult(
      () => this.engine.deleteTableRows(context.table.id, context.rowIndex, context.rowCount),
      (updated) => updated !== null,
    );
    if (!table) return false;

    const nextBodyBounds = getSpreadsheetTableDataBodyBounds(table);
    const targetRow = nextBodyBounds
      ? Math.min(context.bodyStartRow + context.rowIndex, nextBodyBounds.bottomRight.row)
      : getSpreadsheetTableBounds(table).topLeft.row;
    this.selectTableRows(table, targetRow, 1);
    return true;
  }

  insertTableColumnsLeft(): boolean {
    const context = this.getActiveTableColumnContext();
    if (!context) return false;

    const table = this.withDocumentHistoryResult(
      () => this.engine.insertTableColumns(context.table.id, context.columnIndex, context.columnCount),
      (updated) => updated !== null,
    );
    if (!table) return false;

    this.selectTableColumns(table, context.columnIndex, context.columnCount);
    return true;
  }

  insertTableColumnsRight(): boolean {
    const context = this.getActiveTableColumnContext();
    if (!context) return false;

    const insertIndex = context.columnIndex + context.columnCount;
    const table = this.withDocumentHistoryResult(
      () => this.engine.insertTableColumns(context.table.id, insertIndex, context.columnCount),
      (updated) => updated !== null,
    );
    if (!table) return false;

    this.selectTableColumns(table, insertIndex, context.columnCount);
    return true;
  }

  deleteTableColumns(): boolean {
    const context = this.getActiveTableColumnContext();
    if (!context) return false;

    const table = this.withDocumentHistoryResult(
      () => this.engine.deleteTableColumns(context.table.id, context.columnIndex, context.columnCount),
      (updated) => updated !== null,
    );
    if (!table) return false;

    const tableBounds = getSpreadsheetTableBounds(table);
    const nextColumnCount = tableBounds.bottomRight.col - tableBounds.topLeft.col + 1;
    this.selectTableColumns(table, Math.min(context.columnIndex, nextColumnCount - 1), 1);
    return true;
  }

  /**
   * Returns recent Go To targets for the current edit session.
   */
  getRecentGoToTargets(): string[] {
    return [...this.state.recentGoToTargets];
  }

  getGoToDialogViewModel(): SpreadsheetGoToDialogViewModel {
    const { namedRanges } = this.engine.getState();

    return {
      namedRangeNames: Object.values(namedRanges)
        .map((namedRange) => namedRange.name)
        .sort((left, right) => left.localeCompare(right)),
      recentTargets: this.getRecentGoToTargets(),
    };
  }

  /**
   * Resolves a Go To target and moves the active selection to it.
   */
  goTo(input: string): SpreadsheetGoToResult {
    const result = this.engine.resolveGoToTarget(input, this.state.activeSheetId);
    if (!result.ok) return result;

    return this.applyGoToTarget(result.target);
  }

  executeGoToCommand(command: SpreadsheetGoToCommand): SpreadsheetGoToResult {
    switch (command.kind) {
      case "goTo":
        return this.goTo(command.target);
      case "goToSpecial":
        return this.goToSpecial(command.specialKind, command.options);
    }
  }

  dispatchGoToCommand(command: unknown): SpreadsheetGoToResult {
    if (!isSpreadsheetGoToCommand(command)) {
      return { ok: false, code: "invalidReference" };
    }

    const result = this.executeGoToCommand(command);
    if (result.ok) {
      this.dismissClipboardOverlay();
    }
    return result;
  }

  commitNameBoxValue(value: string): SpreadsheetNameBoxCommitResult {
    const target = value.trim();
    if (target === "" || target === this.getSelectionNameBoxLabel()) {
      return { ok: true, mode: "noop" };
    }

    const goToResult = this.goTo(target);
    if (goToResult.ok) {
      return { ok: true, mode: "goTo" };
    }

    if (this.defineNamedRange(target)) {
      return { ok: true, mode: "defineNamedRange" };
    }

    return { ok: false, code: goToResult.code };
  }

  executeNameBoxCommand(command: SpreadsheetNameBoxCommand): SpreadsheetNameBoxCommitResult {
    switch (command.kind) {
      case "commitNameBoxValue":
        return this.commitNameBoxValue(command.value);
    }
  }

  dispatchNameBoxCommand(command: unknown): SpreadsheetNameBoxCommitResult {
    if (!isSpreadsheetNameBoxCommand(command)) {
      return { ok: false, code: "invalidReference" };
    }

    const result = this.executeNameBoxCommand(command);
    if (result.ok && result.mode !== "noop") {
      this.dismissClipboardOverlay();
    }
    return result;
  }

  /**
   * Returns all Find matches in the active sheet or workbook without changing selection.
   */
  findAll(options: SpreadsheetFindSessionOptions): SpreadsheetFindMatch[] {
    return this.engine.findCells({
      ...options,
      sheetId: this.state.activeSheetId,
    });
  }

  dispatchFindDialogCommand<T extends SpreadsheetFindDialogCommand>(
    command: T,
  ): SpreadsheetFindDialogCommandResult<T> {
    switch (command.kind) {
      case "findAll":
        return this.findAll(command.options) as SpreadsheetFindDialogCommandResult<T>;
      case "findNext": {
        const result = this.findNext(command.options);
        if (result.ok) {
          this.dismissClipboardOverlay();
        }
        return result as SpreadsheetFindDialogCommandResult<T>;
      }
      case "replaceAll": {
        const result = this.replaceAll(command.options);
        if (result.ok) {
          this.dismissClipboardOverlay();
        }
        return result as SpreadsheetFindDialogCommandResult<T>;
      }
      case "replaceMatch": {
        const result = this.replaceMatch(command.match, command.options);
        if (result.ok) {
          this.dismissClipboardOverlay();
        }
        return result as SpreadsheetFindDialogCommandResult<T>;
      }
      case "replaceNext": {
        const result = this.replaceNext(command.options);
        if (result.ok) {
          this.dismissClipboardOverlay();
        }
        return result as SpreadsheetFindDialogCommandResult<T>;
      }
      case "selectFindMatch": {
        const selected = this.selectFindMatch(command.match);
        if (selected) {
          this.dismissClipboardOverlay();
        }
        return selected as SpreadsheetFindDialogCommandResult<T>;
      }
    }
  }

  /**
   * Runs Excel-like Find Next from the active cell and selects the next match.
   */
  findNext(options: SpreadsheetFindSessionOptions): SpreadsheetFindNextResult {
    const { activeCell } = this.state.selection;
    const result = this.engine.findNextCell({
      ...options,
      sheetId: this.state.activeSheetId,
      startAfter: {
        sheetId: this.state.activeSheetId,
        row: activeCell.row,
        col: activeCell.col,
      },
    });
    if (!result.ok) return result;

    this.selectFindMatch(result.match);

    return result;
  }

  private createReplaceCellWrite(match: SpreadsheetFindMatch, input: string): CellWrite | null {
    const sheet = this.engine.getState().sheets[match.sheetId];
    const cell = sheet?.cells[cellKey(match.row, match.col)];
    if (!cell) return null;

    if (input.trim() === "") {
      return {
        kind: "clear-input",
        sheetId: match.sheetId,
        row: match.row,
        col: match.col,
      };
    }

    return {
      kind: "input",
      sheetId: match.sheetId,
      row: match.row,
      col: match.col,
      input,
      format: cell.format,
    };
  }

  private findCurrentReplaceMatch(
    match: SpreadsheetFindMatch,
    options: Omit<SpreadsheetReplaceSessionOptions, "replacement">,
  ): SpreadsheetFindMatch | null {
    return this.engine.findCells({
      ...options,
      lookIn: "formulas",
      sheetId: match.sheetId,
      within: "sheet",
      range: {
        start: { row: match.row, col: match.col },
        end: { row: match.row, col: match.col },
      },
    })[0] ?? null;
  }

  private replaceResolvedMatch(
    match: SpreadsheetFindMatch,
    options: Omit<SpreadsheetReplaceSessionOptions, "replacement">,
    replacement: string,
  ): SpreadsheetReplaceResult {
    const replacementResult = replaceSpreadsheetFindText(
      match.text,
      options.query,
      replacement,
      {
        matchCase: options.matchCase,
        matchEntireCell: options.matchEntireCell,
      },
    );
    if (!replacementResult || replacementResult.count === 0) {
      this.selectFindMatch(match);
      return {
        ok: true,
        match,
        replacementCount: 0,
      };
    }

    const write = this.createReplaceCellWrite(match, replacementResult.text);
    const replacementCount = this.withDocumentHistoryResult(
      () => {
        if (!write) return 0;
        this.engine.writeCells([write]);
        return replacementResult.count;
      },
      (count) => count > 0,
    );

    this.selectFindMatch(match);

    return {
      ok: true,
      match,
      replacementCount,
    };
  }

  /**
   * Replaces the next match in cell contents/formulas and records it as one undoable edit.
   */
  replaceNext(options: SpreadsheetReplaceSessionOptions): SpreadsheetReplaceResult {
    const { replacement, ...findOptions } = options;
    const { activeCell } = this.state.selection;
    const result = this.engine.findNextCell({
      ...findOptions,
      lookIn: "formulas",
      sheetId: this.state.activeSheetId,
      startAfter: {
        sheetId: this.state.activeSheetId,
        row: activeCell.row,
        col: activeCell.col,
      },
    });
    if (!result.ok) return result;

    return this.replaceResolvedMatch(result.match, findOptions, replacement);
  }

  /**
   * Replaces a previously selected Find match if that cell still matches the Replace query.
   */
  replaceMatch(
    match: SpreadsheetFindMatch,
    options: SpreadsheetReplaceSessionOptions,
  ): SpreadsheetReplaceResult {
    const { replacement, ...findOptions } = options;
    if (findOptions.query === "") return { ok: false, code: "empty" };

    const currentMatch = this.findCurrentReplaceMatch(match, findOptions);
    if (!currentMatch) return { ok: false, code: "noMatch" };

    return this.replaceResolvedMatch(currentMatch, findOptions, replacement);
  }

  /**
   * Replaces all matches in cell contents/formulas and records the batch as one undoable edit.
   */
  replaceAll(options: SpreadsheetReplaceSessionOptions): SpreadsheetReplaceAllResult {
    const { replacement, ...findOptions } = options;
    if (findOptions.query === "") return { ok: false, code: "empty" };

    const matches = this.engine.findCells({
      ...findOptions,
      lookIn: "formulas",
      sheetId: this.state.activeSheetId,
    });
    if (matches.length === 0) return { ok: false, code: "noMatch" };

    const writes: CellWrite[] = [];
    let replacementCount = 0;
    for (const match of matches) {
      const replacementResult = replaceSpreadsheetFindText(
        match.text,
        findOptions.query,
        replacement,
        {
          matchCase: findOptions.matchCase,
          matchEntireCell: findOptions.matchEntireCell,
          replaceAllOccurrences: true,
        },
      );
      if (!replacementResult || replacementResult.count === 0) continue;

      const write = this.createReplaceCellWrite(match, replacementResult.text);
      if (!write) continue;

      writes.push(write);
      replacementCount += replacementResult.count;
    }

    const appliedCount = this.withDocumentHistoryResult(
      () => {
        if (writes.length > 0) {
          this.engine.writeCells(writes);
        }
        return replacementCount;
      },
      (count) => count > 0,
    );

    return {
      ok: true,
      replacementCount: appliedCount,
    };
  }

  /**
   * Selects a previously returned Find match without treating it as a Go To history entry.
   */
  selectFindMatch(match: SpreadsheetFindMatch): boolean {
    const document = this.engine.getState();
    if (!document.sheets[match.sheetId]) return false;
    if (
      !Number.isInteger(match.row)
      || !Number.isInteger(match.col)
      || match.row < 0
      || match.col < 0
      || match.row >= document.config.rows
      || match.col >= document.config.cols
    ) {
      return false;
    }

    const coord = { row: match.row, col: match.col };
    const selection = this.buildSelectionState(coord, coord, match.sheetId);
    this.selectionFocus = selection.activeCell;
    this.set({
      ...this.resetEditingState(match.sheetId),
      selection,
    });

    return true;
  }

  /**
   * Executes a Go To Special selection command on the active sheet.
   */
  goToSpecial(
    kind: SpreadsheetGoToSpecialKind,
    options?: SpreadsheetGoToSpecialOptions,
  ): SpreadsheetGoToResult {
    const sheetId = this.state.activeSheetId;
    const { activeCell } = this.state.selection;

    if (kind === "currentRegion") {
      const region = this.engine.getCurrentRegion(sheetId, activeCell);
      if (!region) return { ok: false, code: "noCurrentRegion" };

      return this.applyGoToTarget({
        kind: "reference",
        sheetId,
        range: {
          start: { ...region.topLeft },
          end: { ...region.bottomRight },
        },
        label: this.getRangeReferenceLabel(region.topLeft, region.bottomRight),
      });
    }

    if (kind === "lastCell") {
      const cell = this.engine.getLastUsedCell(sheetId);
      if (!cell) return { ok: false, code: "noUsedCell" };

      return this.applyGoToTarget({
        kind: "reference",
        sheetId,
        range: {
          start: { ...cell },
          end: { ...cell },
        },
        label: coordToLabel(cell),
      });
    }

    if (kind === "visibleCellsOnly") {
      const ranges = this.getGoToSpecialVisibleCellRanges(sheetId);
      if (ranges.length === 0) {
        return { ok: false, code: "noMatchingCells" };
      }

      return this.applyGoToTarget({
        kind: "special",
        sheetId,
        ranges,
        label: "Visible cells only",
      });
    }

    if (!isSpecialCellPredicateKind(kind)) {
      return { ok: false, code: "noMatchingCells" };
    }

    const ranges = this.getGoToSpecialCellRanges(sheetId, kind, options);
    if (ranges.length === 0) {
      return { ok: false, code: "noMatchingCells" };
    }

    return this.applyGoToTarget({
      kind: "special",
      sheetId,
      ranges,
      label: GO_TO_SPECIAL_CELL_LABELS[kind],
    });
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
    if (this.tabWithinActiveTable(shift)) return;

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

  executeToolbarClearCommand(command: SpreadsheetToolbarClearCommand): boolean {
    if (this.state.editingCell) return false;

    switch (command.kind) {
      case "clearAll":
        this.clearSelectedAll();
        return true;
      case "clearContent":
        this.clearSelection();
        return true;
      case "clearFormatting":
        this.clearSelectedFormatting();
        return true;
    }
  }

  dispatchToolbarClearCommand(command: unknown): boolean {
    if (!isSpreadsheetToolbarClearCommand(command)) return false;

    const handled = this.executeToolbarClearCommand(command);
    if (handled) {
      this.dismissClipboardOverlay();
    }
    return handled;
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
    if (!validateConditionalFormatCondition(condition, this.engine.getFormulaFunctionRegistry())) return false;
    const normalizedFormat = normalizeConditionalFormatFormat(condition, format);
    if (!normalizedFormat) return false;

    const normalizedRanges = normalizeConditionalFormatRangesForGrid(
      ranges,
      this.engine.getState().config,
    );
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
    if (!validateConditionalFormatCondition(condition, this.engine.getFormulaFunctionRegistry())) return false;
    const normalizedFormat = normalizeConditionalFormatFormat(condition, format);
    if (!normalizedFormat) return false;

    const sheet = this.engine.getSheet(this.state.activeSheetId);
    const existingRule = sheet?.conditionalFormats?.find((rule) => rule.id === ruleId);
    if (!existingRule) return false;

    const normalizedRanges = normalizeConditionalFormatRangesForGrid(
      ranges ?? existingRule.ranges.map((range) => ({
        start: { ...range.start },
        end: { ...range.end },
      })),
      this.engine.getState().config,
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

    const normalizedRanges = normalizeConditionalFormatRangesForGrid(
      this.state.selection.ranges,
      this.engine.getState().config,
    );
    if (normalizedRanges.length === 0) return false;
    const sheet = this.engine.getSheet(this.state.activeSheetId);
    if (!doConditionalFormatRulesIntersectRanges(sheet?.conditionalFormats ?? [], normalizedRanges)) return false;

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

  executeConditionalFormatRuleCommand(
    command: SpreadsheetConditionalFormatRuleCommand,
  ): boolean {
    switch (command.kind) {
      case "addConditionalFormatRule":
        return this.addConditionalFormatRule(
          command.condition,
          command.format,
          command.ranges,
          command.stopIfTrue,
        );
      case "addCellValueConditionalFormatRule":
        return this.addCellValueConditionalFormatRule(
          command.condition,
          command.format,
          command.ranges,
          command.stopIfTrue,
        );
      case "addGreaterThanConditionalFormatRule":
        return this.addGreaterThanConditionalFormatRule(
          command.value,
          command.format,
          command.ranges,
          command.stopIfTrue,
        );
      case "updateConditionalFormatRule":
        return this.updateConditionalFormatRule(
          command.ruleId,
          command.condition,
          command.format,
          command.ranges,
          command.stopIfTrue,
        );
      case "updateCellValueConditionalFormatRule":
        return this.updateCellValueConditionalFormatRule(
          command.ruleId,
          command.condition,
          command.format,
          command.ranges,
          command.stopIfTrue,
        );
      case "updateGreaterThanConditionalFormatRule":
        return this.updateGreaterThanConditionalFormatRule(
          command.ruleId,
          command.value,
          command.format,
          command.ranges,
          command.stopIfTrue,
        );
      case "duplicateConditionalFormatRule":
        return this.duplicateConditionalFormatRule(command.ruleId);
      case "deleteConditionalFormatRule":
        return this.deleteConditionalFormatRule(command.ruleId);
      case "clearSelectedConditionalFormatRules":
        return this.clearSelectedConditionalFormatRules();
      case "clearAllConditionalFormatRules":
        return this.clearAllConditionalFormatRules();
      case "moveConditionalFormatRule":
        return this.moveConditionalFormatRule(command.ruleId, command.direction);
    }
  }

  dispatchConditionalFormatRuleCommand(
    command: SpreadsheetConditionalFormatRuleCommand,
  ): boolean {
    const changed = this.executeConditionalFormatRuleCommand(command);
    if (changed) {
      this.dismissClipboardOverlay();
    }
    return changed;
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
    const conditionalFormatRanges = normalizeConditionalFormatRangesForGrid(
      this.state.selection.ranges,
      this.engine.getState().config,
    );
    const hasConditionalFormatting = conditionalFormatRanges.length > 0
      && doConditionalFormatRulesIntersectRanges(
        sheet.conditionalFormats ?? [],
        conditionalFormatRanges,
      );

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
    const conditionalFormatRanges = normalizeConditionalFormatRangesForGrid(
      this.state.selection.ranges,
      this.engine.getState().config,
    );
    const shouldClearConditionalFormats = conditionalFormatRanges.length > 0
      && doConditionalFormatRulesIntersectRanges(
        sheet.conditionalFormats ?? [],
        conditionalFormatRanges,
      );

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

  executeToolbarBorderCommand(command: SpreadsheetToolbarBorderCommand): boolean {
    switch (command.kind) {
      case "applyBorderPreset":
        this.applyBorderPreset(command.preset);
        return true;
      case "setNextBorderColor":
        this.setNextBorderColor(command.color);
        return true;
      case "setNextBorderLineStyle":
        this.setNextBorderLineStyle(command.lineStyle);
        return true;
      case "setNextBorderWidth":
        this.setNextBorderWidth(command.width);
        return true;
    }
  }

  dispatchToolbarBorderCommand(command: unknown): boolean {
    if (!isSpreadsheetToolbarBorderCommand(command)) return false;

    const handled = this.executeToolbarBorderCommand(command);
    if (handled) {
      this.dismissClipboardOverlay();
    }
    return handled;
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

  executeToolbarMergeCommand(command: SpreadsheetToolbarMergeCommand): boolean {
    if (this.state.editingCell) return false;

    switch (command.kind) {
      case "mergeSelection":
        return this.mergeSelection(command.mode);
      case "splitSelection":
        return this.splitSelection();
    }
  }

  dispatchToolbarMergeCommand(command: unknown): boolean {
    if (!isSpreadsheetToolbarMergeCommand(command)) return false;

    const changed = this.executeToolbarMergeCommand(command);
    if (changed) {
      this.dismissClipboardOverlay();
    }
    return changed;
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

  executeToolbarFormattingCommand(command: SpreadsheetToolbarFormattingCommand): boolean {
    switch (command.kind) {
      case "setDisplayFormat":
        this.formatSelectedCells({ displayFormat: command.displayFormat });
        return true;
      case "setBackgroundColor":
        this.formatSelectedCells({ bgColor: command.color });
        return true;
      case "setFontFamily":
        this.formatSelectedCells({ fontFamily: command.fontFamily });
        return true;
      case "setFontSize":
        this.formatSelectedCells({ fontSize: command.fontSize });
        return true;
      case "setHorizontalAlign":
        this.formatSelectedCells({ align: command.align });
        return true;
      case "setTextColor":
        this.formatSelectedCells({ textColor: command.color });
        return true;
      case "stepDisplayFormatDecimalPlaces":
        this.formatSelectedCells({
          displayFormat: stepDisplayFormatDecimalPlaces(
            this.getActiveCellData()?.format?.displayFormat,
            command.delta,
          ),
        });
        return true;
      case "setVerticalAlign":
        this.formatSelectedCells({ verticalAlign: command.verticalAlign });
        return true;
      case "setWrapStyle":
        this.formatSelectedCells({ wrapStyle: command.wrapStyle });
        return true;
      case "toggleTextStyle":
        this.toggleFormat(command.style);
        return true;
    }
  }

  dispatchToolbarFormattingCommand(command: unknown): boolean {
    if (!isSpreadsheetToolbarFormattingCommand(command)) return false;

    const handled = this.executeToolbarFormattingCommand(command);
    if (handled) {
      this.dismissClipboardOverlay();
    }
    return handled;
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
    this.dismissClipboardOverlay();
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
    this.dismissClipboardOverlay();
  }

  executeToolbarHistoryClipboardCommand(
    command: SpreadsheetToolbarHistoryClipboardCommand,
  ): SpreadsheetToolbarHistoryClipboardCommandResult {
    switch (command.kind) {
      case "copy":
        if (this.state.editingCell) return { handled: false };
        this.copy();
        return {
          clipboardText: this.copySelectionAsTSV(),
          handled: true,
        };
      case "cut":
        if (this.state.editingCell) return { handled: false };
        this.cut();
        return {
          clipboardText: this.copySelectionAsTSV(),
          handled: true,
        };
      case "paste":
        if (this.state.editingCell || !this.state.clipboard || !this.state.clipboardMode) {
          return { handled: false };
        }
        this.paste();
        return { handled: true };
      case "pasteText":
        if (this.state.editingCell) return { handled: false };
        this.pasteText(command.text);
        return { handled: true };
      case "pasteSpecial":
        if (this.state.editingCell || !this.state.clipboard || !this.state.clipboardMode) {
          return { handled: false };
        }
        this.pasteSpecial(command.mode);
        return { handled: true };
      case "redo":
        this.redo();
        return { handled: true };
      case "undo":
        this.undo();
        return { handled: true };
    }
  }

  dispatchToolbarHistoryClipboardCommand(
    command: unknown,
  ): SpreadsheetToolbarHistoryClipboardCommandResult {
    if (!isSpreadsheetToolbarHistoryClipboardCommand(command)) {
      return { handled: false };
    }

    return this.executeToolbarHistoryClipboardCommand(command);
  }

  getSheetTabsViewModel(): SpreadsheetSheetTabsViewModel {
    const { activeSheetId } = this.state;
    const { sheetOrder, sheets } = this.engine.getState();

    return {
      activeSheetId,
      sheetTabs: sheetOrder.map((id) => ({
        id,
        name: sheets[id]?.name ?? id,
      })),
    };
  }

  /**
   * Creates a new sheet and switches the session to it.
   */
  addSheet(): string {
    const id = this.engine.addSheet();
    this.setSelectionFocus({ row: 0, col: 0 }, id);
    this.set({
      activeSheetId: id,
      selection: this.buildSelectionState({ row: 0, col: 0 }, { row: 0, col: 0 }, id),
      ...this.resetEditingState(id),
    });
    return id;
  }

  /**
   * Removes a sheet and resets selection if it was active or being edited.
   */
  removeSheet(sheetId: string): boolean {
    const document = this.engine.getState();
    const fallbackSheetId =
      document.sheetOrder.find((id) => id !== sheetId) ?? this.state.activeSheetId;

    const removed = this.engine.removeSheet(sheetId);
    if (!removed) return false;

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
    return true;
  }

  /**
   * Renames a sheet and keeps the in-progress formula editor value in sync.
   */
  renameSheet(sheetId: string, name: string): boolean {
    const sheet = this.engine.getSheet(sheetId);
    if (!sheet) return false;

    const previousName = sheet.name;
    const nextName = name.trim();
    const changed = this.engine.renameSheet(sheetId, name);
    if (!changed || !nextName) return false;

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
    return true;
  }

  /**
   * Switches the active sheet, preserving formula reference mode when editing.
   */
  setActiveSheet(sheetId: string): boolean {
    if (!this.engine.getSheet(sheetId)) return false;
    if (this.isFormulaMode()) {
      this.set({ activeSheetId: sheetId });
      return true;
    }

    this.setSelectionFocus({ row: 0, col: 0 }, sheetId);
    this.set({
      activeSheetId: sheetId,
      selection: this.buildSelectionState({ row: 0, col: 0 }, { row: 0, col: 0 }, sheetId),
      ...this.resetEditingState(sheetId),
    });
    return true;
  }

  executeSheetTabCommand(command: SpreadsheetSheetTabCommand): boolean {
    switch (command.kind) {
      case "addSheet":
        this.addSheet();
        return true;
      case "removeSheet":
        return this.removeSheet(command.sheetId);
      case "renameSheet":
        return this.renameSheet(command.sheetId, command.name);
      case "setActiveSheet":
        return this.setActiveSheet(command.sheetId);
    }
  }

  dispatchSheetTabCommand(command: unknown): boolean {
    if (!isSpreadsheetSheetTabCommand(command)) return false;

    const handled = this.executeSheetTabCommand(command);
    if (handled && command.kind !== "setActiveSheet") {
      this.dismissClipboardOverlay();
    }
    return handled;
  }

  setFreezePanes(frozenRows: number, frozenColumns: number): boolean {
    return this.withDocumentHistoryResult(
      () => this.engine.setFreezePanes(this.state.activeSheetId, frozenRows, frozenColumns),
      (changed) => changed,
    );
  }

  freezeTopRow(): boolean {
    return this.setFreezePanes(1, 0);
  }

  freezeFirstColumn(): boolean {
    return this.setFreezePanes(0, 1);
  }

  freezePanesAtActiveCell(): boolean {
    return this.setFreezePanes(
      this.state.selection.activeCell.row,
      this.state.selection.activeCell.col,
    );
  }

  unfreezePanes(): boolean {
    return this.setFreezePanes(0, 0);
  }

  executeToolbarFreezePaneCommand(command: SpreadsheetToolbarFreezePaneCommand): boolean {
    if (this.state.editingCell) return false;

    switch (command.kind) {
      case "freezeFirstColumn":
        return this.freezeFirstColumn();
      case "freezePanesAtActiveCell":
        return this.freezePanesAtActiveCell();
      case "freezeTopRow":
        return this.freezeTopRow();
      case "unfreezePanes":
        return this.unfreezePanes();
    }
  }

  dispatchToolbarFreezePaneCommand(command: unknown): boolean {
    if (!isSpreadsheetToolbarFreezePaneCommand(command)) return false;

    const changed = this.executeToolbarFreezePaneCommand(command);
    if (changed) {
      this.dismissClipboardOverlay();
    }
    return changed;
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
    return structuralActions.hideRows(this.getStructuralActionContext());
  }

  showHiddenRows(): boolean {
    return structuralActions.showHiddenRows(this.getStructuralActionContext());
  }

  getGridContextMenuModel(kind: GridContextMenuKind): GridContextMenuModel {
    const document = this.engine.getState();
    const sheet = document.sheets[this.state.activeSheetId];

    return createGridContextMenuModel({
      canClearFilter: this.canClearRangeFilters(),
      canCreateFilter: this.canCreateRangeFilter(),
      canEditTableColumns: this.canEditActiveTableColumns(),
      canEditTableRows: this.canEditActiveTableRows(),
      canFilterByCellValue: this.canFilterBySelectedCellValue(),
      clipboard: this.state.clipboard,
      clipboardMode: this.state.clipboardMode,
      cols: document.config.cols,
      dispatchCommand: (command) => this.executeGridContextMenuCommand(command),
      hiddenColumns: sheet?.hiddenColumns ?? {},
      hiddenRows: sheet?.hiddenRows ?? {},
      kind,
      rows: document.config.rows,
      selection: this.state.selection,
    });
  }

  executeGridContextMenuCommand(command: GridContextMenuCommand): boolean {
    switch (command.kind) {
      case "clearAll":
        this.clearSelectedAll();
        this.dismissClipboardOverlay();
        return true;
      case "clearContent":
        this.clearSelection();
        this.dismissClipboardOverlay();
        return true;
      case "clearFilter":
        return this.executeClipboardDismissingCommand(() => this.clearRangeFilters());
      case "clearFormatting":
        this.clearSelectedFormatting();
        this.dismissClipboardOverlay();
        return true;
      case "copy":
        this.copy();
        return true;
      case "createFilter":
        return this.executeClipboardDismissingCommand(() => this.createRangeFilterFromSelection());
      case "cut":
        this.cut();
        return true;
      case "deleteColumns":
        return this.executeClipboardDismissingCommand(() => this.deleteColumns());
      case "deleteRows":
        return this.executeClipboardDismissingCommand(() => this.deleteRows());
      case "deleteTableColumns":
        return this.executeClipboardDismissingCommand(() => this.deleteTableColumns());
      case "deleteTableRows":
        return this.executeClipboardDismissingCommand(() => this.deleteTableRows());
      case "filterByCellValue":
        return this.executeClipboardDismissingCommand(() => this.filterBySelectedCellValue());
      case "hideColumns":
        return this.executeClipboardDismissingCommand(() => this.hideColumns());
      case "hideRows":
        return this.executeClipboardDismissingCommand(() => this.hideRows());
      case "insertClipboardCells":
        return this.insertClipboardCells(command.shift);
      case "insertColumnsLeft":
        return this.executeClipboardDismissingCommand(() => this.insertColumnsLeft());
      case "insertColumnsRight":
        return this.executeClipboardDismissingCommand(() => this.insertColumnsRight());
      case "insertRowsAbove":
        return this.executeClipboardDismissingCommand(() => this.insertRowsAbove());
      case "insertRowsBelow":
        return this.executeClipboardDismissingCommand(() => this.insertRowsBelow());
      case "insertTableColumnsLeft":
        return this.executeClipboardDismissingCommand(() => this.insertTableColumnsLeft());
      case "insertTableColumnsRight":
        return this.executeClipboardDismissingCommand(() => this.insertTableColumnsRight());
      case "insertTableRowsAbove":
        return this.executeClipboardDismissingCommand(() => this.insertTableRowsAbove());
      case "insertTableRowsBelow":
        return this.executeClipboardDismissingCommand(() => this.insertTableRowsBelow());
      case "paste":
        if (!this.state.clipboard || !this.state.clipboardMode) return false;
        this.paste();
        return true;
      case "pasteSpecial":
        if (!this.state.clipboard || !this.state.clipboardMode) return false;
        this.pasteSpecial(command.mode);
        return true;
      case "showHiddenColumns":
        return this.executeClipboardDismissingCommand(() => this.showHiddenColumns());
      case "showHiddenRows":
        return this.executeClipboardDismissingCommand(() => this.showHiddenRows());
    }
  }

  private executeClipboardDismissingCommand(action: () => boolean): boolean {
    const handled = action();
    if (handled) {
      this.dismissClipboardOverlay();
    }
    return handled;
  }

  getActiveFilterHeaderMenuSource(): SpreadsheetFilterHeaderMenuSource | null {
    return this.activeFilterHeaderMenuSource
      ? cloneFilterHeaderMenuSource(this.activeFilterHeaderMenuSource)
      : null;
  }

  setActiveFilterHeaderMenuSource(source: SpreadsheetFilterHeaderMenuSource | null): void {
    const next = source ? cloneFilterHeaderMenuSource(source) : null;
    if (areFilterHeaderMenuSourcesEqual(this.activeFilterHeaderMenuSource, next)) return;

    this.activeFilterHeaderMenuSource = next;
    this.notify();
  }

  clearActiveFilterHeaderMenuSource(): void {
    this.setActiveFilterHeaderMenuSource(null);
  }

  getFilterHeaderModel(
    visibleColStart: number,
    visibleColEnd: number,
    resolveDisplayText?: FilterCellDisplayResolver,
  ): FilterHeaderModel | null {
    return buildFilterHeaderModel(
      this.engine.getSheet(this.state.activeSheetId),
      visibleColStart,
      visibleColEnd,
      resolveDisplayText ?? this.createFilterCellDisplayTextResolver(),
      this.engine.getTables(),
    );
  }

  getFilterHeaderModels(
    visibleColStart: number,
    visibleColEnd: number,
    resolveDisplayText?: FilterCellDisplayResolver,
  ): FilterHeaderModel[] {
    return buildFilterHeaderModels(
      this.engine.getSheet(this.state.activeSheetId),
      visibleColStart,
      visibleColEnd,
      resolveDisplayText ?? this.createFilterCellDisplayTextResolver(),
      this.engine.getTables(),
    );
  }

  getFilterHeaderMenuModel(
    col: number,
    resolveDisplayText?: FilterCellDisplayResolver,
    blanksLabel = "Blanks",
  ): FilterHeaderMenuModel | null {
    return this.createFilterHeaderMenuModel(buildFilterHeaderMenuModel(
      this.engine.getSheet(this.state.activeSheetId),
      col,
      resolveDisplayText ?? this.createFilterCellDisplayTextResolver(),
      blanksLabel,
      this.engine.getTables(),
    ));
  }

  getFilterTargetHeaderMenuModel(
    target: WorksheetFilterTarget,
    col: number,
    resolveDisplayText?: FilterCellDisplayResolver,
    blanksLabel = "Blanks",
  ): FilterHeaderMenuModel | null {
    return this.createFilterHeaderMenuModel(buildFilterHeaderMenuModelForRegion(
      this.engine.getSheet(target.sheetId),
      this.engine.getTables(),
      target,
      col,
      resolveDisplayText ?? this.createFilterCellDisplayTextResolver(),
      blanksLabel,
    ));
  }

  private createFilterHeaderMenuModel(
    baseModel: FilterHeaderMenuBaseModel | null,
  ): FilterHeaderMenuModel | null {
    if (!baseModel) return null;

    return {
      ...baseModel,
      commands: this.createFilterHeaderMenuCommandModel(baseModel),
      draft: this.createFilterHeaderMenuDraftModel(baseModel),
    };
  }

  private createFilterHeaderMenuCommandModel(
    model: FilterHeaderMenuBaseModel,
  ): FilterHeaderMenuCommandModel {
    const source = {
      filterTarget: model.target,
      col: model.col,
    };

    return {
      clearFilter: {
        kind: "clearFilterColumn",
        ...source,
      },
      createApplyCriterionCommand: (criterion) => (
        criterion
          ? {
              kind: "setFilterCriterion",
              ...source,
              criterion,
            }
          : {
              kind: "clearFilterColumn",
              ...source,
            }
      ),
      createSortByColorCommand: (colorTarget, color) => ({
        kind: "sortByColor",
        ...source,
        colorTarget,
        ...(color ? { color } : {}),
      }),
      sortAscending: {
        kind: "sortByColumn",
        ...source,
        order: "asc",
      },
      sortDescending: {
        kind: "sortByColumn",
        ...source,
        order: "desc",
      },
    };
  }

  private createFilterHeaderMenuDraftModel(
    model: FilterHeaderMenuBaseModel,
  ): FilterHeaderMenuDraftModel {
    const conditionOperators = this.getFilterConditionOperatorModels(model.columnValueType);

    return {
      areCriteriaEqual: (left, right) => this.areFilterCriteriaEqual(left, right),
      buildCriterion: (draftInput) => this.buildFilterMenuCriterion(
        draftInput,
        model.options,
        model.filterColorOptions,
        model.columnValueType,
      ),
      conditionOperators,
      defaultConditionValueOperator: this.getDefaultFilterConditionValueOperator(
        model.columnValueType,
      ),
      defaultSelectedKeys: this.getDefaultFilterMenuSelectedKeys(model.options),
      initialDraftState: this.getInitialFilterMenuDraftState(
        model.options,
        model.filterColorOptions,
        model.columnValueType,
        model.activeCriterion,
      ),
    };
  }

  private getFilterConditionOperatorModels(
    columnValueType: FilterColumnValueType,
  ): FilterMenuConditionOperatorModel[] {
    return this.getFilterConditionOperators(columnValueType).map((operator) => ({
      operator,
      needsValue: this.filterConditionOperatorNeedsValue(operator),
    }));
  }

  private createFilterCellDisplayTextResolver(): FilterCellDisplayResolver {
    const {
      dateOrderPreference,
      decimalSeparator,
      functionLanguage,
      locale,
      thousandsSeparator,
    } = this.getDisplaySettings();
    const resolveDisplay = createCellDisplayResolverForSettings(
      locale,
      dateOrderPreference,
      decimalSeparator,
      thousandsSeparator,
      functionLanguage,
    );
    return (cell) => resolveDisplay(cell).text;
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
      settings.decimalSeparator,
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
    return filterActions.canCreateRangeFilter(this.getFilterActionContext());
  }

  createRangeFilterFromSelection(): boolean {
    return filterActions.createRangeFilterFromSelection(this.getFilterActionContext());
  }

  canFilterBySelectedCellValue(): boolean {
    return filterActions.canFilterBySelectedCellValue(this.getFilterActionContext());
  }

  filterBySelectedCellValue(): boolean {
    return filterActions.filterBySelectedCellValue(this.getFilterActionContext());
  }

  executeFilterHeaderMenuCommand(command: FilterHeaderMenuCommand): boolean {
    switch (command.kind) {
      case "clearFilterColumn":
        return this.clearFilterTargetColumn(command.filterTarget, command.col);
      case "setFilterCriterion":
        return this.setFilterTargetColumnCriterion(
          command.filterTarget,
          command.col,
          command.criterion,
        );
      case "sortByColumn":
        return this.sortFilterTargetByColumn(
          command.filterTarget,
          command.col,
          command.order,
        );
      case "sortByColor":
        return this.sortFilterTargetByColor(
          command.filterTarget,
          command.col,
          command.colorTarget,
          command.color,
        );
    }
  }

  dispatchFilterHeaderMenuCommand(command: unknown): boolean {
    if (!isFilterHeaderMenuCommand(command)) return false;

    const handled = this.executeFilterHeaderMenuCommand(command);
    if (handled) {
      this.dismissClipboardOverlay();
    }
    return handled;
  }

  applyRangeFilter(
    bounds: RectBounds,
    criteria: Record<number, WorksheetFilterCriterion>,
  ): boolean {
    return filterActions.applyRangeFilter(this.getFilterActionContext(), bounds, criteria);
  }

  applyFilterTarget(
    target: WorksheetFilterTarget,
    bounds: RectBounds,
    criteria: Record<number, WorksheetFilterCriterion>,
  ): boolean {
    return filterActions.applyFilterTarget(
      this.getFilterActionContext(),
      target,
      bounds,
      criteria,
    );
  }

  sortFilterRangeByColumn(
    sortCol: number,
    order: "asc" | "desc" = "asc",
  ): boolean {
    return filterActions.sortFilterRangeByColumn(
      this.getFilterActionContext(),
      sortCol,
      order,
    );
  }

  sortFilterTargetByColumn(
    target: WorksheetFilterTarget,
    sortCol: number,
    order: "asc" | "desc" = "asc",
  ): boolean {
    return filterActions.sortFilterTargetByColumn(
      this.getFilterActionContext(),
      target,
      sortCol,
      order,
    );
  }

  sortRangeByColumn(
    bounds: RectBounds,
    sortCol: number,
    order: "asc" | "desc" = "asc",
  ): boolean {
    return filterActions.sortRangeByColumn(
      this.getFilterActionContext(),
      bounds,
      sortCol,
      order,
    );
  }

  sortFilterRangeByColor(
    sortCol: number,
    target: WorksheetColorTarget,
    color?: string,
  ): boolean {
    return filterActions.sortFilterRangeByColor(
      this.getFilterActionContext(),
      sortCol,
      target,
      color,
    );
  }

  sortFilterTargetByColor(
    filterTarget: WorksheetFilterTarget,
    sortCol: number,
    target: WorksheetColorTarget,
    color?: string,
  ): boolean {
    return filterActions.sortFilterTargetByColor(
      this.getFilterActionContext(),
      filterTarget,
      sortCol,
      target,
      color,
    );
  }

  sortRangeByColor(
    bounds: RectBounds,
    sortCol: number,
    target: WorksheetColorTarget,
    color?: string,
  ): boolean {
    return filterActions.sortRangeByColor(
      this.getFilterActionContext(),
      bounds,
      sortCol,
      target,
      color,
    );
  }

  setFilterColumnCriterion(
    col: number,
    criterion: WorksheetFilterCriterion,
  ): boolean {
    return filterActions.setFilterColumnCriterion(
      this.getFilterActionContext(),
      col,
      criterion,
    );
  }

  setFilterTargetColumnCriterion(
    target: WorksheetFilterTarget,
    col: number,
    criterion: WorksheetFilterCriterion,
  ): boolean {
    return filterActions.setFilterTargetColumnCriterion(
      this.getFilterActionContext(),
      target,
      col,
      criterion,
    );
  }

  clearFilterColumn(col: number): boolean {
    return filterActions.clearFilterColumn(this.getFilterActionContext(), col);
  }

  clearFilterTargetColumn(target: WorksheetFilterTarget, col: number): boolean {
    return filterActions.clearFilterTargetColumn(
      this.getFilterActionContext(),
      target,
      col,
    );
  }

  canClearRangeFilters(): boolean {
    return filterActions.canClearRangeFilters(this.getFilterActionContext());
  }

  clearRangeFilters(): boolean {
    return filterActions.clearRangeFilters(this.getFilterActionContext());
  }

  executeToolbarFilterCommand(command: SpreadsheetToolbarFilterCommand): boolean {
    if (this.state.editingCell) return false;

    switch (command.kind) {
      case "clearRangeFilters":
        return this.clearRangeFilters();
      case "createRangeFilterFromSelection":
        return this.createRangeFilterFromSelection();
    }
  }

  dispatchToolbarFilterCommand(command: unknown): boolean {
    if (!isSpreadsheetToolbarFilterCommand(command)) return false;

    const changed = this.executeToolbarFilterCommand(command);
    if (changed) {
      this.dismissClipboardOverlay();
    }
    return changed;
  }

  clearFilterTarget(target: WorksheetFilterTarget): boolean {
    return filterActions.clearFilterTarget(this.getFilterActionContext(), target);
  }

  reapplyRangeFilters(): boolean {
    return filterActions.reapplyRangeFilters(this.getFilterActionContext());
  }

  reapplyFilterTarget(target: WorksheetFilterTarget): boolean {
    return filterActions.reapplyFilterTarget(this.getFilterActionContext(), target);
  }

  hideColumns(): boolean {
    return structuralActions.hideColumns(this.getStructuralActionContext());
  }

  showHiddenColumns(): boolean {
    return structuralActions.showHiddenColumns(this.getStructuralActionContext());
  }

  insertRowsAbove(): boolean {
    return structuralActions.insertRowsAbove(this.getStructuralActionContext());
  }

  insertRowsBelow(): boolean {
    return structuralActions.insertRowsBelow(this.getStructuralActionContext());
  }

  deleteRows(): boolean {
    return structuralActions.deleteRows(this.getStructuralActionContext());
  }

  insertColumnsLeft(): boolean {
    return structuralActions.insertColumnsLeft(this.getStructuralActionContext());
  }

  insertColumnsRight(): boolean {
    return structuralActions.insertColumnsRight(this.getStructuralActionContext());
  }

  deleteColumns(): boolean {
    return structuralActions.deleteColumns(this.getStructuralActionContext());
  }

  /**
   * Copies the current selection into the internal clipboard.
   */
  copy(): void {
    clipboardActions.copy(this.getClipboardActionContext());
  }

  /**
   * Marks the copied selection as a cut operation.
   */
  cut(): void {
    clipboardActions.cut(this.getClipboardActionContext());
  }

  /**
   * Serializes the current selection's displayed values as TSV text.
   */
  copySelectionAsTSV(): string {
    return clipboardActions.copySelectionAsTSV(this.getClipboardActionContext());
  }

  /**
   * Returns a cloned clipboard payload suitable for external paste targets.
   */
  getClipboardPayload(): SpreadsheetClipboardPayload | null {
    return clipboardActions.getClipboardPayload(this.getClipboardActionContext());
  }

  /**
   * Hides the visual copy/cut source overlay while preserving clipboard data.
   */
  dismissClipboardOverlay(): void {
    this.set({ clipboardOverlayVisible: false });
  }

  /**
   * Pastes raw TSV text into the grid starting at the active cell.
   */
  pasteText(text: string): void {
    clipboardActions.pasteText(this.getClipboardActionContext(), text);
    this.dismissClipboardOverlay();
  }

  /**
   * Pastes an explicit clipboard payload into the current selection anchor.
   */
  pasteClipboardPayload(payload: SpreadsheetClipboardPayload): void {
    clipboardActions.pasteClipboardPayload(this.getClipboardActionContext(), payload);
    this.dismissClipboardOverlay();
  }

  /**
   * Pastes the current internal clipboard contents into the grid.
   */
  paste(): void {
    clipboardActions.paste(this.getClipboardActionContext());
    this.dismissClipboardOverlay();
  }

  /**
   * Inserts the current internal clipboard contents while shifting existing cells.
   */
  insertClipboardCells(shift: SpreadsheetClipboardInsertShift = "down"): boolean {
    const inserted = clipboardActions.insertClipboardCells(this.getClipboardActionContext(), shift);
    this.dismissClipboardOverlay();
    return inserted;
  }

  /**
   * Pastes a specific clipboard facet into the grid.
   */
  pasteSpecial(mode: SpreadsheetPasteSpecialMode): void {
    clipboardActions.pasteSpecial(this.getClipboardActionContext(), mode);
    this.dismissClipboardOverlay();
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
          ...(isFormulaInput(srcCell.input) ? { formulaMode: "canonical" as const } : {}),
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
      ...this.resetFormulaAssistState(),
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
      ...this.resetFormulaAssistState(),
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
      ...this.resetFormulaAssistState(),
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
      ...this.resetFormulaAssistState(),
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

function isFilterHeaderMenuCommand(
  command: unknown,
): command is FilterHeaderMenuCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) {
    return false;
  }

  return command.kind === "clearFilterColumn"
    || command.kind === "setFilterCriterion"
    || command.kind === "sortByColumn"
    || command.kind === "sortByColor";
}

function isSpreadsheetToolbarFreezePaneCommand(
  command: unknown,
): command is SpreadsheetToolbarFreezePaneCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) {
    return false;
  }

  return command.kind === "freezeFirstColumn"
    || command.kind === "freezePanesAtActiveCell"
    || command.kind === "freezeTopRow"
    || command.kind === "unfreezePanes";
}

function isSpreadsheetToolbarClearCommand(
  command: unknown,
): command is SpreadsheetToolbarClearCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) {
    return false;
  }

  return command.kind === "clearAll"
    || command.kind === "clearContent"
    || command.kind === "clearFormatting";
}

function isSpreadsheetToolbarFilterCommand(
  command: unknown,
): command is SpreadsheetToolbarFilterCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) {
    return false;
  }

  return command.kind === "clearRangeFilters"
    || command.kind === "createRangeFilterFromSelection";
}

function isSpreadsheetToolbarSettingsCommand(
  command: unknown,
): command is SpreadsheetToolbarSettingsCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) {
    return false;
  }
  if (command.kind !== "setToolbarSettings" || !("settings" in command)) {
    return false;
  }

  return isPartialSpreadsheetToolbarSettings(command.settings);
}

function isPartialSpreadsheetToolbarSettings(
  settings: unknown,
): settings is Partial<SpreadsheetToolbarSettings> {
  if (!settings || typeof settings !== "object") return false;

  const allowedKeys = new Set([
    "currencySymbol",
    "dateOrderPreference",
    "decimalSeparator",
    "functionLanguage",
    "locale",
    "thousandsSeparator",
  ]);
  const keys = Object.keys(settings);
  if (keys.length === 0) return false;
  if (keys.some((key) => !allowedKeys.has(key))) return false;

  if ("currencySymbol" in settings && typeof settings.currencySymbol !== "string") {
    return false;
  }
  if ("dateOrderPreference" in settings && !isDateOrderPreference(settings.dateOrderPreference)) {
    return false;
  }
  if ("decimalSeparator" in settings && typeof settings.decimalSeparator !== "string") {
    return false;
  }
  if ("functionLanguage" in settings && !isFunctionLanguageSetting(settings.functionLanguage)) {
    return false;
  }
  if ("locale" in settings && typeof settings.locale !== "string") {
    return false;
  }
  if ("thousandsSeparator" in settings && typeof settings.thousandsSeparator !== "string") {
    return false;
  }

  return true;
}

function isDateOrderPreference(value: unknown): value is SpreadsheetToolbarSettings["dateOrderPreference"] {
  return value === "browser"
    || value === "dmy"
    || value === "mdy"
    || value === "ymd";
}

function isFunctionLanguageSetting(value: unknown): value is SpreadsheetToolbarSettings["functionLanguage"] {
  return value === ""
    || value === "en"
    || value === "fr";
}

function isSpreadsheetCustomColorCommand(
  command: unknown,
): command is SpreadsheetCustomColorCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) {
    return false;
  }

  return command.kind === "rememberCustomColor"
    && "color" in command
    && typeof command.color === "string";
}

function isSpreadsheetReferenceHighlightCommand(
  command: unknown,
): command is SpreadsheetReferenceHighlightCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) {
    return false;
  }

  if (command.kind === "setReferenceHighlightSource" && "source" in command) {
    return isSpreadsheetReferenceHighlightSource(command.source);
  }
  if (command.kind === "clearReferenceHighlightSource") {
    return !("sourceKind" in command)
      || command.sourceKind === undefined
      || command.sourceKind === "conditionalFormat";
  }

  return false;
}

function isSpreadsheetReferenceHighlightSource(
  source: unknown,
): source is SpreadsheetReferenceHighlightSource {
  if (!source || typeof source !== "object" || !("kind" in source) || !("target" in source)) {
    return false;
  }
  if (source.kind !== "conditionalFormat") return false;

  if (source.target === "applyRange" && "ranges" in source) {
    return source.ranges === null
      || (
        Array.isArray(source.ranges)
        && source.ranges.every(isSelectionRange)
      );
  }
  if (source.target === "formulaInput" && "input" in source) {
    return typeof source.input === "string";
  }

  return false;
}

function isSpreadsheetToolbarHistoryClipboardCommand(
  command: unknown,
): command is SpreadsheetToolbarHistoryClipboardCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) {
    return false;
  }

  if (
    command.kind === "copy"
    || command.kind === "cut"
    || command.kind === "paste"
    || command.kind === "redo"
    || command.kind === "undo"
  ) {
    return true;
  }
  if (command.kind === "pasteText" && "text" in command) {
    return typeof command.text === "string";
  }
  if (command.kind === "pasteSpecial" && "mode" in command) {
    return isSpreadsheetPasteSpecialMode(command.mode);
  }

  return false;
}

function isSpreadsheetPasteSpecialMode(value: unknown): value is SpreadsheetPasteSpecialMode {
  return value === "values"
    || value === "formats"
    || value === "formula"
    || value === "column-width";
}

function isSpreadsheetEditorCommand(
  command: unknown,
): command is SpreadsheetEditorCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) {
    return false;
  }

  if (command.kind === "applyFormulaAutocomplete") {
    return !("index" in command)
      || command.index === undefined
      || isFiniteNumber(command.index);
  }
  if (command.kind === "applyFormulaSignatureOption" && "value" in command) {
    return typeof command.value === "string";
  }
  if (command.kind === "commitEdit") {
    return true;
  }
  if (command.kind === "doubleClickCell" && "coord" in command) {
    return isCellCoord(command.coord);
  }
  if (command.kind === "handleFormulaAssistKey" && "key" in command) {
    return typeof command.key === "string";
  }
  if (command.kind === "startEditing") {
    return !("initialValue" in command)
      || command.initialValue === undefined
      || typeof command.initialValue === "string";
  }
  if (command.kind === "setFormulaAutocompleteIndex" && "index" in command) {
    return isFiniteNumber(command.index);
  }
  if (command.kind === "setFormulaSignatureOptionIndex" && "index" in command) {
    return isFiniteNumber(command.index);
  }
  if (command.kind === "setEditorSelection" && "start" in command) {
    return isFiniteNumber(command.start)
      && (!("end" in command) || command.end === undefined || isFiniteNumber(command.end))
      && (
        !("preserveFormulaAutocomplete" in command)
        || command.preserveFormulaAutocomplete === undefined
        || typeof command.preserveFormulaAutocomplete === "boolean"
      );
  }
  if (
    command.kind === "updateEditValue"
    && "value" in command
    && "selectionStart" in command
  ) {
    return typeof command.value === "string"
      && isFiniteNumber(command.selectionStart)
      && (
        !("selectionEnd" in command)
        || command.selectionEnd === undefined
        || isFiniteNumber(command.selectionEnd)
      )
      && (
        !("startIfNotEditing" in command)
        || command.startIfNotEditing === undefined
        || typeof command.startIfNotEditing === "boolean"
      );
  }

  return false;
}

function isFiniteNumber(value: unknown): value is number {
  return typeof value === "number" && Number.isFinite(value);
}

function isCellCoord(value: unknown): value is CellCoord {
  return !!value
    && typeof value === "object"
    && "row" in value
    && "col" in value
    && isFiniteNumber(value.row)
    && isFiniteNumber(value.col);
}

function isSelectionRange(value: unknown): value is SelectionRange {
  return !!value
    && typeof value === "object"
    && "start" in value
    && "end" in value
    && isCellCoord(value.start)
    && isCellCoord(value.end);
}

function isSpreadsheetToolbarFormattingCommand(
  command: unknown,
): command is SpreadsheetToolbarFormattingCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) {
    return false;
  }

  if (command.kind === "setDisplayFormat" && "displayFormat" in command) {
    return command.displayFormat === undefined || typeof command.displayFormat === "string";
  }
  if (command.kind === "setBackgroundColor" && "color" in command) {
    return command.color === undefined || typeof command.color === "string";
  }
  if (command.kind === "setFontFamily" && "fontFamily" in command) {
    return command.fontFamily === undefined || typeof command.fontFamily === "string";
  }
  if (command.kind === "setFontSize" && "fontSize" in command) {
    return command.fontSize === undefined || typeof command.fontSize === "number";
  }
  if (command.kind === "setHorizontalAlign" && "align" in command) {
    return command.align === "left"
      || command.align === "center"
      || command.align === "right";
  }
  if (command.kind === "setTextColor" && "color" in command) {
    return command.color === undefined || typeof command.color === "string";
  }
  if (command.kind === "stepDisplayFormatDecimalPlaces" && "delta" in command) {
    return command.delta === -1 || command.delta === 1;
  }
  if (command.kind === "setVerticalAlign" && "verticalAlign" in command) {
    return command.verticalAlign === "top"
      || command.verticalAlign === "middle"
      || command.verticalAlign === "bottom";
  }
  if (command.kind === "setWrapStyle" && "wrapStyle" in command) {
    return command.wrapStyle === "overflow"
      || command.wrapStyle === "wrap"
      || command.wrapStyle === "clip";
  }
  if (command.kind === "toggleTextStyle" && "style" in command) {
    return command.style === "bold"
      || command.style === "italic"
      || command.style === "strikethrough"
      || command.style === "underline";
  }

  return false;
}

function isSpreadsheetToolbarBorderCommand(
  command: unknown,
): command is SpreadsheetToolbarBorderCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) {
    return false;
  }

  if (command.kind === "applyBorderPreset" && "preset" in command) {
    return isBorderPreset(command.preset);
  }
  if (command.kind === "setNextBorderColor" && "color" in command) {
    return typeof command.color === "string";
  }
  if (command.kind === "setNextBorderLineStyle" && "lineStyle" in command) {
    return isBorderLineStyle(command.lineStyle);
  }
  if (command.kind === "setNextBorderWidth" && "width" in command) {
    return typeof command.width === "number" && Number.isFinite(command.width);
  }

  return false;
}

function isBorderLineStyle(value: unknown): value is BorderLineStyle {
  return value === "solid"
    || value === "dotted"
    || value === "dashed"
    || value === "double";
}

function isBorderPreset(value: unknown): value is BorderPreset {
  return value === "all"
    || value === "bottom"
    || value === "horizontal"
    || value === "inner"
    || value === "left"
    || value === "none"
    || value === "outer"
    || value === "right"
    || value === "top"
    || value === "vertical";
}

function isSpreadsheetToolbarTableCommand(
  command: unknown,
): command is SpreadsheetToolbarTableCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) {
    return false;
  }

  if (command.kind === "removeTable") {
    return "tableId" in command && typeof command.tableId === "string";
  }
  if (command.kind === "removeTableDuplicates") {
    return "tableId" in command
      && typeof command.tableId === "string"
      && "columnIndexes" in command
      && isSpreadsheetTableColumnIndexList(command.columnIndexes);
  }
  if (command.kind === "renameTable") {
    return "tableId" in command
      && typeof command.tableId === "string"
      && "name" in command
      && typeof command.name === "string";
  }
  if (command.kind === "setTableTotalRow") {
    return "tableId" in command
      && typeof command.tableId === "string"
      && "value" in command
      && typeof command.value === "boolean";
  }
  if (command.kind === "sortTableByColumns") {
    return "tableId" in command
      && typeof command.tableId === "string"
      && "sortKeys" in command
      && isSpreadsheetTableSortKeyList(command.sortKeys);
  }
  if (command.kind !== "setTableStyleOption") return false;
  if (!("tableId" in command) || typeof command.tableId !== "string") return false;
  if (!("value" in command) || typeof command.value !== "boolean") return false;
  if (!("option" in command)) return false;

  return command.option === "showHeaderRow"
    || command.option === "showFilterButtons"
    || command.option === "bandedRows"
    || command.option === "bandedColumns"
    || command.option === "firstColumn"
    || command.option === "lastColumn";
}

function isSpreadsheetTableColumnIndexList(value: unknown): value is readonly number[] {
  return Array.isArray(value) && value.every((index) =>
    Number.isInteger(index) && index >= 0
  );
}

function isSpreadsheetTableSortKeyList(
  value: unknown,
): value is readonly SpreadsheetTableSortKey[] {
  return Array.isArray(value) && value.every((sortKey) => (
    !!sortKey
    && typeof sortKey === "object"
    && "columnIndex" in sortKey
    && Number.isInteger(sortKey.columnIndex)
    && sortKey.columnIndex >= 0
    && "order" in sortKey
    && (sortKey.order === "asc" || sortKey.order === "desc")
  ));
}

function isSpreadsheetSheetTabCommand(
  command: unknown,
): command is SpreadsheetSheetTabCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) {
    return false;
  }

  if (command.kind === "addSheet") return true;
  if (command.kind === "removeSheet" || command.kind === "setActiveSheet") {
    return "sheetId" in command && typeof command.sheetId === "string";
  }
  if (command.kind === "renameSheet") {
    return "sheetId" in command
      && typeof command.sheetId === "string"
      && "name" in command
      && typeof command.name === "string";
  }
  return false;
}

function isSpreadsheetCreateTableCommand(
  command: unknown,
): command is SpreadsheetCreateTableCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) {
    return false;
  }

  return command.kind === "createTableFromReference"
    && "reference" in command
    && typeof command.reference === "string"
    && "hasHeaders" in command
    && typeof command.hasHeaders === "boolean";
}

function isSpreadsheetGoToCommand(command: unknown): command is SpreadsheetGoToCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) {
    return false;
  }

  if (command.kind === "goTo") {
    return "target" in command && typeof command.target === "string";
  }
  if (command.kind === "goToSpecial") {
    return "specialKind" in command
      && isSpreadsheetGoToSpecialKind(command.specialKind)
      && (!("options" in command) || isSpreadsheetGoToSpecialOptions(command.options));
  }
  return false;
}

function isSpreadsheetNameBoxCommand(command: unknown): command is SpreadsheetNameBoxCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) {
    return false;
  }

  return command.kind === "commitNameBoxValue"
    && "value" in command
    && typeof command.value === "string";
}

function isSpreadsheetGoToSpecialKind(value: unknown): value is SpreadsheetGoToSpecialKind {
  return value === "blanks"
    || value === "constants"
    || value === "currentRegion"
    || value === "errors"
    || value === "formulas"
    || value === "lastCell"
    || value === "visibleCellsOnly";
}

function isSpreadsheetGoToSpecialOptions(
  value: unknown,
): value is SpreadsheetGoToSpecialOptions | undefined {
  if (value === undefined) return true;
  if (!value || typeof value !== "object") return false;
  if (!("valueTypes" in value) || value.valueTypes === undefined) return true;
  return Array.isArray(value.valueTypes)
    && value.valueTypes.every(isSpreadsheetSpecialCellValueType);
}

function isSpreadsheetSpecialCellValueType(
  value: unknown,
): value is SpreadsheetSpecialCellValueType {
  return value === "errors"
    || value === "logicals"
    || value === "numbers"
    || value === "text";
}

function isSpreadsheetToolbarMergeCommand(
  command: unknown,
): command is SpreadsheetToolbarMergeCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) {
    return false;
  }

  if (command.kind === "splitSelection") return true;
  if (command.kind !== "mergeSelection" || !("mode" in command)) return false;

  return command.mode === "all"
    || command.mode === "horizontal"
    || command.mode === "vertical";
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
    a.clipboardOverlayVisible === b.clipboardOverlayVisible &&
    a.nextBorderColor === b.nextBorderColor &&
    a.nextBorderWidth === b.nextBorderWidth &&
    a.nextBorderLineStyle === b.nextBorderLineStyle &&
    a.editorSelectionStart === b.editorSelectionStart &&
    a.editorSelectionEnd === b.editorSelectionEnd &&
    a.formulaAutocompleteIndex === b.formulaAutocompleteIndex &&
    a.formulaSignatureOptionIndex === b.formulaSignatureOptionIndex &&
    a.recentGoToTargets === b.recentGoToTargets
  );
}

function cloneReferenceHighlightSource(
  source: SpreadsheetReferenceHighlightSource,
): SpreadsheetReferenceHighlightSource {
  if (source.target === "formulaInput") {
    return {
      kind: source.kind,
      target: source.target,
      input: source.input,
    };
  }

  return {
    kind: source.kind,
    target: source.target,
    ranges: source.ranges?.map((range) => ({
      start: { ...range.start },
      end: { ...range.end },
    })) ?? null,
  };
}

import { normalizeBounds, type RectBounds } from "@msheet/core/bounds";
import {
  createBorderEdgeKey,
  getOwnerCellForBorderEdge,
  isBorderEdgeKeyInBounds,
  normalizeBorderEdge,
  parseBorderEdgeKey,
  translateBorderEdgeKey,
  withBorderEdgeContribution,
  type BorderEdgeOwner,
} from "@msheet/core/borders";
import { cellKey } from "@msheet/core/cell-address";
import { cloneCellFormat } from "@msheet/core/cell-format";
import {
  isNumericValue,
  parseNumericInputDetailsWithSeparators,
} from "@msheet/core/numeric";
import { getSelectionBounds, iterateSelection } from "@msheet/core/selection";
import type {
  BorderStyle,
  CellCoord,
  CellData,
  CellSource,
  ConditionalFormatRule,
  DataValidationRule,
  SelectionRange,
  SelectionState,
  Worksheet,
} from "@msheet/core/types";
import { formatCellDisplayValue } from "@msheet/formula/display-format";
import { resolveBooleanLiteral } from "@msheet/formula/localization";
import {
  isFormulaInput,
  type MoveFormulaReferenceOptions,
  translateFormulaReferences,
} from "@msheet/formula-language";
import {
  applyWorkbookCellArithmeticOperation,
  buildWorkbookRangeTransferPayload,
  captureWorkbookCellTransferPayload,
  cloneDataValidationRule,
  createWorkbookCellTransferWrite,
  isWorkbookRangeMoveDestinationWrite,
  type CellWrite,
  type CellWriteResult,
  type PreparedCellInputBatchTask,
  type SpreadsheetEngine,
  type WorkbookRangeFillMetadataPlan,
  type WorkbookRangeBundleDestinationWrite,
  type WorkbookRangeMoveDestinationWrite,
  type WorkbookRangeMoveBundleResult,
  type WorkbookReferenceMoveError,
  type WorkbookReadView,
} from "@msheet/workbook";
import {
  cellValueToClipboardText,
  cloneClipboard,
  cloneClipboardPayload,
  isSpreadsheetClipboardPayload,
  isSpreadsheetClipboardCellBlank,
  normalizeSpreadsheetPasteSpecialOptions,
  stringifyTSV,
  type SpreadsheetClipboard,
  type SpreadsheetClipboardCell,
  type SpreadsheetClipboardInsertShift,
  type SpreadsheetClipboardPayload,
  type SpreadsheetPasteSpecialMode,
  type SpreadsheetPasteSpecialOptions,
} from "./clipboard";
import {
  buildConditionalFormatPastePlan,
  getClipboardConditionalFormatRules,
  getRelativeClipboardRanges,
  transformClipboardRelativeRanges,
} from "./conditional-format-clipboard";
import {
  buildDataValidationPastePlan,
  getClipboardDataValidationRules,
  pasteDataValidationRules,
} from "./data-validation-clipboard";
import { coalesceDataValidationRules } from "./data-validation-copy";
import {
  PREPARED_TEXT_PASTE_CELL_KIND,
  prepareTextPaste,
  type PreparedTextPaste,
  type TextPasteCommitScheduler,
} from "./text-paste";

export type SpreadsheetTextPasteResult =
  | Extract<CellWriteResult, { ok: false }>
  | (Extract<CellWriteResult, { ok: true }> & { cancelled?: true });

export type SpreadsheetClipboardPasteResult = WorkbookRangeMoveBundleResult;

export interface SpreadsheetClipboardInsertCellsActionResult {
  inserted: boolean;
  writeResult: SpreadsheetClipboardPasteResult | null;
}

type FormulaValuePasteFallback = NonNullable<Extract<CellWrite, { kind: "value-input" }>["fallback"]>;
type MaterializedCellSource = Exclude<CellSource, { kind: "formula" }>;

function getMaterializedCellSource(
  cell: WorkbookReadView<CellData>,
): MaterializedCellSource | undefined {
  if (cell.source && cell.source.kind !== "formula") {
    return { ...cell.source };
  }
  if (typeof cell.value === "string") return { kind: "text" };
  if (typeof cell.value === "boolean") return { kind: "boolean" };
  if (!isNumericValue(cell.value)) return undefined;

  const details = parseNumericInputDetailsWithSeparators(
    cellValueToClipboardText(cell.value),
    {
      decimalSeparator: ".",
      thousandsSeparator: "",
    },
  );
  return {
    kind: "number",
    fractionDigits: details?.fractionDigits ?? 0,
    isPercent: false,
  };
}

function createMaterializedClipboardCell(
  cell: WorkbookReadView<CellData>,
): SpreadsheetClipboardCell {
  const valueText = cellValueToClipboardText(cell.value);
  const source = getMaterializedCellSource(cell);
  return {
    ...captureWorkbookCellTransferPayload(cell),
    calculatedValue: cell.value,
    input: valueText,
    materializedValue: {
      value: cell.value,
      ...(source ? { source } : {}),
    },
    valueText,
  };
}

function createMaterializedValueWrite(
  srcCell: SpreadsheetClipboardCell,
  sheetId: string,
  row: number,
  col: number,
  format = srcCell.format,
  includeMetadata = false,
): CellWrite {
  const materialized = srcCell.materializedValue;
  if (!materialized) {
    throw new Error("Expected a materialized clipboard value.");
  }
  if (includeMetadata) {
    return createWorkbookCellTransferWrite(
      { sheetId, row, col },
      srcCell,
      { input: srcCell.input, materialization: materialized },
    );
  }
  return {
    kind: "literal-value",
    sheetId,
    row,
    col,
    input: srcCell.input,
    value: materialized.value,
    ...(materialized.source ? { source: materialized.source } : {}),
    format,
  };
}

function hasStoredCellContent(cell: WorkbookReadView<CellData> | undefined): boolean {
  return Boolean(
    cell
    && (
      cell.input.trim() !== ""
      || cell.value !== null
      || cell.spill !== undefined
    ),
  );
}

export interface ClipboardActionStatePatch {
  selection?: SelectionState;
  clipboard?: SpreadsheetClipboard | null;
  clipboardMode?: "copy" | "cut" | null;
  clipboardOverlayVisible?: boolean;
}

export interface ClipboardActionContext {
  engine: SpreadsheetEngine;
  activeSheetId: string;
  selection: SelectionState;
  clipboard: SpreadsheetClipboard | null;
  clipboardMode: "copy" | "cut" | null;
  clipboardOverlayVisible: boolean;
  withDocumentHistory: (action: () => void) => void;
  withDocumentHistoryResult: <T>(
    action: () => T,
    shouldRecord?: (result: T) => boolean,
  ) => T;
  withCellRangeHistoryResult: <T>(
    sheetId: string,
    range: SelectionRange,
    action: () => T,
    shouldRecord?: (result: T) => boolean,
  ) => T;
  setSelectionFocus: (coord: CellCoord) => CellCoord;
  setState: (partial: ClipboardActionStatePatch) => void;
  buildSelectionState: (anchor: CellCoord, extent: CellCoord) => SelectionState;
}

function isCoordWithinBounds(coord: CellCoord, bounds: RectBounds): boolean {
  return (
    coord.row >= bounds.topLeft.row
    && coord.row <= bounds.bottomRight.row
    && coord.col >= bounds.topLeft.col
    && coord.col <= bounds.bottomRight.col
  );
}

function buildFormulaClipboardValueDisplay(
  srcCell: SpreadsheetClipboard["cells"][string],
  locale: string | undefined,
  dateOrderPreference: "browser" | "mdy" | "dmy" | "ymd",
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

function getBorderClearPatchesForBounds(
  sheet: WorkbookReadView<Worksheet> | undefined,
  bounds: RectBounds,
  includedCells?: ReadonlySet<string>,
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
      if (!ownerCell || !isCoordWithinBounds(ownerCell, bounds)) continue;
      if (includedCells && !includedCells.has(cellKey(ownerCell.row, ownerCell.col))) continue;
      patches.push({ key, owner, style: null });
    }
  }

  return patches;
}

function getClipboardBorderPatches(
  clipboard: SpreadsheetClipboard,
  rowOffset: number,
  colOffset: number,
  options: Pick<SpreadsheetPasteSpecialOptions, "skipBlanks" | "transpose"> = {
    skipBlanks: false,
    transpose: false,
  },
): Array<{ key: string; owner: BorderEdgeOwner; style: BorderStyle }> {
  const borderEdges = clipboard.borderEdges;
  if (!borderEdges) return [];

  const patches: Array<{ key: string; owner: BorderEdgeOwner; style: BorderStyle }> = [];
  for (const [key, edgeState] of Object.entries(borderEdges)) {
    const edge = parseBorderEdgeKey(key);
    if (!edge) continue;
    const translated = options.transpose
      ? createBorderEdgeKey(
          edge.axis === "horizontal" ? "vertical" : "horizontal",
          edge.line + (edge.axis === "horizontal" ? colOffset : rowOffset),
          edge.offset + (edge.axis === "horizontal" ? rowOffset : colOffset),
        )
      : translateBorderEdgeKey(key, rowOffset, colOffset);
    if (!translated) continue;
    const normalized = normalizeBorderEdge(edgeState);

    if (normalized.start) {
      const ownerCell = getOwnerCellForBorderEdge(edge, "start");
      if (
        options.skipBlanks
        && (!ownerCell || isSpreadsheetClipboardCellBlank(
          clipboard.cells[cellKey(ownerCell.row, ownerCell.col)],
        ))
      ) continue;
      patches.push({
        key: translated,
        owner: "start",
        style: { ...normalized.start.style },
      });
    }

    if (normalized.end) {
      const ownerCell = getOwnerCellForBorderEdge(edge, "end");
      if (
        options.skipBlanks
        && (!ownerCell || isSpreadsheetClipboardCellBlank(
          clipboard.cells[cellKey(ownerCell.row, ownerCell.col)],
        ))
      ) continue;
      patches.push({
        key: translated,
        owner: "end",
        style: { ...normalized.end.style },
      });
    }
  }

  return patches;
}

function pasteConditionalFormatRules(
  context: ClipboardActionContext,
  clipboard: SpreadsheetClipboard,
  clipboardMode: "copy" | "cut",
  targetAnchors: CellCoord[],
  options: Pick<SpreadsheetPasteSpecialOptions, "skipBlanks" | "transpose"> = {
    skipBlanks: false,
    transpose: false,
  },
  precedingFormulaReferenceMoves: readonly MoveFormulaReferenceOptions[] = [],
): SelectionRange[] {
  const sourceSheetName = context.engine.getSheet(clipboard.sourceSheetId)?.name;
  const targetSheetName = context.engine.getSheet(context.activeSheetId)?.name;
  const plans = targetAnchors.map((targetAnchor) => (
    buildConditionalFormatPastePlan(
      clipboard,
      clipboardMode,
      targetAnchor,
      options,
      clipboardMode === "cut" && sourceSheetName && targetSheetName
        ? { source: sourceSheetName, target: targetSheetName }
        : undefined,
      precedingFormulaReferenceMoves,
    )
  ));
  const sourceRanges = clipboardMode === "cut"
    ? plans[0]?.sourceRanges ?? []
    : [];
  const targetRanges = plans.flatMap((plan) => plan.targetRanges);
  const rules = plans.flatMap((plan) => plan.rules);

  if (sourceRanges.length > 0) {
    context.engine.clearConditionalFormatRulesInRanges(clipboard.sourceSheetId, sourceRanges);
  }
  if (targetRanges.length > 0) {
    context.engine.clearConditionalFormatRulesInRanges(context.activeSheetId, targetRanges);
  }

  for (const rule of rules) {
    context.engine.addConditionalFormatRule(context.activeSheetId, {
      ranges: rule.ranges,
      ...(rule.stopIfTrue ? { stopIfTrue: true } : {}),
      condition: rule.condition,
      format: rule.format,
    });
  }
  return targetRanges;
}

interface RichPasteMetadataPlan {
  metadataPlan: WorkbookRangeFillMetadataPlan;
}

function buildRichPasteMetadataPlan(
  clipboard: SpreadsheetClipboard,
  clipboardMode: "copy" | "cut",
  targetAnchors: readonly CellCoord[],
  targetBorderClearPatches: ReturnType<typeof getBorderClearPatchesForBounds>,
  pastedBorderPatches: ReturnType<typeof getClipboardBorderPatches>,
): RichPasteMetadataPlan {
  const conditionalFormatPlans = targetAnchors.map((targetAnchor) => (
    buildConditionalFormatPastePlan(
      clipboard,
      clipboardMode,
      targetAnchor,
      {},
    )
  ));
  const dataValidationPlans = targetAnchors.map((targetAnchor) => (
    buildDataValidationPastePlan(
      clipboard,
      clipboardMode,
      targetAnchor,
    )
  ));
  const targetConditionalFormatRanges = conditionalFormatPlans.flatMap(
    (plan) => plan.targetRanges,
  );
  const targetDataValidationRanges = dataValidationPlans.flatMap(
    (plan) => plan.targetRanges,
  );
  return {
    metadataPlan: {
      borderPatches: [
        ...targetBorderClearPatches,
        ...pastedBorderPatches,
      ],
      conditionalFormats: conditionalFormatPlans
        .flatMap((plan) => plan.rules)
        .map((rule, priority): ConditionalFormatRule => ({
          ...rule,
          id: "",
          priority,
        })),
      dataValidationRules: coalesceDataValidationRules(
        dataValidationPlans.flatMap((plan) => plan.rules),
      ),
      targetCoords: [],
      targetRanges: [
        ...targetConditionalFormatRanges,
        ...targetDataValidationRanges,
      ],
    },
  };
}

function getBoundsRowCount(bounds: RectBounds): number {
  return bounds.bottomRight.row - bounds.topLeft.row + 1;
}

function getBoundsColCount(bounds: RectBounds): number {
  return bounds.bottomRight.col - bounds.topLeft.col + 1;
}

function getSelectedPasteTargetBounds(
  selection: SelectionState,
  clipboardMode: "copy" | "cut" | null,
  mode: "all" | SpreadsheetPasteSpecialMode,
  sourceRows: number,
  sourceCols: number,
  worksheetRows: number,
  worksheetCols: number,
): RectBounds | null {
  if (mode === "column-width" || clipboardMode !== "copy" || selection.ranges.length !== 1) {
    return null;
  }

  const bounds = normalizeBounds(selection.ranges[0]);
  const isWholeRowSelection = bounds.topLeft.col === 0
    && bounds.bottomRight.col === worksheetCols - 1;
  const isWholeColumnSelection = bounds.topLeft.row === 0
    && bounds.bottomRight.row === worksheetRows - 1;
  if (isWholeRowSelection || isWholeColumnSelection) return null;

  const targetRows = getBoundsRowCount(bounds);
  const targetCols = getBoundsColCount(bounds);
  if (targetRows < sourceRows || targetCols < sourceCols) return null;
  if (targetRows % sourceRows !== 0 || targetCols % sourceCols !== 0) return null;

  return bounds;
}

export interface ClipboardPasteTargetBoundsInput {
  activeCell: CellCoord;
  selection: SelectionState;
  clipboardMode: "copy" | "cut" | null;
  mode: "all" | SpreadsheetPasteSpecialMode;
  pastedRows: number;
  pastedCols: number;
  worksheetRows: number;
  worksheetCols: number;
}

export function resolveClipboardPasteTargetBounds({
  activeCell,
  selection,
  clipboardMode,
  mode,
  pastedRows,
  pastedCols,
  worksheetRows,
  worksheetCols,
}: ClipboardPasteTargetBoundsInput): RectBounds {
  return getSelectedPasteTargetBounds(
    selection,
    clipboardMode,
    mode,
    pastedRows,
    pastedCols,
    worksheetRows,
    worksheetCols,
  ) ?? normalizeBounds({
    start: activeCell,
    end: {
      row: activeCell.row + pastedRows - 1,
      col: activeCell.col + pastedCols - 1,
    },
  });
}

function getPasteTileAnchors(
  targetBounds: RectBounds,
  sourceRows: number,
  sourceCols: number,
): CellCoord[] {
  const anchors: CellCoord[] = [];
  for (let row = targetBounds.topLeft.row; row <= targetBounds.bottomRight.row; row += sourceRows) {
    for (let col = targetBounds.topLeft.col; col <= targetBounds.bottomRight.col; col += sourceCols) {
      anchors.push({ row, col });
    }
  }
  return anchors;
}

function getClipboardSourceBounds(clipboard: SpreadsheetClipboard): RectBounds {
  return normalizeBounds({
    start: clipboard.bounds.topLeft,
    end: clipboard.bounds.bottomRight,
  });
}

function doesSelectionIntersectMerge(
  context: ClipboardActionContext,
  sheetId: string,
  selection: SelectionState,
): boolean {
  return selection.ranges.some((range) => (
    context.engine.hasMergeInRange(sheetId, normalizeBounds(range))
  ));
}

function doesClipboardSourceIntersectMerge(
  context: ClipboardActionContext,
  clipboard: SpreadsheetClipboard,
): boolean {
  if (!context.engine.getSheet(clipboard.sourceSheetId)) return false;

  const sourceRanges = clipboard.ranges?.length
    ? clipboard.ranges
    : [{
        start: { row: 0, col: 0 },
        end: {
          row: clipboard.bounds.bottomRight.row - clipboard.bounds.topLeft.row,
          col: clipboard.bounds.bottomRight.col - clipboard.bounds.topLeft.col,
        },
      }];
  return sourceRanges.some((range) => {
    const bounds = normalizeBounds(range);
    return context.engine.hasMergeInRange(clipboard.sourceSheetId, {
      topLeft: {
        row: clipboard.bounds.topLeft.row + bounds.topLeft.row,
        col: clipboard.bounds.topLeft.col + bounds.topLeft.col,
      },
      bottomRight: {
        row: clipboard.bounds.topLeft.row + bounds.bottomRight.row,
        col: clipboard.bounds.topLeft.col + bounds.bottomRight.col,
      },
    });
  });
}

function isDisjointCutClipboard(clipboard: SpreadsheetClipboard): boolean {
  return (clipboard.ranges?.length ?? 0) > 1;
}

interface ClipboardInsertShiftPlan {
  affectedBounds: RectBounds;
  shiftedSourceBounds: RectBounds | null;
  shiftedTargetStart: CellCoord | null;
  targetBounds: RectBounds;
}

function getClipboardInsertShiftPlan(
  context: ClipboardActionContext,
  sourceRows: number,
  sourceCols: number,
  shift: SpreadsheetClipboardInsertShift,
): ClipboardInsertShiftPlan | null {
  const { rows, cols } = context.engine.getState().config;
  const targetAnchor = context.selection.activeCell;

  if (sourceRows <= 0 || sourceCols <= 0) return null;
  if (targetAnchor.row < 0 || targetAnchor.col < 0) return null;
  if (targetAnchor.row + sourceRows > rows) return null;
  if (targetAnchor.col + sourceCols > cols) return null;

  const targetBounds = normalizeBounds({
    start: targetAnchor,
    end: {
      row: targetAnchor.row + sourceRows - 1,
      col: targetAnchor.col + sourceCols - 1,
    },
  });

  if (shift === "down") {
    const affectedBounds = normalizeBounds({
      start: targetAnchor,
      end: {
        row: rows - 1,
        col: targetAnchor.col + sourceCols - 1,
      },
    });
    const lastSourceRow = rows - sourceRows - 1;
    const shiftedSourceBounds = lastSourceRow >= targetAnchor.row
      ? normalizeBounds({
          start: targetAnchor,
          end: {
            row: lastSourceRow,
            col: targetAnchor.col + sourceCols - 1,
          },
        })
      : null;
    return {
      affectedBounds,
      shiftedSourceBounds,
      shiftedTargetStart: shiftedSourceBounds
        ? { row: targetAnchor.row + sourceRows, col: targetAnchor.col }
        : null,
      targetBounds,
    };
  }

  const affectedBounds = normalizeBounds({
    start: targetAnchor,
    end: {
      row: targetAnchor.row + sourceRows - 1,
      col: cols - 1,
    },
  });
  const lastSourceCol = cols - sourceCols - 1;
  const shiftedSourceBounds = lastSourceCol >= targetAnchor.col
    ? normalizeBounds({
        start: targetAnchor,
        end: {
          row: targetAnchor.row + sourceRows - 1,
          col: lastSourceCol,
        },
      })
    : null;
  return {
    affectedBounds,
    shiftedSourceBounds,
    shiftedTargetStart: shiftedSourceBounds
      ? { row: targetAnchor.row, col: targetAnchor.col + sourceCols }
      : null,
    targetBounds,
  };
}

function getPasteSourceCoord(
  targetRelativeRow: number,
  targetRelativeCol: number,
  sourceRows: number,
  sourceCols: number,
  transpose: boolean,
): CellCoord {
  return transpose
    ? {
        row: targetRelativeCol % sourceRows,
        col: targetRelativeRow % sourceCols,
      }
    : {
        row: targetRelativeRow % sourceRows,
        col: targetRelativeCol % sourceCols,
      };
}

function getPasteAffectedTargetCells(
  clipboard: SpreadsheetClipboard,
  targetBounds: RectBounds,
  sourceRows: number,
  sourceCols: number,
  options: Pick<SpreadsheetPasteSpecialOptions, "skipBlanks" | "transpose">,
): Set<string> {
  const cells = new Set<string>();
  for (let row = 0; row < getBoundsRowCount(targetBounds); row += 1) {
    for (let col = 0; col < getBoundsColCount(targetBounds); col += 1) {
      const source = getPasteSourceCoord(
        row,
        col,
        sourceRows,
        sourceCols,
        options.transpose,
      );
      const sourceKey = cellKey(source.row, source.col);
      if (!(sourceKey in clipboard.cells)) continue;
      if (
        options.skipBlanks
        && isSpreadsheetClipboardCellBlank(clipboard.cells[sourceKey])
      ) continue;
      cells.add(cellKey(targetBounds.topLeft.row + row, targetBounds.topLeft.col + col));
    }
  }
  return cells;
}

function applyClipboardPaste(
  context: ClipboardActionContext,
  payload: SpreadsheetClipboardPayload,
  replaceClipboardState: boolean,
): SpreadsheetClipboardPasteResult;
function applyClipboardPaste(
  context: ClipboardActionContext,
  payload: SpreadsheetClipboardPayload,
  replaceClipboardState: boolean,
  pasteSpecialInput: "all",
  updateClipboardState?: boolean,
): SpreadsheetClipboardPasteResult;
function applyClipboardPaste(
  context: ClipboardActionContext,
  payload: SpreadsheetClipboardPayload,
  replaceClipboardState: boolean,
  pasteSpecialInput: SpreadsheetPasteSpecialOptions,
  updateClipboardState?: boolean,
): CellWriteResult;
function applyClipboardPaste(
  context: ClipboardActionContext,
  payload: SpreadsheetClipboardPayload,
  replaceClipboardState: boolean,
  pasteSpecialInput: "all" | SpreadsheetPasteSpecialOptions = "all",
  updateClipboardState: boolean = true,
): SpreadsheetClipboardPasteResult {
  const { clipboard } = payload;
  const pasteOptions = pasteSpecialInput === "all"
    ? null
    : normalizeSpreadsheetPasteSpecialOptions(pasteSpecialInput);
  const mode: "all" | SpreadsheetPasteSpecialMode = pasteOptions?.mode ?? "all";
  const clipboardMode = mode === "all" ? payload.clipboardMode : "copy";
  const { activeCell } = context.selection;
  const { topLeft, bottomRight } = clipboard.bounds;
  const sourceRows = bottomRight.row - topLeft.row + 1;
  const sourceCols = bottomRight.col - topLeft.col + 1;
  if (clipboardMode === "cut" && isDisjointCutClipboard(clipboard)) return { ok: true };
  if (clipboardMode === "cut" && !clipboard.cutSource) {
    const error: WorkbookReferenceMoveError = {
      code: "foreignSource",
      message: "The cut source does not belong to this workbook runtime.",
    };
    return { ok: false, error };
  }
  if (doesClipboardSourceIntersectMerge(context, clipboard)) return { ok: true };
  const pastedRows = pasteOptions?.transpose ? sourceCols : sourceRows;
  const pastedCols = pasteOptions?.transpose ? sourceRows : sourceCols;
  const { rows: worksheetRows, cols: worksheetCols } = context.engine.getState().config;
  const targetBounds = resolveClipboardPasteTargetBounds({
    activeCell,
    selection: context.selection,
    clipboardMode,
    mode,
    pastedRows,
    pastedCols,
    worksheetRows,
    worksheetCols,
  });
  const targetAnchor = targetBounds.topLeft;
  const targetRows = getBoundsRowCount(targetBounds);
  const targetCols = getBoundsColCount(targetBounds);
  const targetAnchors = getPasteTileAnchors(targetBounds, pastedRows, pastedCols);
  const sourceBounds = normalizeBounds({
    start: topLeft,
    end: bottomRight,
  });
  const targetBorderClearPatches =
    mode === "all" || mode === "formats"
      ? getBorderClearPatchesForBounds(
          context.engine.getSheet(context.activeSheetId),
          targetBounds,
          getPasteAffectedTargetCells(
            clipboard,
            targetBounds,
            sourceRows,
            sourceCols,
            pasteOptions ?? { skipBlanks: false, transpose: false },
          ),
        )
      : [];
  const pastedBorderPatches =
    mode === "all" || mode === "formats"
      ? targetAnchors.flatMap((anchor) => (
          getClipboardBorderPatches(
            clipboard,
            anchor.row,
            anchor.col,
            pasteOptions ?? undefined,
          )
        ))
      : [];

  if (
    mode !== "column-width"
    && mode !== "validation"
    && mode !== "formats"
    && context.engine.hasMergeInRange(context.activeSheetId, targetBounds)
  ) {
    return { ok: true };
  }

  const cellWrites: CellWrite[] = [];
  const targetSheet = context.engine.getSheet(context.activeSheetId);
  if (mode !== "column-width" && mode !== "validation") {
    if (!targetSheet) return { ok: true };

    const locale = context.engine.getLocale();
    const {
      dateOrderPreference,
      decimalSeparator,
      thousandsSeparator,
    } = context.engine.getSettings();
    const functionLanguage = context.engine.getFunctionLanguage();

    const pushInputWithExistingFormat = (
      row: number,
      col: number,
      input: string,
      formulaMode?: "user" | "canonical",
    ) => {
      if (input === "") {
        cellWrites.push({
          kind: "clear-input",
          sheetId: context.activeSheetId,
          row,
          col,
        });
        return;
      }

      cellWrites.push({
        kind: "input",
        sheetId: context.activeSheetId,
        row,
        col,
        input,
        format: targetSheet.cells[cellKey(row, col)]?.format,
        ...(formulaMode ? { formulaMode } : {}),
      });
    };

    for (let r = 0; r < targetRows; r++) {
      for (let c = 0; c < targetCols; c++) {
        const source = getPasteSourceCoord(
          r,
          c,
          sourceRows,
          sourceCols,
          pasteOptions?.transpose ?? false,
        );
        const sourceRow = source.row;
        const sourceCol = source.col;
        const srcKey = cellKey(sourceRow, sourceCol);
        if (!(srcKey in clipboard.cells)) continue;

        const row = targetAnchor.row + r;
        const col = targetAnchor.col + c;
        const rowOffset = row - (topLeft.row + sourceRow);
        const colOffset = col - (topLeft.col + sourceCol);
        const srcCell = clipboard.cells[srcKey];

        if (pasteOptions?.skipBlanks && isSpreadsheetClipboardCellBlank(srcCell)) {
          continue;
        }

        if (mode === "formats") {
          cellWrites.push({
            kind: "format",
            sheetId: context.activeSheetId,
            row,
            col,
            format: srcCell?.format,
          });
          continue;
        }

        if (
          (mode === "values" || mode === "formula")
          && pasteOptions
          && pasteOptions.operation !== "none"
        ) {
          const destinationCell = context.engine.getCellData(
            context.activeSheetId,
            row,
            col,
          );
          const value = applyWorkbookCellArithmeticOperation(
            destinationCell?.value,
            srcCell?.materializedValue?.value ?? srcCell?.calculatedValue,
            pasteOptions.operation,
            context.engine.getNumericBackend(),
          );
          const input = cellValueToClipboardText(value);
          const source = getMaterializedCellSource({
            input,
            value,
            format: destinationCell?.format,
          });
          cellWrites.push({
            kind: "literal-value",
            sheetId: context.activeSheetId,
            row,
            col,
            input,
            value,
            ...(source ? { source } : {}),
            format: destinationCell?.format,
          });
          continue;
        }

        if (mode === "values") {
          if (srcCell === null) {
            cellWrites.push({
              kind: "clear-input",
              sheetId: context.activeSheetId,
              row,
              col,
            });
            continue;
          }

          if (srcCell.materializedValue) {
            cellWrites.push(createMaterializedValueWrite(
              srcCell,
              context.activeSheetId,
              row,
              col,
              targetSheet.cells[cellKey(row, col)]?.format,
            ));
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
                sheetId: context.activeSheetId,
                row,
                col,
              });
            } else {
              cellWrites.push({
                kind: "value-input",
                sheetId: context.activeSheetId,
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
          if (srcCell?.materializedValue) {
            cellWrites.push(createMaterializedValueWrite(
              srcCell,
              context.activeSheetId,
              row,
              col,
              targetSheet.cells[cellKey(row, col)]?.format,
            ));
            continue;
          }
          const input =
            srcCell === null
              ? ""
              : translateFormulaReferences(srcCell.input, rowOffset, colOffset);
          pushInputWithExistingFormat(
            row,
            col,
            input,
            srcCell !== null && isFormulaInput(srcCell.input) ? "canonical" : undefined,
          );
          continue;
        }

        if (srcCell === null) {
          cellWrites.push({
            kind: "delete",
            sheetId: context.activeSheetId,
            row,
            col,
          });
          continue;
        }

        if (srcCell.materializedValue) {
          cellWrites.push(createMaterializedValueWrite(
            srcCell,
            context.activeSheetId,
            row,
            col,
            srcCell.format,
            true,
          ));
          continue;
        }

        const input = clipboardMode === "copy"
          ? translateFormulaReferences(srcCell.input, rowOffset, colOffset)
          : srcCell.input;
        cellWrites.push(createWorkbookCellTransferWrite(
          { sheetId: context.activeSheetId, row, col },
          srcCell,
          {
            input,
            ...(isFormulaInput(srcCell.input) ? { formulaMode: "canonical" as const } : {}),
          },
        ));
      }
    }
  }

  const richPasteMetadata = mode === "all"
    ? buildRichPasteMetadataPlan(
        clipboard,
        clipboardMode,
        targetAnchors,
        targetBorderClearPatches,
        pastedBorderPatches,
      )
    : null;

  const writeResult = context.withDocumentHistoryResult<SpreadsheetClipboardPasteResult>(() => {
    if (mode === "column-width") {
      const columnWidths = clipboard.columnWidths ?? {};
      context.engine.setColumnWidths(
        context.activeSheetId,
        Array.from({ length: sourceCols }, (_, c) => c)
          .filter((c) => c in columnWidths)
          .map((c) => ({
            col: targetAnchor.col + c,
            width: columnWidths[c] ?? null,
          })),
      );
      const { rows } = context.engine.getSheetGridSize(context.activeSheetId);
      context.engine.ensureSheetGridSize(
        context.activeSheetId,
        rows,
        targetBounds.bottomRight.col + 1,
      );
      return { ok: true };
    }

    if (richPasteMetadata) {
      if (clipboardMode === "cut") {
        if (!cellWrites.every(isWorkbookRangeMoveDestinationWrite)) {
          const error: WorkbookReferenceMoveError = {
            code: "invalidTargetWrite",
            message: "A cut destination must contain only full transfers or deletes.",
          };
          return { ok: false, error };
        }
        return context.engine.moveRangeBundle({
          sourceRuntimeIdentity: clipboard.cutSource!.runtimeIdentity,
          sourceRuntimeRevision: clipboard.cutSource!.runtimeRevision,
          sourceSheetId: clipboard.sourceSheetId,
          sourceRange: {
            start: { ...sourceBounds.topLeft },
            end: { ...sourceBounds.bottomRight },
          },
          targetSheetId: context.activeSheetId,
          targetStart: { ...targetBounds.topLeft },
          targetWrites: cellWrites,
          targetMetadataPlan: richPasteMetadata.metadataPlan,
        });
      }
      const result = context.engine.writeRangeFill(
        context.activeSheetId,
        cellWrites,
        richPasteMetadata.metadataPlan,
        { formulaPlan: "rebuild" },
      );
      if (!result.ok) return result;
      context.engine.ensureSheetGridSize(
        context.activeSheetId,
        targetBounds.bottomRight.row + 1,
        targetBounds.bottomRight.col + 1,
      );
      const {
        changed: _changed,
        changedCount: _changedCount,
        ...cellWriteResult
      } = result;
      return cellWriteResult;
    }

    const shouldPasteDataValidation = mode === "validation";
    const rollbackSnapshot = shouldPasteDataValidation
      ? context.engine.createDocumentSnapshot()
      : null;
    if (shouldPasteDataValidation) {
      pasteDataValidationRules(
        context.engine,
        clipboard,
        clipboardMode,
        context.activeSheetId,
        targetAnchors,
        pasteOptions ?? undefined,
      );
    }
    const result = context.engine.writeCells(cellWrites, {
      formulaPlan: mode === "formats" ? "preserve" : "rebuild",
    });
    if (!result.ok) {
      if (rollbackSnapshot) context.engine.replaceDocument(rollbackSnapshot);
      return result;
    }

    context.engine.ensureSheetGridSize(
      context.activeSheetId,
      targetBounds.bottomRight.row + 1,
      targetBounds.bottomRight.col + 1,
    );

    if (targetBorderClearPatches.length > 0 || pastedBorderPatches.length > 0) {
      context.engine.patchBorderEdges(
        context.activeSheetId,
        [
          ...targetBorderClearPatches,
          ...pastedBorderPatches,
        ],
      );
    }

    if (mode === "formats") {
      pasteConditionalFormatRules(
        context,
        clipboard,
        clipboardMode,
        targetAnchors,
        pasteOptions ?? undefined,
      );
    }
    return result;
  }, (result) => result.ok && !("changed" in result && result.changed === false));

  if (!writeResult.ok) return writeResult;

  context.setSelectionFocus(targetBounds.topLeft);
  const shouldClearClipboard = mode === "all" && clipboardMode === "cut";
  const shouldKeepClipboard = replaceClipboardState || mode !== "all" || clipboardMode === "cut";
  context.setState({
    selection: context.buildSelectionState(targetBounds.topLeft, targetBounds.bottomRight),
    clipboardOverlayVisible: false,
    ...(updateClipboardState && shouldKeepClipboard
      ? {
          clipboard: shouldClearClipboard ? null : cloneClipboard(clipboard),
          clipboardMode: shouldClearClipboard ? null : "copy" as const,
        }
    : {}),
  });
  return writeResult;
}

export function insertClipboardCells(
  context: ClipboardActionContext,
  shift: SpreadsheetClipboardInsertShift = "down",
): SpreadsheetClipboardInsertCellsActionResult {
  const payload = getClipboardPayload(context);
  if (payload?.clipboardMode === "cut") {
    return {
      inserted: insertCutClipboardCells(context, payload.clipboard, shift),
      writeResult: null,
    };
  }
  if (payload?.clipboardMode === "copy") {
    return insertCopyClipboardCells(context, payload.clipboard, shift);
  }
  return { inserted: false, writeResult: null };
}

function insertCopyClipboardCells(
  context: ClipboardActionContext,
  clipboard: SpreadsheetClipboard,
  shift: SpreadsheetClipboardInsertShift,
): SpreadsheetClipboardInsertCellsActionResult {
  const targetSheet = context.engine.getSheet(context.activeSheetId);
  if (!targetSheet) return { inserted: false, writeResult: null };

  const { topLeft, bottomRight } = clipboard.bounds;
  const sourceRows = bottomRight.row - topLeft.row + 1;
  const sourceCols = bottomRight.col - topLeft.col + 1;
  const plan = getClipboardInsertShiftPlan(context, sourceRows, sourceCols, shift);
  if (!plan) return { inserted: false, writeResult: null };

  const targetWrites = getRawClipboardCopyTargetWrites(
    context,
    clipboard,
    plan.targetBounds,
  );
  if (!targetWrites) return { inserted: false, writeResult: null };
  const targetBorderClearPatches = getBorderClearPatchesForBounds(
    targetSheet,
    plan.targetBounds,
  );
  const pastedBorderPatches = getClipboardBorderPatches(
    clipboard,
    plan.targetBounds.topLeft.row,
    plan.targetBounds.topLeft.col,
  );
  const targetMetadataPlan = buildRawCopyPlacementMetadataPlan(
    clipboard,
    plan.targetBounds.topLeft,
    targetBorderClearPatches,
    pastedBorderPatches,
  );
  const sourceBounds = getClipboardSourceBounds(clipboard);
  const referenceHostSheetName = resolveCopyPlacementReferenceHostSheetName(
    context,
    clipboard,
  );
  const result = context.withDocumentHistoryResult(() => (
    context.engine.placeRangeBundle({
      referenceOrigin: {
        sheetName: referenceHostSheetName,
        authoredSheetName: clipboard.sourceSheetName,
        range: {
          start: { ...sourceBounds.topLeft },
          end: { ...sourceBounds.bottomRight },
        },
      },
      targetSheetId: context.activeSheetId,
      targetStart: { ...plan.targetBounds.topLeft },
      targetWrites,
      targetMetadataPlan,
      targetPlacement: { kind: "insertCells", shift },
    })
  ), (placementResult) => placementResult.ok && placementResult.changed !== false);
  if (!result.ok || result.changed === false) {
    return { inserted: false, writeResult: result };
  }

  context.setSelectionFocus(plan.targetBounds.topLeft);
  context.setState({
    selection: context.buildSelectionState(
      plan.targetBounds.topLeft,
      plan.targetBounds.bottomRight,
    ),
    clipboardOverlayVisible: false,
  });
  return { inserted: true, writeResult: result };
}

function resolveCopyPlacementReferenceHostSheetName(
  context: Pick<ClipboardActionContext, "engine">,
  clipboard: SpreadsheetClipboard,
): string {
  if (
    clipboard.copySource?.runtimeIdentity === context.engine.getRuntimeIdentity()
  ) {
    return context.engine.getSheet(clipboard.sourceSheetId)?.name
      ?? clipboard.sourceSheetName;
  }
  return clipboard.sourceSheetName;
}

function getRawClipboardCopyTargetWrites(
  context: ClipboardActionContext,
  clipboard: SpreadsheetClipboard,
  targetBounds: RectBounds,
): WorkbookRangeBundleDestinationWrite[] | null {
  const { topLeft, bottomRight } = clipboard.bounds;
  const sourceRows = bottomRight.row - topLeft.row + 1;
  const sourceCols = bottomRight.col - topLeft.col + 1;
  const writes: WorkbookRangeBundleDestinationWrite[] = [];

  for (let rowOffset = 0; rowOffset < sourceRows; rowOffset += 1) {
    for (let colOffset = 0; colOffset < sourceCols; colOffset += 1) {
      const sourceKey = cellKey(rowOffset, colOffset);
      if (!(sourceKey in clipboard.cells)) return null;
      const target = {
        sheetId: context.activeSheetId,
        row: targetBounds.topLeft.row + rowOffset,
        col: targetBounds.topLeft.col + colOffset,
      };
      const sourceCell = clipboard.cells[sourceKey];
      if (sourceCell === null) {
        writes.push({ kind: "delete", ...target });
        continue;
      }
      const write = sourceCell.materializedValue
        ? createMaterializedValueWrite(
            sourceCell,
            target.sheetId,
            target.row,
            target.col,
            sourceCell.format,
            true,
          )
        : createWorkbookCellTransferWrite(
            target,
            sourceCell,
            isFormulaInput(sourceCell.input)
              ? { formulaMode: "canonical" }
              : {},
          );
      if (!isWorkbookRangeMoveDestinationWrite(write)) return null;
      writes.push(write);
    }
  }
  return writes;
}

function buildRawCopyPlacementMetadataPlan(
  clipboard: SpreadsheetClipboard,
  targetAnchor: CellCoord,
  targetBorderClearPatches: ReturnType<typeof getBorderClearPatchesForBounds>,
  pastedBorderPatches: ReturnType<typeof getClipboardBorderPatches>,
): WorkbookRangeFillMetadataPlan {
  const sourceCoverageRanges = clipboard.ranges?.length
    ? clipboard.ranges
    : [{
        start: { row: 0, col: 0 },
        end: {
          row: clipboard.bounds.bottomRight.row - clipboard.bounds.topLeft.row,
          col: clipboard.bounds.bottomRight.col - clipboard.bounds.topLeft.col,
        },
      }];
  const targetCoverageRanges = transformClipboardRelativeRanges(
    clipboard,
    sourceCoverageRanges,
    targetAnchor,
  );
  const conditionalFormats = (clipboard.conditionalFormats ?? [])
    .flatMap((rule): ConditionalFormatRule[] => {
      const ranges = transformClipboardRelativeRanges(
        clipboard,
        rule.ranges,
        targetAnchor,
      );
      if (ranges.length === 0) return [];
      return [{
        ...rule,
        id: "",
        ranges,
        format: cloneCellFormat(rule.format) ?? {},
      }];
    });
  const dataValidationRules = (clipboard.dataValidationRules ?? []).flatMap(
    (sourceRule): DataValidationRule[] => {
      const rule = cloneDataValidationRule(sourceRule);
      const ranges = transformClipboardRelativeRanges(
        clipboard,
        rule.ranges,
        targetAnchor,
      );
      if (ranges.length === 0) return [];
      const condition = (
        rule.condition.kind === "number"
        || rule.condition.kind === "customFormula"
      ) && rule.condition.formulaAnchor
        ? {
            ...rule.condition,
            formulaAnchor: {
              row: targetAnchor.row + rule.condition.formulaAnchor.row,
              col: targetAnchor.col + rule.condition.formulaAnchor.col,
            },
          }
        : rule.condition;
      return [{ ...rule, id: "", ranges, condition }];
    },
  );
  return {
    borderPatches: [
      ...targetBorderClearPatches,
      ...pastedBorderPatches,
    ],
    conditionalFormats,
    dataValidationRules: coalesceDataValidationRules(dataValidationRules),
    targetCoords: [],
    targetRanges: targetCoverageRanges,
  };
}

function insertCutClipboardCells(
  context: ClipboardActionContext,
  clipboard: SpreadsheetClipboard,
  shift: SpreadsheetClipboardInsertShift,
): boolean {
  const cutSource = clipboard.cutSource;
  if (isDisjointCutClipboard(clipboard) || !cutSource) return false;
  const targetSheet = context.engine.getSheet(context.activeSheetId);
  if (!targetSheet) return false;

  const { topLeft, bottomRight } = clipboard.bounds;
  const sourceRows = bottomRight.row - topLeft.row + 1;
  const sourceCols = bottomRight.col - topLeft.col + 1;
  const plan = getClipboardInsertShiftPlan(context, sourceRows, sourceCols, shift);
  if (!plan) return false;

  const targetWrites = getRawClipboardCutTargetWrites(
    context,
    clipboard,
    plan.targetBounds,
  );
  if (!targetWrites) return false;
  const targetBorderClearPatches = getBorderClearPatchesForBounds(
    targetSheet,
    plan.targetBounds,
  );
  const pastedBorderPatches = getClipboardBorderPatches(
    clipboard,
    plan.targetBounds.topLeft.row,
    plan.targetBounds.topLeft.col,
  );
  const targetMetadataPlan = buildRichPasteMetadataPlan(
    clipboard,
    "cut",
    [plan.targetBounds.topLeft],
    targetBorderClearPatches,
    pastedBorderPatches,
  ).metadataPlan;
  const sourceBounds = getClipboardSourceBounds(clipboard);
  const result = context.withDocumentHistoryResult(() => (
    context.engine.moveRangeBundle({
      sourceRuntimeIdentity: cutSource.runtimeIdentity,
      sourceRuntimeRevision: cutSource.runtimeRevision,
      sourceSheetId: clipboard.sourceSheetId,
      sourceRange: {
        start: { ...sourceBounds.topLeft },
        end: { ...sourceBounds.bottomRight },
      },
      targetSheetId: context.activeSheetId,
      targetStart: { ...plan.targetBounds.topLeft },
      targetWrites,
      targetMetadataPlan,
      targetPlacement: { kind: "insertCells", shift },
    })
  ), (moveResult) => moveResult.ok && moveResult.changed !== false);
  if (!result.ok || result.changed === false) return false;

  context.setSelectionFocus(plan.targetBounds.topLeft);
  context.setState({
    selection: context.buildSelectionState(
      plan.targetBounds.topLeft,
      plan.targetBounds.bottomRight,
    ),
    clipboard: null,
    clipboardMode: null,
    clipboardOverlayVisible: false,
  });
  return true;
}

function getRawClipboardCutTargetWrites(
  context: ClipboardActionContext,
  clipboard: SpreadsheetClipboard,
  targetBounds: RectBounds,
): WorkbookRangeMoveDestinationWrite[] | null {
  const { topLeft, bottomRight } = clipboard.bounds;
  const sourceRows = bottomRight.row - topLeft.row + 1;
  const sourceCols = bottomRight.col - topLeft.col + 1;
  const writes: WorkbookRangeMoveDestinationWrite[] = [];

  for (let rowOffset = 0; rowOffset < sourceRows; rowOffset += 1) {
    for (let colOffset = 0; colOffset < sourceCols; colOffset += 1) {
      const sourceKey = cellKey(rowOffset, colOffset);
      if (!(sourceKey in clipboard.cells)) return null;
      const target = {
        sheetId: context.activeSheetId,
        row: targetBounds.topLeft.row + rowOffset,
        col: targetBounds.topLeft.col + colOffset,
      };
      const sourceCell = clipboard.cells[sourceKey];
      if (sourceCell === null) {
        writes.push({ kind: "delete", ...target });
        continue;
      }
      const write = sourceCell.materializedValue
        ? createMaterializedValueWrite(
            sourceCell,
            target.sheetId,
            target.row,
            target.col,
            sourceCell.format,
            true,
          )
        : createWorkbookCellTransferWrite(
            target,
            sourceCell,
            isFormulaInput(sourceCell.input)
              ? { formulaMode: "canonical" }
              : {},
          );
      if (!isWorkbookRangeMoveDestinationWrite(write)) return null;
      writes.push(write);
    }
  }
  return writes;
}

function captureSelectionClipboard(
  context: ClipboardActionContext,
): SpreadsheetClipboard | null {
  const { selection, activeSheetId } = context;
  const sheet = context.engine.getSheet(activeSheetId);
  if (!sheet) return null;
  if (doesSelectionIntersectMerge(context, activeSheetId, selection)) return null;

  const bounds = getSelectionBounds(selection);
  const cells: SpreadsheetClipboard["cells"] = {};
  const borderEdges: SpreadsheetClipboard["borderEdges"] = {};
  const columnWidths: SpreadsheetClipboard["columnWidths"] = {};
  const conditionalFormats = getClipboardConditionalFormatRules(
    sheet,
    selection,
    context.engine.getFormulaFunctionRegistry(),
  );
  const dataValidationRules = getClipboardDataValidationRules(sheet, selection);
  const ranges = getRelativeClipboardRanges(selection);
  const selectedCellKeys = new Set<string>();
  for (const coord of iterateSelection(selection)) {
    const key = cellKey(coord.row, coord.col);
    selectedCellKeys.add(key);
    const storedCell = sheet.cells[key];
    const generated = context.engine.getPivotGeneratedCell(
      activeSheetId,
      coord.row,
      coord.col,
    );
    const materializedCell = generated && !hasStoredCellContent(storedCell)
      ? context.engine.getCellData(activeSheetId, coord.row, coord.col)
      : undefined;
    const relKey = cellKey(
      coord.row - bounds.topLeft.row,
      coord.col - bounds.topLeft.col,
    );
    cells[relKey] = materializedCell && materializedCell.value !== null
      ? createMaterializedClipboardCell(materializedCell)
      : storedCell
        ? {
          ...captureWorkbookCellTransferPayload(storedCell),
          calculatedValue: storedCell.value,
          valueText: cellValueToClipboardText(storedCell.value),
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
      if (!ownerCell || !isCoordWithinBounds(ownerCell, bounds)) continue;
      if (!selectedCellKeys.has(cellKey(ownerCell.row, ownerCell.col))) continue;

      relativeEdge = withBorderEdgeContribution(
        relativeEdge,
        owner,
        contribution.style,
        contribution.order,
      ) ?? {};
    }

    if (relativeEdge?.start || relativeEdge?.end) {
      borderEdges[relativeKey] = relativeEdge;
    }
  }

  return {
    ...buildWorkbookRangeTransferPayload<SpreadsheetClipboardCell>({
      cells,
      borderEdges,
      conditionalFormats,
      dataValidationRules,
      columnWidths,
    }),
    ranges,
    bounds,
    sourceSheetId: activeSheetId,
    sourceSheetName: sheet.name,
    copySource: {
      runtimeIdentity: context.engine.getRuntimeIdentity(),
    },
  };
}

export function captureSelectionFormatting(
  context: ClipboardActionContext,
): SpreadsheetClipboard | null {
  const clipboard = captureSelectionClipboard(context);
  if (!clipboard) return null;

  const cells: SpreadsheetClipboard["cells"] = {};
  for (const [key, cell] of Object.entries(clipboard.cells)) {
    cells[key] = cell
      ? {
          input: "",
          format: cloneCellFormat(cell.format),
        }
      : null;
  }

  return {
    cells,
    borderEdges: clipboard.borderEdges,
    conditionalFormats: clipboard.conditionalFormats,
    ranges: clipboard.ranges,
    bounds: clipboard.bounds,
    sourceSheetId: clipboard.sourceSheetId,
    sourceSheetName: clipboard.sourceSheetName,
    ...(clipboard.copySource
      ? {
          copySource: {
            runtimeIdentity: clipboard.copySource.runtimeIdentity,
          },
        }
      : {}),
  };
}

export function copy(context: ClipboardActionContext): void {
  const clipboard = captureSelectionClipboard(context);
  if (!clipboard) return;

  context.setState({
    clipboard,
    clipboardMode: "copy",
    clipboardOverlayVisible: true,
  });
}

export function cut(context: ClipboardActionContext): void {
  if (context.selection.ranges.length !== 1) return;
  const containsGeneratedPivotCell = Array.from(
    iterateSelection(context.selection),
  ).some((coord) => (
    context.engine.getPivotGeneratedCell(
      context.activeSheetId,
      coord.row,
      coord.col,
    ) !== null
  ));
  const clipboard = captureSelectionClipboard(context);
  if (!clipboard) return;
  context.setState({
    clipboard: containsGeneratedPivotCell
      ? clipboard
      : {
          ...clipboard,
          cutSource: {
            runtimeIdentity: context.engine.getRuntimeIdentity(),
            runtimeRevision: context.engine.getRuntimeRevision(),
          },
        },
    // Generated PivotTable results cannot be moved independently from their
    // report. Treat Cut as a frozen-value copy instead of scheduling deletion.
    clipboardMode: containsGeneratedPivotCell ? "copy" : "cut",
    clipboardOverlayVisible: true,
  });
}

export function copySelectionAsTSV(context: ClipboardActionContext): string {
  const { selection, activeSheetId } = context;
  const sheet = context.engine.getSheet(activeSheetId);
  if (!sheet) return "";
  if (doesSelectionIntersectMerge(context, activeSheetId, selection)) return "";

  const bounds = getSelectionBounds(selection);
  const rows: string[][] = [];
  const locale = context.engine.getLocale();
  const {
    dateOrderPreference,
    decimalSeparator,
    thousandsSeparator,
  } = context.engine.getSettings();
  const functionLanguage = context.engine.getFunctionLanguage();

  for (let r = bounds.topLeft.row; r <= bounds.bottomRight.row; r++) {
    const row: string[] = [];
    for (let c = bounds.topLeft.col; c <= bounds.bottomRight.col; c++) {
      const cell = context.engine.getCellData(activeSheetId, r, c);
      row.push(formatCellDisplayValue(
        cell,
        locale,
        dateOrderPreference,
        decimalSeparator,
        thousandsSeparator,
        functionLanguage,
      ));
    }
    rows.push(row);
  }

  return stringifyTSV(rows);
}

export function getClipboardPayload(
  context: ClipboardActionContext,
): SpreadsheetClipboardPayload | null {
  const { clipboard, clipboardMode } = context;
  if (!clipboard || !clipboardMode) return null;
  return cloneClipboardPayload({ clipboard, clipboardMode });
}

interface PreparedTextPastePlan {
  activeCell: CellCoord;
  targetBounds: RectBounds;
}

function getPreparedTextPastePlan(
  context: ClipboardActionContext,
  prepared: PreparedTextPaste,
): PreparedTextPastePlan | null {
  const rowCount = prepared.rowLengths.length;
  if (rowCount === 0) return null;
  if (
    rowCount === 1
    && prepared.rowLengths[0] === 1
    && prepared.kinds[0] === PREPARED_TEXT_PASTE_CELL_KIND.blank
  ) {
    return null;
  }

  const { activeCell } = context.selection;
  const targetBounds = normalizeBounds({
    start: activeCell,
    end: {
      row: activeCell.row + rowCount - 1,
      col: activeCell.col + Math.max(prepared.columnCount, 1) - 1,
    },
  });
  if (context.engine.hasMergeInRange(context.activeSheetId, targetBounds)) return null;
  return { activeCell, targetBounds };
}

function commitPreparedTextPaste(
  context: ClipboardActionContext,
  prepared: PreparedTextPaste,
  plan: PreparedTextPastePlan,
  task?: PreparedCellInputBatchTask,
): CellWriteResult {
  const { activeCell, targetBounds } = plan;
  const writeResult = context.withCellRangeHistoryResult(
    context.activeSheetId,
    { start: targetBounds.topLeft, end: targetBounds.bottomRight },
    () => {
      const result = task?.commit() ?? context.engine.writePreparedCellInputBatch(
          context.activeSheetId,
          activeCell,
          prepared,
        );
      if (result.ok) {
        context.engine.ensureSheetGridSize(
          context.activeSheetId,
          targetBounds.bottomRight.row + 1,
          targetBounds.bottomRight.col + 1,
        );
      }
      return result;
    },
    (result) => result.ok,
  );
  if (!writeResult.ok) return writeResult;

  context.setSelectionFocus(targetBounds.topLeft);
  context.setState({
    selection: context.buildSelectionState(targetBounds.topLeft, targetBounds.bottomRight),
    clipboardOverlayVisible: false,
  });
  return writeResult;
}

export function pastePreparedText(
  context: ClipboardActionContext,
  prepared: PreparedTextPaste,
): CellWriteResult {
  const plan = getPreparedTextPastePlan(context, prepared);
  return plan ? commitPreparedTextPaste(context, prepared, plan) : { ok: true };
}

export async function pastePreparedTextAsync(
  context: ClipboardActionContext,
  prepared: PreparedTextPaste,
  scheduler: TextPasteCommitScheduler,
  shouldCommit: () => boolean,
): Promise<SpreadsheetTextPasteResult> {
  if (!shouldCommit()) return { cancelled: true, ok: true };
  const plan = getPreparedTextPastePlan(context, prepared);
  if (!plan) return { ok: true };
  const task = context.engine.createPreparedCellInputBatchTask(
    context.activeSheetId,
    plan.activeCell,
    prepared,
  );
  while (!task.prepareNext(scheduler.chunkSize)) {
    await scheduler.yieldToHost();
    if (!shouldCommit()) return { cancelled: true, ok: true };
  }
  if (!shouldCommit()) return { cancelled: true, ok: true };
  return commitPreparedTextPaste(context, prepared, plan, task);
}

export function pasteText(context: ClipboardActionContext, text: string): CellWriteResult {
  return pastePreparedText(context, prepareTextPaste({
    settings: context.engine.getSettings(),
    text,
  }));
}

export function pasteClipboardPayload(
  context: ClipboardActionContext,
  payload: SpreadsheetClipboardPayload,
): SpreadsheetClipboardPasteResult {
  if (!isSpreadsheetClipboardPayload(payload)) {
    return {
      ok: false,
      error: {
        code: "invalidMoveInput",
        message: "The clipboard payload is malformed.",
      },
    };
  }
  let clonedPayload: SpreadsheetClipboardPayload;
  try {
    clonedPayload = cloneClipboardPayload(payload);
  } catch {
    return {
      ok: false,
      error: {
        code: "invalidMoveInput",
        message: "The clipboard payload is malformed.",
      },
    };
  }
  return applyClipboardPaste(context, clonedPayload, true);
}

export function paste(context: ClipboardActionContext): SpreadsheetClipboardPasteResult {
  const payload = getClipboardPayload(context);
  if (!payload) return { ok: true };
  return applyClipboardPaste(context, payload, false);
}

export function pasteSpecial(
  context: ClipboardActionContext,
  input: SpreadsheetPasteSpecialMode | SpreadsheetPasteSpecialOptions,
): CellWriteResult {
  const payload = getClipboardPayload(context);
  if (!payload) return { ok: true };
  return applyClipboardPaste(
    context,
    payload,
    false,
    normalizeSpreadsheetPasteSpecialOptions(input),
  );
}

export function paintClipboardFormats(
  context: ClipboardActionContext,
  formatting: SpreadsheetClipboard,
): CellWriteResult {
  return applyClipboardPaste(
    context,
    {
      clipboard: cloneClipboard(formatting),
      clipboardMode: "copy",
    },
    false,
    {
      mode: "formats",
      operation: "none",
      skipBlanks: false,
      transpose: false,
    },
    false,
  );
}

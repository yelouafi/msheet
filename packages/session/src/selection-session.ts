import {
  normalizeBounds,
  type RectBounds,
} from "@msheet/core/bounds";
import { cellKey, coordToLabel } from "@msheet/core/cell-address";
import { getMergeBounds } from "@msheet/core/merges";
import { findNamedRangeForBounds } from "@msheet/core/named-ranges";
import { getSelectionBounds } from "@msheet/core/selection";
import {
  formatNumericForDisplay,
  numericToApproxNumber,
  parseNumericInputWithSeparators,
  type NumericBackend,
  type NumericValue,
} from "@msheet/core/numeric";
import {
  formatTemporalInput,
  parseTemporalInput,
  type DateOrderPreference,
  type TemporalInputKind,
} from "@msheet/core/temporal";
import type {
  CellCoord,
  CellData,
  SelectionRange,
  SelectionState,
  Worksheet,
} from "@msheet/core/types";
import {
  getAutofillPlan as resolveAutofillPlan,
  isAutofillVertical,
  type AutofillPlan,
} from "./autofill";
import {
  isFormulaInput,
  translateFormulaReferences,
} from "@msheet/formula-language";
import {
  captureWorkbookCellTransferPayload,
  cloneWorkbookCell,
  createWorkbookRangeFillMetadataPlan,
  createWorkbookCellTransferWrite,
  type CellWrite,
  type WorkbookRangeFillCellMapping,
  type WorkbookReadView,
} from "@msheet/workbook";
import type { SessionKernel } from "./session-kernel";

export type Direction = "up" | "down" | "left" | "right";

export interface SpreadsheetSelectionReadModel {
  activeCell: CellCoord;
  activeCellData: WorkbookReadView<CellData> | undefined;
  activeCellLabel: string;
  bounds: RectBounds;
  focusCell: CellCoord;
  hasSingleRange: boolean;
  label: string;
  nameBoxLabel: string;
}

export interface SelectionSessionState {
  activeSheetId: string;
  editingCell: CellCoord | null;
  selection: SelectionState;
}

export interface SelectionSessionStatePatch {
  editingCell?: CellCoord | null;
  editorSelectionEnd?: number;
  editorSelectionStart?: number;
  formulaAutocompleteIndex?: number;
  formulaSignatureOptionIndex?: number;
  selectedSheetObjectId?: string | null;
  selection?: SelectionState;
}

export interface SelectionSessionContext
  extends SessionKernel<SelectionSessionState, SelectionSessionStatePatch> {
  commitEdit(): boolean;
  isAtRefInsertPoint(): boolean;
  isFormulaMode(): boolean;
  moveFormulaRef(dRow: number, dCol: number, extend: boolean): void;
  startEditing(): void;
  tabWithinActiveTable(shift?: boolean): boolean;
  withCellRangeHistoryResult<T>(
    sheetId: string,
    range: SelectionRange,
    action: () => T,
    shouldRecord?: (result: T) => boolean,
  ): T;
}

export interface SpreadsheetSelectionSessionApi {
  addRange(anchor: CellCoord, extent?: CellCoord): void;
  autofillTo(target: CellCoord): void;
  enterFromGrid(shift?: boolean): void;
  extend(extent: CellCoord): void;
  extendColumnHeaderSelection(col: number, rows: number): boolean;
  extendRowHeaderSelection(row: number, cols: number): boolean;
  getActiveCell(): CellCoord;
  getActiveCellData(): WorkbookReadView<CellData> | undefined;
  getActiveCellLabel(): string;
  getAutofillPlan(target: CellCoord): AutofillPlan | null;
  getBounds(): RectBounds;
  getFocusCell(): CellCoord;
  getLabel(): string;
  getModel(): SpreadsheetSelectionReadModel;
  getNameBoxLabel(): string;
  hasSingleRange(): boolean;
  isActiveCell(row: number, col: number): boolean;
  isCellSelected(row: number, col: number): boolean;
  navigate(direction: Direction, shift?: boolean): void;
  prepareBodyContextMenuSelection(coord: CellCoord, selected: boolean): boolean;
  prepareColumnHeaderContextMenuSelection(col: number, rows: number): boolean;
  prepareRowHeaderContextMenuSelection(row: number, cols: number): boolean;
  selectAllHeaders(rows: number, cols: number): boolean;
  selectColumnHeader(col: number, rows: number, shift?: boolean, additive?: boolean): boolean;
  selectRowHeader(row: number, cols: number, shift?: boolean, additive?: boolean): boolean;
  selectTableRange(bounds: RectBounds, additive?: boolean): boolean;
  setActiveCell(coord: CellCoord): void;
  setRange(anchor: CellCoord, extent: CellCoord): void;
  tab(shift?: boolean): void;
}

/** @internal Cross-facet coordination surface used by SpreadsheetSession composition. */
export interface SelectionSessionInternalApi {
  buildRange(
    anchor: CellCoord,
    extent: CellCoord,
    sheetId?: string,
  ): {
    activeCell: CellCoord;
    range: SelectionRange;
  };
  buildState(anchor: CellCoord, extent: CellCoord, sheetId?: string): SelectionState;
  getFocus(): CellCoord;
  getNavigatedCoord(coord: CellCoord, direction: Direction): CellCoord;
  moveActiveCellBy(dRow: number, dCol: number): void;
  setFocus(coord: CellCoord, sheetId?: string): CellCoord;
}

const DELTAS: Record<Direction, [number, number]> = {
  up: [-1, 0],
  down: [1, 0],
  left: [0, -1],
  right: [0, 1],
};

const SERIES_EPSILON = 1e-9;

type SeriesInputKind = "number" | TemporalInputKind;

interface ParsedSeriesInput {
  kind: SeriesInputKind;
  value: NumericValue;
}

function mod(value: number, size: number): number {
  return ((value % size) + size) % size;
}

export class SelectionSessionFacet implements SpreadsheetSelectionSessionApi {
  readonly internal: SelectionSessionInternalApi;

  private focus: CellCoord;

  constructor(private readonly context: SelectionSessionContext) {
    this.focus = { ...context.getState().selection.activeCell };
    this.internal = {
      buildRange: (anchor, extent, sheetId) => this.buildRange(anchor, extent, sheetId),
      buildState: (anchor, extent, sheetId) => this.buildState(anchor, extent, sheetId),
      getFocus: () => this.getFocusCell(),
      getNavigatedCoord: (coord, direction) => this.getNavigatedCoord(coord, direction),
      moveActiveCellBy: (dRow, dCol) => this.moveActiveCellBy(dRow, dCol),
      setFocus: (coord, sheetId) => this.setFocus(coord, sheetId),
    };
  }

  addRange(anchor: CellCoord, extent: CellCoord = anchor): void {
    this.setFocus(extent);
    const { activeCell, range } = this.buildRange(anchor, extent);
    const ranges = this.context.getState().selection.ranges;
    const nextRanges = ranges.some((existing) => rangesEqual(existing, range))
      ? ranges
      : [...ranges, range];

    this.context.setState({
      selectedSheetObjectId: null,
      selection: {
        activeCell,
        ranges: nextRanges,
      },
    });
  }

  private buildRange(
    anchor: CellCoord,
    extent: CellCoord,
    sheetId: string = this.context.getState().activeSheetId,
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
    const expanded = this.context.engine.getExpandedBounds(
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

  private buildState(
    anchor: CellCoord,
    extent: CellCoord,
    sheetId: string = this.context.getState().activeSheetId,
  ): SelectionState {
    const { activeCell, range } = this.buildRange(anchor, extent, sheetId);
    return {
      activeCell,
      ranges: [range],
    };
  }

  autofillTo(target: CellCoord): void {
    const state = this.context.getState();
    if (state.editingCell) return;
    if (state.selection.ranges.length !== 1) return;

    const selectionBounds = normalizeBounds(getSelectionBounds(state.selection));
    if (this.context.engine.hasMergeInRange(state.activeSheetId, selectionBounds)) return;

    const plan = this.getAutofillPlan(target);
    if (!plan) return;
    if (this.context.engine.hasMergeInRange(state.activeSheetId, plan.expanded)) return;

    const sheet = this.context.engine.getSheet(state.activeSheetId);
    if (!sheet) return;
    const numeric = this.context.engine.getNumericBackend();
    const locale = this.context.engine.getLocale();
    const { dateOrderPreference, decimalSeparator, thousandsSeparator } =
      this.context.engine.getSettings();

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
    const rangeFillMappings: WorkbookRangeFillCellMapping[] = [];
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
        rangeFillMappings.push({ source: src, target: { row, col } });

        if (seriesInput !== null) {
          cellWrites.push({
            kind: "input",
            sheetId: state.activeSheetId,
            row,
            col,
            input: seriesInput,
            mutation: {
              operation: "fillSeries",
              ...(srcCell ? { source: cloneWorkbookCell(srcCell) } : {}),
            },
          });
          continue;
        }

        if (!srcCell) {
          cellWrites.push({
            kind: "delete",
            sheetId: state.activeSheetId,
            row,
            col,
          });
          continue;
        }

        cellWrites.push(createWorkbookCellTransferWrite(
          { sheetId: state.activeSheetId, row, col },
          captureWorkbookCellTransferPayload(srcCell),
          {
            input: translateFormulaReferences(
              srcCell.input,
              row - src.row,
              col - src.col,
            ),
            ...(isFormulaInput(srcCell.input) ? { formulaMode: "canonical" as const } : {}),
          },
        ));
      }
    }

    const metadataPlan = createWorkbookRangeFillMetadataPlan(
      // The planner reads the sheet and owns its returned plan.
      sheet as Worksheet,
      rangeFillMappings,
    );
    const writeResult = this.context.withDocumentHistoryResult(
      () => this.context.engine.writeRangeFill(
        state.activeSheetId,
        cellWrites,
        metadataPlan,
        { formulaPlan: "rebuild" },
      ),
      (result) => result.ok,
    );
    if (!writeResult.ok) return;

    this.context.setState({
      selectedSheetObjectId: null,
      selection: {
        activeCell: state.selection.activeCell,
        ranges: [{ start: plan.expanded.topLeft, end: plan.expanded.bottomRight }],
      },
    });
  }

  enterFromGrid(shift: boolean = false): void {
    if (shift) {
      this.moveActiveCellBy(-1, 0);
    } else if (!this.context.getState().editingCell) {
      this.context.startEditing();
    }
  }

  extend(extent: CellCoord): void {
    const state = this.context.getState();
    const lastRange = state.selection.ranges[state.selection.ranges.length - 1];
    if (!lastRange) {
      this.setRange(extent, extent);
      return;
    }

    this.setFocus(extent);
    const { activeCell, range } = this.buildRange(lastRange.start, extent);
    this.context.setState({
      selectedSheetObjectId: null,
      selection: {
        activeCell,
        ranges: [...state.selection.ranges.slice(0, -1), range],
      },
    });
  }

  extendColumnHeaderSelection(col: number, rows: number): boolean {
    if (!this.prepareHeaderSelection()) return false;

    this.extend({ row: rows - 1, col });
    return true;
  }

  extendRowHeaderSelection(row: number, cols: number): boolean {
    if (!this.prepareHeaderSelection()) return false;

    this.extend({ row, col: cols - 1 });
    return true;
  }

  getActiveCell(): CellCoord {
    return this.context.getState().selection.activeCell;
  }

  getActiveCellData(): WorkbookReadView<CellData> | undefined {
    const state = this.context.getState();
    const { activeCell } = state.selection;
    return this.context.engine.getCellData(state.activeSheetId, activeCell.row, activeCell.col);
  }

  getActiveCellLabel(): string {
    return coordToLabel(this.context.getState().selection.activeCell);
  }

  getAutofillPlan(target: CellCoord): AutofillPlan | null {
    return resolveAutofillPlan(this.context.getState().selection, target);
  }

  getBounds(): RectBounds {
    return normalizeBounds(getSelectionBounds(this.context.getState().selection));
  }

  getFocusCell(): CellCoord {
    return { ...this.focus };
  }

  private getNavigatedCoord(coord: CellCoord, direction: Direction): CellCoord {
    const { rows, cols } = this.context.engine.getState().config;
    const activeSheetId = this.context.getState().activeSheetId;
    const info = this.context.engine.getMergeInfo(activeSheetId, coord);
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

  getLabel(): string {
    const selection = this.context.getState().selection;
    if (selection.ranges.length !== 1) {
      return coordToLabel(selection.activeCell);
    }

    const bounds = getSelectionBounds(selection);
    const start = coordToLabel(bounds.topLeft);
    const end = coordToLabel(bounds.bottomRight);
    return start === end ? start : `${start}:${end}`;
  }

  getNameBoxLabel(): string {
    const state = this.context.getState();
    if (state.selection.ranges.length !== 1) {
      return this.getLabel();
    }

    const document = this.context.engine.getState();
    const bounds = getSelectionBounds(state.selection);
    const namedRange = findNamedRangeForBounds(
      document.namedRanges,
      state.activeSheetId,
      bounds.topLeft,
      bounds.bottomRight,
      state.activeSheetId,
    );

    return namedRange?.name ?? this.getLabel();
  }

  getModel(): SpreadsheetSelectionReadModel {
    return {
      activeCell: this.getActiveCell(),
      activeCellData: this.getActiveCellData(),
      activeCellLabel: this.getActiveCellLabel(),
      bounds: this.getBounds(),
      focusCell: this.getFocusCell(),
      hasSingleRange: this.hasSingleRange(),
      label: this.getLabel(),
      nameBoxLabel: this.getNameBoxLabel(),
    };
  }

  hasSingleRange(): boolean {
    return this.context.getState().selection.ranges.length === 1;
  }

  isActiveCell(row: number, col: number): boolean {
    const activeCell = this.context.getState().selection.activeCell;
    return activeCell.row === row && activeCell.col === col;
  }

  isCellSelected(row: number, col: number): boolean {
    const state = this.context.getState();
    const bounds = getMergeBounds(
      this.context.engine.getSheet(state.activeSheetId),
      { row, col },
    );
    return isBoundsInSelection(bounds, state.selection);
  }

  private moveActiveCellBy(dRow: number, dCol: number): void {
    const activeCell = this.context.getState().selection.activeCell;
    if (dRow < 0) {
      this.setActiveCell(this.getNavigatedCoord(activeCell, "up"));
      return;
    }
    if (dRow > 0) {
      this.setActiveCell(this.getNavigatedCoord(activeCell, "down"));
      return;
    }
    if (dCol < 0) {
      this.setActiveCell(this.getNavigatedCoord(activeCell, "left"));
      return;
    }
    if (dCol > 0) {
      this.setActiveCell(this.getNavigatedCoord(activeCell, "right"));
    }
  }

  navigate(direction: Direction, shift: boolean = false): void {
    const [dRow, dCol] = DELTAS[direction];
    const state = this.context.getState();

    if (state.editingCell && this.context.isFormulaMode() && this.context.isAtRefInsertPoint()) {
      this.context.moveFormulaRef(dRow, dCol, shift);
      return;
    }

    if (state.editingCell) return;

    if (shift) {
      this.extend(this.getNavigatedCoord(this.getFocusCell(), direction));
    } else {
      this.setActiveCell(this.getNavigatedCoord(state.selection.activeCell, direction));
    }
  }

  prepareBodyContextMenuSelection(coord: CellCoord, selected: boolean): boolean {
    if (this.context.getState().editingCell || this.context.isFormulaMode()) {
      return false;
    }

    if (!selected) {
      this.setActiveCell(coord);
    }
    return true;
  }

  prepareColumnHeaderContextMenuSelection(col: number, rows: number): boolean {
    const state = this.context.getState();
    if (state.editingCell || this.context.isFormulaMode()) {
      return false;
    }

    if (!isSelectionWholeColumn(state.selection, col, rows)) {
      return this.selectColumnHeader(col, rows, false, false);
    }

    return true;
  }

  prepareRowHeaderContextMenuSelection(row: number, cols: number): boolean {
    const state = this.context.getState();
    if (state.editingCell || this.context.isFormulaMode()) {
      return false;
    }

    if (!isSelectionWholeRow(state.selection, row, cols)) {
      return this.selectRowHeader(row, cols, false, false);
    }

    return true;
  }

  selectAllHeaders(rows: number, cols: number): boolean {
    if (!this.prepareHeaderSelection()) return false;

    this.setRange(
      { row: 0, col: 0 },
      { row: rows - 1, col: cols - 1 },
    );
    return true;
  }

  selectColumnHeader(
    col: number,
    rows: number,
    shift = false,
    additive = false,
  ): boolean {
    if (!this.prepareHeaderSelection()) return false;

    if (shift) {
      const anchorCol = this.context.getState().selection.activeCell.col;
      this.setRange(
        { row: 0, col: anchorCol },
        { row: rows - 1, col },
      );
    } else if (additive) {
      this.addRange(
        { row: 0, col },
        { row: rows - 1, col },
      );
    } else {
      this.setRange(
        { row: 0, col },
        { row: rows - 1, col },
      );
    }

    return true;
  }

  selectRowHeader(
    row: number,
    cols: number,
    shift = false,
    additive = false,
  ): boolean {
    if (!this.prepareHeaderSelection()) return false;

    if (shift) {
      const anchorRow = this.context.getState().selection.activeCell.row;
      this.setRange(
        { row: anchorRow, col: 0 },
        { row, col: cols - 1 },
      );
    } else if (additive) {
      this.addRange(
        { row, col: 0 },
        { row, col: cols - 1 },
      );
    } else {
      this.setRange(
        { row, col: 0 },
        { row, col: cols - 1 },
      );
    }

    return true;
  }

  selectTableRange(bounds: RectBounds, additive = false): boolean {
    if (this.context.isFormulaMode()) return false;

    if (this.context.getState().editingCell) {
      if (!this.context.commitEdit()) return false;
    }

    if (additive) {
      this.addRange(bounds.topLeft, bounds.bottomRight);
    } else {
      this.setRange(bounds.topLeft, bounds.bottomRight);
    }
    return true;
  }

  setActiveCell(coord: CellCoord): void {
    const nextActiveCell = this.setFocus(coord);
    const selection = this.buildState(nextActiveCell, nextActiveCell);
    this.context.setState({
      selection,
      editingCell: null,
      editorSelectionStart: 0,
      editorSelectionEnd: 0,
      formulaAutocompleteIndex: -1,
      formulaSignatureOptionIndex: -1,
      selectedSheetObjectId: null,
    });
  }

  private setFocus(
    coord: CellCoord,
    sheetId: string = this.context.getState().activeSheetId,
  ): CellCoord {
    const resolved = this.resolveVisibleCoord(coord, sheetId);
    this.focus = resolved;
    return resolved;
  }

  setRange(anchor: CellCoord, extent: CellCoord): void {
    this.setFocus(extent);
    const selection = this.buildState(anchor, extent);
    this.context.setState({
      selectedSheetObjectId: null,
      selection,
    });
  }

  tab(shift: boolean = false): void {
    if (this.context.tabWithinActiveTable(shift)) return;

    this.setActiveCell(
      this.getNavigatedCoord(
        this.context.getState().selection.activeCell,
        shift ? "left" : "right",
      ),
    );
  }

  private prepareHeaderSelection(): boolean {
    if (this.context.isFormulaMode()) return false;

    if (this.context.getState().editingCell) {
      if (!this.context.commitEdit()) return false;
    }
    return true;
  }

  private resolveCoord(
    coord: CellCoord,
    sheetId: string = this.context.getState().activeSheetId,
  ): CellCoord {
    return this.context.engine.getResolvedCoord(sheetId, coord);
  }

  private isWholeAxisSelection(
    anchor: CellCoord,
    extent: CellCoord,
  ): boolean {
    const requested = normalizeBounds({ start: anchor, end: extent });
    const { rows, cols } = this.context.engine.getState().config;
    const spansAllRows =
      requested.topLeft.row === 0 && requested.bottomRight.row === rows - 1;
    const spansAllCols =
      requested.topLeft.col === 0 && requested.bottomRight.col === cols - 1;
    return spansAllRows || spansAllCols;
  }

  private getHiddenAxisMap(
    axis: "row" | "column",
    sheetId: string = this.context.getState().activeSheetId,
    mode: "effective" | "manual" = "effective",
  ): Record<number, boolean> {
    const sheet = this.context.engine.getSheet(sheetId);
    if (mode === "effective") {
      return axis === "row"
        ? this.context.engine.getEffectiveHiddenRows(sheetId)
        : this.context.engine.getEffectiveHiddenColumns(sheetId);
    }

    return axis === "row"
      ? (sheet?.hiddenRows ?? {})
      : (sheet?.hiddenColumns ?? {});
  }

  private findNearestVisibleAxisIndex(
    axis: "row" | "column",
    index: number,
    sheetId: string = this.context.getState().activeSheetId,
  ): number {
    const { rows, cols } = this.context.engine.getState().config;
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
    sheetId: string = this.context.getState().activeSheetId,
  ): number | null {
    const { rows, cols } = this.context.engine.getState().config;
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
    sheetId: string = this.context.getState().activeSheetId,
  ): CellCoord {
    const resolved = this.resolveCoord(coord, sheetId);
    return this.resolveCoord({
      row: this.findNearestVisibleAxisIndex("row", resolved.row, sheetId),
      col: this.findNearestVisibleAxisIndex("column", resolved.col, sheetId),
    }, sheetId);
  }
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

function isSelectionWholeColumn(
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

function isSelectionWholeRow(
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

function rangesEqual(a: SelectionRange, b: SelectionRange): boolean {
  return (
    a.start.row === b.start.row &&
    a.start.col === b.start.col &&
    a.end.row === b.end.row &&
    a.end.col === b.end.col
  );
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

import type { SelectionState } from "@msheet/core/types";
import { normalizeBounds } from "@msheet/core/bounds";
import type { SpreadsheetClipboard } from "./clipboard";
import type { SpreadsheetClipboardSessionApi } from "./clipboard-session";
import type { SpreadsheetFilterSessionApi } from "./filter-session";
import type { SpreadsheetPivotTableSessionApi } from "./pivot-table-session";
import {
  createGridContextMenuModel,
  type GridContextMenuCommand,
  type GridContextMenuKind,
  type GridContextMenuModel,
} from "./grid-context-menu-model";
import type { SessionKernel } from "./session-kernel";
import type { SpreadsheetStructuralSessionApi } from "./structural-session";
import type { SpreadsheetTableSessionApi } from "./table-session";
import type { SpreadsheetToolbarSessionApi } from "./toolbar-session";
import type { SpreadsheetFillSessionApi } from "./fill-session";
import type { SpreadsheetRemoveDuplicatesSessionApi } from "./remove-duplicates-session";
import type { SpreadsheetTrimWhitespaceSessionApi } from "./trim-whitespace-session";
import type { SpreadsheetHyperlinkSessionApi } from "./hyperlink-session";

export interface GridContextMenuSessionState {
  activeSheetId: string;
  clipboard: SpreadsheetClipboard | null;
  clipboardMode: "copy" | "cut" | null;
  selection: SelectionState;
}

export interface GridContextMenuSessionContext
  extends Pick<
    SessionKernel<GridContextMenuSessionState, never>,
    "dismissClipboardOverlay" | "engine" | "getState"
  > {
  clipboard: SpreadsheetClipboardSessionApi;
  filters: SpreadsheetFilterSessionApi;
  fill: SpreadsheetFillSessionApi;
  hyperlinks: SpreadsheetHyperlinkSessionApi;
  pivotTables: SpreadsheetPivotTableSessionApi;
  removeDuplicates: SpreadsheetRemoveDuplicatesSessionApi;
  trimWhitespace: SpreadsheetTrimWhitespaceSessionApi;
  structural: SpreadsheetStructuralSessionApi;
  tables: SpreadsheetTableSessionApi;
  toolbar: SpreadsheetToolbarSessionApi;
}

export interface SpreadsheetGridContextMenuSessionApi {
  dispatch(command: unknown): boolean;
  execute(command: GridContextMenuCommand): boolean;
  getModel(kind: GridContextMenuKind): GridContextMenuModel;
}

export function canInsertClipboardCellsFromSessionState(
  engine: GridContextMenuSessionContext["engine"],
  state: Pick<GridContextMenuSessionState, "clipboard" | "clipboardMode">,
): boolean {
  const { clipboard, clipboardMode } = state;
  if (!clipboard || !clipboardMode) return false;
  if (clipboardMode === "copy") return true;

  const cutSource = clipboard.cutSource;
  return cutSource !== undefined
    && cutSource.runtimeIdentity === engine.getRuntimeIdentity()
    && cutSource.runtimeRevision === engine.getRuntimeRevision()
    && engine.getSheet(clipboard.sourceSheetId) !== undefined;
}

export class GridContextMenuSessionFacet implements SpreadsheetGridContextMenuSessionApi {
  constructor(private readonly context: GridContextMenuSessionContext) {}

  getModel(kind: GridContextMenuKind): GridContextMenuModel {
    const document = this.context.engine.getState();
    const state = this.context.getState();
    const activeSheet = document.sheets[state.activeSheetId];
    const pivotGrouping = kind === "cell"
      ? this.context.pivotTables.getManualGroupingReadModel()
      : null;
    const pivotShowDetails = kind === "cell"
      ? this.context.pivotTables.getShowDetailsReadModel()
      : null;
    const pivotSelection = kind === "cell"
      ? this.context.pivotTables.getSelectionReadModel()
      : null;
    const trimWhitespace = this.context.trimWhitespace.getReadModel();
    const selectionBounds = state.selection.ranges[0]
      ? normalizeBounds(state.selection.ranges[0])
      : null;
    const rowStart = selectionBounds?.topLeft.row ?? state.selection.activeCell.row;
    const rowCount = selectionBounds
      ? selectionBounds.bottomRight.row - selectionBounds.topLeft.row + 1
      : 1;
    const columnStart = selectionBounds?.topLeft.col ?? state.selection.activeCell.col;
    const columnCount = selectionBounds
      ? selectionBounds.bottomRight.col - selectionBounds.topLeft.col + 1
      : 1;

    return createGridContextMenuModel({
      canInsertClipboardCells: canInsertClipboardCellsFromSessionState(
        this.context.engine,
        state,
      ),
      canGroupColumns: kind === "column" && this.context.engine.canGroupColumns(
        state.activeSheetId,
        columnStart,
        columnCount,
      ),
      canGroupRows: kind === "row" && this.context.engine.canGroupRows(
        state.activeSheetId,
        rowStart,
        rowCount,
      ),
      canClearFilter: this.context.filters.canClearRangeFilters(),
      canCreateFilter: this.context.filters.canCreateRangeFilter(),
      canRemoveDuplicates: this.context.removeDuplicates.getReadModel().enabled,
      canTrimWhitespace: trimWhitespace.enabled,
      canEditTableColumns: this.context.tables.canEditActiveColumns(),
      canEditTableRows: this.context.tables.canEditActiveRows(),
      canFilterByCellValue: this.context.filters.canFilterBySelectedCellValue(),
      canUngroupColumns: kind === "column" && this.context.engine.canUngroupColumns(
        state.activeSheetId,
        columnStart,
        columnCount,
      ),
      canUngroupRows: kind === "row" && this.context.engine.canUngroupRows(
        state.activeSheetId,
        rowStart,
        rowCount,
      ),
      clipboard: state.clipboard,
      clipboardMode: state.clipboardMode,
      cellShifts: kind === "cell"
        ? this.context.structural.getCellShiftReadModel()
        : undefined,
      cols: document.config.cols,
      dispatchCommand: (command) => this.execute(command),
      fillDirections: this.context.fill.getReadModel().directions,
      hiddenColumns: this.context.engine.getEffectiveHiddenColumns(state.activeSheetId),
      hiddenRows: this.context.engine.getEffectiveHiddenRows(state.activeSheetId),
      manuallyHiddenColumns: activeSheet?.hiddenColumns ?? {},
      manuallyHiddenRows: activeSheet?.hiddenRows ?? {},
      kind,
      hyperlink: kind === "cell"
        ? this.context.hyperlinks.getAuthoringReadModel()
        : undefined,
      ...(pivotGrouping?.groupCommand
        ? { pivotGroupCommand: pivotGrouping.groupCommand }
        : {}),
      ...(pivotShowDetails
        ? { pivotShowDetailsCommand: pivotShowDetails.command }
        : {}),
      ...(pivotSelection
        ? {
            pivotSelectionCommands: [
              pivotSelection.selectReportCommand,
              pivotSelection.selectLabelsCommand,
              pivotSelection.selectValuesCommand,
            ],
          }
        : {}),
      ...(pivotGrouping?.ungroupCommand
        ? { pivotUngroupCommand: pivotGrouping.ungroupCommand }
        : {}),
      rows: document.config.rows,
      selection: state.selection,
      trimWhitespaceCommand: trimWhitespace.command ?? undefined,
    });
  }

  execute(command: GridContextMenuCommand): boolean {
    switch (command.kind) {
      case "clearAll":
        return this.executeClearCommand(() => this.context.toolbar.clearSelectedAll());
      case "clearContent":
        return this.executeClearCommand(() => this.context.toolbar.clearSelection());
      case "clearFilter":
        return this.executeClipboardDismissingCommand(() =>
          this.context.filters.clearRangeFilters()
        );
      case "clearFormatting":
        return this.executeClearCommand(() => (
          this.context.toolbar.clearSelectedFormatting()
        ));
      case "copy":
        this.context.clipboard.copy();
        return true;
      case "createFilter":
        return this.executeClipboardDismissingCommand(() =>
          this.context.filters.createRangeFilterFromSelection()
        );
      case "cut":
        this.context.clipboard.cut();
        return true;
      case "deleteColumns":
      case "deleteRows":
      case "deleteCells":
      case "hideColumns":
      case "hideRows":
      case "groupColumns":
      case "groupRows":
      case "insertColumnsLeft":
      case "insertColumnsRight":
      case "insertCells":
      case "insertRowsAbove":
      case "insertRowsBelow":
      case "showHiddenColumns":
      case "showHiddenRows":
      case "ungroupColumns":
      case "ungroupRows":
        return this.context.structural.dispatch(command);
      case "groupPivotTableItems":
      case "ungroupPivotTableItems":
        void this.context.pivotTables.dispatchCommandAsync(command);
        this.context.dismissClipboardOverlay();
        return true;
      case "activateHyperlink": {
        const result = this.context.hyperlinks.execute(command);
        return result.ok || result.code === "unsafeProtocol";
      }
      case "removeHyperlink":
        return this.context.hyperlinks.execute(command).ok;
      case "editHyperlink":
        return false;
      case "showPivotTableDetails": {
        const result = this.context.pivotTables.dispatchCommand(command);
        if (!result.ok) return false;
        this.context.dismissClipboardOverlay();
        return true;
      }
      case "selectPivotTableRegion": {
        const result = this.context.pivotTables.dispatchCommand(command);
        if (!result.ok) return false;
        this.context.dismissClipboardOverlay();
        return true;
      }
      case "deleteTableColumns":
        return this.executeClipboardDismissingCommand(() =>
          this.context.tables.deleteColumns()
        );
      case "deleteTableRows":
        return this.executeClipboardDismissingCommand(() =>
          this.context.tables.deleteRows()
        );
      case "filterByCellValue":
        return this.executeClipboardDismissingCommand(() =>
          this.context.filters.filterBySelectedCellValue()
        );
      case "fillSelection":
        return this.context.fill.execute(command);
      case "insertClipboardCells":
        return this.context.clipboard.insertCells(command.shift);
      case "insertTableColumnsLeft":
        return this.executeClipboardDismissingCommand(() =>
          this.context.tables.insertColumnsLeft()
        );
      case "insertTableColumnsRight":
        return this.executeClipboardDismissingCommand(() =>
          this.context.tables.insertColumnsRight()
        );
      case "insertTableRowsAbove":
        return this.executeClipboardDismissingCommand(() =>
          this.context.tables.insertRowsAbove()
        );
      case "insertTableRowsBelow":
        return this.executeClipboardDismissingCommand(() =>
          this.context.tables.insertRowsBelow()
        );
      case "paste": {
        const state = this.context.getState();
        if (!state.clipboard || !state.clipboardMode) return false;
        return this.context.clipboard.paste().ok;
      }
      case "pasteSpecial": {
        const state = this.context.getState();
        if (!state.clipboard || !state.clipboardMode) return false;
        return this.context.clipboard.pasteSpecial(command.mode).ok;
      }
      case "trimWhitespace":
        return this.context.trimWhitespace.dispatch(command).ok;
    }
  }

  dispatch(command: unknown): boolean {
    if (!isGridContextMenuCommand(command)) return false;
    return this.execute(command);
  }

  private executeClipboardDismissingCommand(action: () => boolean): boolean {
    const handled = action();
    if (handled) {
      this.context.dismissClipboardOverlay();
    }
    return handled;
  }

  private executeClearCommand(action: () => { ok: boolean }): boolean {
    const result = action();
    if (result.ok) {
      this.context.dismissClipboardOverlay();
    }
    return result.ok;
  }
}

function isGridContextMenuCommand(command: unknown): command is GridContextMenuCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) {
    return false;
  }

  return command.kind === "clearAll"
    || command.kind === "clearContent"
    || command.kind === "clearFilter"
    || command.kind === "clearFormatting"
    || command.kind === "copy"
    || command.kind === "createFilter"
    || command.kind === "cut"
    || command.kind === "deleteColumns"
    || command.kind === "deleteCells"
    || command.kind === "deleteRows"
    || command.kind === "deleteTableColumns"
    || command.kind === "deleteTableRows"
    || command.kind === "filterByCellValue"
    || command.kind === "fillSelection"
    || command.kind === "hideColumns"
    || command.kind === "hideRows"
    || command.kind === "groupColumns"
    || command.kind === "groupRows"
    || command.kind === "editHyperlink"
    || command.kind === "activateHyperlink"
    || command.kind === "removeHyperlink"
    || command.kind === "groupPivotTableItems"
    || command.kind === "insertClipboardCells"
    || command.kind === "insertCells"
    || command.kind === "insertColumnsLeft"
    || command.kind === "insertColumnsRight"
    || command.kind === "insertRowsAbove"
    || command.kind === "insertRowsBelow"
    || command.kind === "insertTableColumnsLeft"
    || command.kind === "insertTableColumnsRight"
    || command.kind === "insertTableRowsAbove"
    || command.kind === "insertTableRowsBelow"
    || command.kind === "paste"
    || command.kind === "pasteSpecial"
    || command.kind === "selectPivotTableRegion"
    || command.kind === "showHiddenColumns"
    || command.kind === "showHiddenRows"
    || command.kind === "showPivotTableDetails"
    || command.kind === "trimWhitespace"
    || command.kind === "ungroupPivotTableItems"
    || command.kind === "ungroupColumns"
    || command.kind === "ungroupRows";
}

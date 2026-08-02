import { normalizeBounds, type RectBounds } from "@msheet/core/bounds";
import { parseKey } from "@msheet/core/cell-address";
import type {
  CellFormat,
  SelectionRange,
  SelectionState,
  WorksheetPrintSettings,
} from "@msheet/core/types";
import type { SpreadsheetEngine } from "@msheet/workbook";
import {
  createCellDisplayResolver,
  getCellDisplayTextAlign,
} from "./cell-display";
import { formatCellRange } from "./conditional-format-ranges";

export type SpreadsheetPrintScope = "selection" | "active-sheet" | "workbook";

export interface SpreadsheetPrintScopeOptionReadModel {
  id: SpreadsheetPrintScope;
  enabled: boolean;
}

export interface SpreadsheetPrintCellReadModel {
  row: number;
  col: number;
  text: string;
  textAlign: "left" | "center" | "right";
  format?: CellFormat;
}

export interface SpreadsheetPrintSheetReadModel {
  sheetId: string;
  sheetName: string;
  settings: WorksheetPrintSettings;
  regions: RectBounds[];
  columnWidths: Record<number, number>;
  rowHeights: Record<number, number>;
  hiddenColumns: Record<number, boolean>;
  hiddenRows: Record<number, boolean>;
  filteredRows: Record<number, boolean>;
  cells: SpreadsheetPrintCellReadModel[];
}

export interface SpreadsheetPrintReadModel {
  scope: SpreadsheetPrintScope;
  scopeOptions: SpreadsheetPrintScopeOptionReadModel[];
  activeSheetPrintArea: SpreadsheetPrintAreaReadModel;
  sheets: SpreadsheetPrintSheetReadModel[];
}

export interface SpreadsheetPrintAreaReadModel {
  ranges: SelectionRange[];
  rangeText: string;
  setFromSelection: {
    enabled: boolean;
    command: { kind: "setPrintAreaFromSelection" };
  };
  clear: {
    enabled: boolean;
    command: { kind: "clearPrintArea" };
  };
}

export type SpreadsheetPrintCommand =
  | { kind: "setPrintScope"; scope: SpreadsheetPrintScope }
  | { kind: "setActiveSheetPrintSettings"; settings: Partial<WorksheetPrintSettings> }
  | { kind: "setPrintAreaFromSelection" }
  | { kind: "clearPrintArea" };

export interface SpreadsheetPrintSessionApi {
  getReadModel(): SpreadsheetPrintReadModel;
  getPrintAreaReadModel(): SpreadsheetPrintAreaReadModel;
  setScope(scope: SpreadsheetPrintScope): void;
  updateActiveSheetSettings(settings: Partial<WorksheetPrintSettings>): boolean;
  setPrintAreaFromSelection(): boolean;
  clearPrintArea(): boolean;
  execute(command: SpreadsheetPrintCommand): boolean;
  dispatch(command: unknown): boolean;
}

interface PrintSessionState {
  activeSheetId: string;
  printScope: SpreadsheetPrintScope;
  selection: SelectionState;
}

export interface PrintSessionContext {
  readonly engine: SpreadsheetEngine;
  getState(): PrintSessionState;
  setState(partial: Partial<PrintSessionState>): void;
  withDocumentHistoryResult<T>(
    action: () => T,
    shouldRecord?: (result: T) => boolean,
  ): T;
}

function coordInBounds(row: number, col: number, bounds: RectBounds): boolean {
  return row >= bounds.topLeft.row
    && row <= bounds.bottomRight.row
    && col >= bounds.topLeft.col
    && col <= bounds.bottomRight.col;
}

function getSheetRegions(
  context: PrintSessionContext,
  sheetId: string,
  scope: SpreadsheetPrintScope,
  settings: WorksheetPrintSettings,
): RectBounds[] {
  if (scope === "selection") {
    return context.getState().selection.ranges.map((range) => normalizeBounds(range));
  }
  if (settings.printArea && settings.printArea.length > 0) {
    return settings.printArea.map((range) => normalizeBounds(range));
  }
  const usedRange = context.engine.getUsedRange(sheetId);
  return [usedRange ?? {
    topLeft: { row: 0, col: 0 },
    bottomRight: { row: 0, col: 0 },
  }];
}

export class PrintSessionFacet implements SpreadsheetPrintSessionApi {
  constructor(private readonly context: PrintSessionContext) {}

  getPrintAreaReadModel(): SpreadsheetPrintAreaReadModel {
    const state = this.context.getState();
    const settings = this.context.engine.getWorksheetPrintSettings(state.activeSheetId);
    const printArea = settings?.printArea ?? [];
    return {
      ranges: printArea.map((range) => ({
        start: { ...range.start },
        end: { ...range.end },
      })),
      rangeText: printArea.map(formatCellRange).join(", "),
      setFromSelection: {
        enabled: state.selection.ranges.length > 0,
        command: { kind: "setPrintAreaFromSelection" },
      },
      clear: {
        enabled: printArea.length > 0,
        command: { kind: "clearPrintArea" },
      },
    };
  }

  getReadModel(): SpreadsheetPrintReadModel {
    const state = this.context.getState();
    const document = this.context.engine.getState();
    const sheetIds = state.printScope === "workbook"
      ? document.sheetOrder
      : [state.activeSheetId];
    const display = this.context.engine.getSettings();
    const resolveDisplay = createCellDisplayResolver(
      display.locale,
      display.dateOrderPreference,
      display.decimalSeparator,
      display.thousandsSeparator,
      display.functionLanguage,
    );

    const sheets = sheetIds.flatMap((sheetId): SpreadsheetPrintSheetReadModel[] => {
      const sheet = document.sheets[sheetId];
      const settings = this.context.engine.getWorksheetPrintSettings(sheetId);
      if (!sheet || !settings) return [];
      const regions = getSheetRegions(this.context, sheetId, state.printScope, settings);
      const cells: SpreadsheetPrintCellReadModel[] = [];
      for (const [key, cell] of Object.entries(sheet.cells)) {
        const { row, col } = parseKey(key);
        if (!regions.some((bounds) => coordInBounds(row, col, bounds))) continue;
        if (sheet.hiddenColumns?.[col] || sheet.hiddenRows?.[row] || sheet.filteredRows?.[row]) {
          continue;
        }
        const text = resolveDisplay(cell).text;
        cells.push({
          row,
          col,
          text,
          textAlign: getCellDisplayTextAlign(cell),
          ...(cell.format ? { format: { ...cell.format } } : {}),
        });
      }
      return [{
        sheetId,
        sheetName: sheet.name,
        settings,
        regions,
        columnWidths: { ...sheet.columnWidths },
        rowHeights: { ...sheet.rowHeights },
        hiddenColumns: { ...(sheet.hiddenColumns ?? {}) },
        hiddenRows: { ...(sheet.hiddenRows ?? {}) },
        filteredRows: { ...(sheet.filteredRows ?? {}) },
        cells,
      }];
    });

    return {
      scope: state.printScope,
      scopeOptions: [
        { id: "selection", enabled: state.selection.ranges.length > 0 },
        { id: "active-sheet", enabled: true },
        { id: "workbook", enabled: document.sheetOrder.length > 0 },
      ],
      activeSheetPrintArea: this.getPrintAreaReadModel(),
      sheets,
    };
  }

  setScope(scope: SpreadsheetPrintScope): void {
    this.context.setState({ printScope: scope });
  }

  updateActiveSheetSettings(settings: Partial<WorksheetPrintSettings>): boolean {
    const { activeSheetId } = this.context.getState();
    return this.context.withDocumentHistoryResult(
      () => this.context.engine.setWorksheetPrintSettings(activeSheetId, settings),
      (changed) => changed,
    );
  }

  setPrintAreaFromSelection(): boolean {
    const ranges = this.context.getState().selection.ranges.map((range) => ({
      start: { ...range.start },
      end: { ...range.end },
    }));
    if (ranges.length === 0) return false;
    return this.updateActiveSheetSettings({ printArea: ranges });
  }

  clearPrintArea(): boolean {
    const { activeSheetId } = this.context.getState();
    const settings = this.context.engine.getWorksheetPrintSettings(activeSheetId);
    if (!settings?.printArea?.length) return false;
    return this.updateActiveSheetSettings({ printArea: undefined });
  }

  execute(command: SpreadsheetPrintCommand): boolean {
    if (command.kind === "setPrintScope") {
      this.setScope(command.scope);
      return true;
    }
    if (command.kind === "setActiveSheetPrintSettings") {
      return this.updateActiveSheetSettings(command.settings);
    }
    return command.kind === "setPrintAreaFromSelection"
      ? this.setPrintAreaFromSelection()
      : this.clearPrintArea();
  }

  dispatch(command: unknown): boolean {
    if (!isSpreadsheetPrintCommand(command)) return false;
    return this.execute(command);
  }
}

function isSpreadsheetPrintCommand(command: unknown): command is SpreadsheetPrintCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) return false;
  if (command.kind === "setPrintScope") {
    return "scope" in command
      && (command.scope === "selection"
        || command.scope === "active-sheet"
        || command.scope === "workbook");
  }
  if (command.kind === "setPrintAreaFromSelection" || command.kind === "clearPrintArea") {
    return true;
  }
  return command.kind === "setActiveSheetPrintSettings"
    && "settings" in command
    && typeof command.settings === "object"
    && command.settings !== null;
}

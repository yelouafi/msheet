import { normalizeBounds, type RectBounds } from "@msheet/core/bounds";
import { parseKey } from "@msheet/core/cell-address";
import type {
  CellFormat,
  SelectionState,
  WorksheetPrintSettings,
} from "@msheet/core/types";
import type { SpreadsheetEngine } from "@msheet/workbook";
import {
  createCellDisplayResolver,
  getCellDisplayTextAlign,
} from "./cell-display";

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
  sheets: SpreadsheetPrintSheetReadModel[];
}

export type SpreadsheetPrintCommand =
  | { kind: "setPrintScope"; scope: SpreadsheetPrintScope }
  | { kind: "setActiveSheetPrintSettings"; settings: Partial<WorksheetPrintSettings> };

export interface SpreadsheetPrintSessionApi {
  getReadModel(): SpreadsheetPrintReadModel;
  setScope(scope: SpreadsheetPrintScope): void;
  updateActiveSheetSettings(settings: Partial<WorksheetPrintSettings>): boolean;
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
): RectBounds[] {
  if (scope === "selection") {
    return context.getState().selection.ranges.map((range) => normalizeBounds(range));
  }
  const usedRange = context.engine.getUsedRange(sheetId);
  return [usedRange ?? {
    topLeft: { row: 0, col: 0 },
    bottomRight: { row: 0, col: 0 },
  }];
}

export class PrintSessionFacet implements SpreadsheetPrintSessionApi {
  constructor(private readonly context: PrintSessionContext) {}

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
      const regions = getSheetRegions(this.context, sheetId, state.printScope);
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

  execute(command: SpreadsheetPrintCommand): boolean {
    if (command.kind === "setPrintScope") {
      this.setScope(command.scope);
      return true;
    }
    return this.updateActiveSheetSettings(command.settings);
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
  return command.kind === "setActiveSheetPrintSettings"
    && "settings" in command
    && typeof command.settings === "object"
    && command.settings !== null;
}

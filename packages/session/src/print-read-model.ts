import type {ResolvedCellTextRun} from "./resolve-cell-text-runs";
import type {FormattedCellDisplay} from "./cell-display";
import type {Immutable} from "@msheet/core/owned-data";
import type { ChartPointRenderData, ChartPointPresentation } from "@msheet/charts";
import type { RectBounds } from "@msheet/core/bounds";
import type {
  BorderEdge, ResolvedBorder, ConcreteCellFormat, SelectionRange, SheetObject, SpreadsheetTable,
  WorksheetHeaderFooterField, WorksheetPrintSettings, WorksheetPrintTitleRange,
} from "@msheet/core/types";
import type { PivotTableCellStyleReadModel } from "./pivot-table-style-read-model";

export type SpreadsheetPrintScope = "selection" | "active-sheet" | "workbook";

export interface SpreadsheetPrintScopeOptionReadModel {
  id: SpreadsheetPrintScope;
  enabled: boolean;
}

export interface SpreadsheetPrintCellReadModel {
  row: number;
  col: number;
  text: string;
  fill?: FormattedCellDisplay["fill"];
  runs?: readonly ResolvedCellTextRun[];
  hasContent: boolean;
  hidden?: boolean;
  isNumeric?: boolean;
  textAlign: "left" | "center" | "right";
  centerAcrossSelection?: true;
  hyperlink?: boolean;
  format?: ConcreteCellFormat;
  /** Resolved display/explicit colour, before structured-style and default fallbacks. */
  textColor?: string;
  defaultTextColor?: string;
  pivotTableStyle?: PivotTableCellStyleReadModel;
}

export interface SpreadsheetPrintMergeReadModel {
  start: { row: number; col: number };
  end: { row: number; col: number };
}

export interface SpreadsheetPrintSheetObjectReadModel {
  object: Immutable<SheetObject> | Immutable<Pick<SheetObject, "id" | "name" | "anchor" | "zIndex"> & (
    | {kind: "chart"; chart?: ChartPointPresentation}
    | Pick<Extract<SheetObject, {kind: "image"}>, "kind" | "image">
    | Pick<Extract<SheetObject, {kind: "slicer"}>, "kind" | "slicer">
  )>;
  chartData?: ChartPointRenderData | null;
}

export interface SpreadsheetPrintSheetReadModel {
  sheetId: string;
  sheetName: string;
  settings: WorksheetPrintSettings;
  /** The only printable geometry; settings.printArea may retain whole-axis bounds. */
  regions: RectBounds[];
  columnWidths: Record<number, number>;
  defaultRowHeight: number;
  rowHeights: Record<number, number>;
  hiddenColumns: Record<number, boolean>;
  hiddenRows: Record<number, boolean>;
  filteredRows: Record<number, boolean>;
  rowLimit: number;
  columnLimit: number;
  borderEdges: Record<string, BorderEdge | ResolvedBorder>;
  merges: Record<string, SpreadsheetPrintMergeReadModel>;
  tables: SpreadsheetTable[];
  sheetObjects: SpreadsheetPrintSheetObjectReadModel[];
  cells: SpreadsheetPrintCellReadModel[];
  fillRuns: {row: number; startCol: number; endCol: number; backgroundColor: string}[];
  /** Text owners and blockers outside the printed blocks; never cell presentation. */
  contextCells: SpreadsheetPrintCellReadModel[];
}

export type SpreadsheetPageLayoutReadModel = Pick<
  SpreadsheetPrintSheetReadModel,
  | "sheetId"
  | "settings"
  | "regions"
  | "columnWidths"
  | "defaultRowHeight"
  | "rowHeights"
  | "hiddenColumns"
  | "hiddenRows"
  | "filteredRows"
  | "rowLimit"
  | "columnLimit"
>;

export interface SpreadsheetPrintReadModel {
  locale: string;
  scope: SpreadsheetPrintScope;
  scopeOptions: SpreadsheetPrintScopeOptionReadModel[];
  activeSheetPrintArea: SpreadsheetPrintAreaReadModel;
  activeSheetPageBreaks: SpreadsheetPrintPageBreakReadModel;
  activeSheetRepeatTitles: SpreadsheetPrintRepeatTitlesReadModel;
  activeSheetHeaderFooter: SpreadsheetPrintHeaderFooterReadModel;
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

export type SpreadsheetPrintPageBreakAxis = "row" | "column";

export interface SpreadsheetPrintPageBreakItemReadModel {
  axis: SpreadsheetPrintPageBreakAxis;
  index: number;
  label: string;
  removeCommand: {
    kind: "removeManualPageBreak";
    axis: SpreadsheetPrintPageBreakAxis;
    index: number;
  };
}

export interface SpreadsheetPrintPageBreakReadModel {
  rowLimit: number;
  columnLimit: number;
  rowBreaks: SpreadsheetPrintPageBreakItemReadModel[];
  columnBreaks: SpreadsheetPrintPageBreakItemReadModel[];
  insertRowAtActiveCell: {
    enabled: boolean;
    command: { kind: "addManualPageBreak"; axis: "row"; index: number };
  };
  insertColumnAtActiveCell: {
    enabled: boolean;
    command: { kind: "addManualPageBreak"; axis: "column"; index: number };
  };
  clearAll: {
    enabled: boolean;
    command: { kind: "clearManualPageBreaks" };
  };
}

export interface SpreadsheetPrintRepeatTitleAxisReadModel {
  range?: WorksheetPrintTitleRange;
  rangeText: string;
  setFromSelection: {
    enabled: boolean;
    command:
      | { kind: "setRepeatTitleRowsFromSelection" }
      | { kind: "setRepeatTitleColumnsFromSelection" };
  };
  clear: {
    enabled: boolean;
    command:
      | { kind: "clearRepeatTitleRows" }
      | { kind: "clearRepeatTitleColumns" };
  };
}

export interface SpreadsheetPrintRepeatTitlesReadModel {
  rows: SpreadsheetPrintRepeatTitleAxisReadModel;
  columns: SpreadsheetPrintRepeatTitleAxisReadModel;
  clearAll: {
    enabled: boolean;
    command: { kind: "clearRepeatTitles" };
  };
}

export type SpreadsheetPrintHeaderFooterLocation = "header" | "footer";
export type SpreadsheetPrintHeaderFooterAlignment = "left" | "center" | "right";

export interface SpreadsheetPrintHeaderFooterFieldReadModel {
  location: SpreadsheetPrintHeaderFooterLocation;
  alignment: SpreadsheetPrintHeaderFooterAlignment;
  field?: WorksheetHeaderFooterField;
  clear: {
    enabled: boolean;
    command: {
      kind: "clearHeaderFooterField";
      location: SpreadsheetPrintHeaderFooterLocation;
      alignment: SpreadsheetPrintHeaderFooterAlignment;
    };
  };
}

export interface SpreadsheetPrintHeaderFooterReadModel {
  header: Record<
    SpreadsheetPrintHeaderFooterAlignment,
    SpreadsheetPrintHeaderFooterFieldReadModel
  >;
  footer: Record<
    SpreadsheetPrintHeaderFooterAlignment,
    SpreadsheetPrintHeaderFooterFieldReadModel
  >;
  clearAll: {
    enabled: boolean;
    command: { kind: "clearHeaderFooter" };
  };
}

export type SpreadsheetPrintCommand =
  | { kind: "setPrintScope"; scope: SpreadsheetPrintScope }
  | { kind: "setActiveSheetPrintSettings"; settings: Partial<WorksheetPrintSettings> }
  | { kind: "setPrintAreaFromSelection" }
  | { kind: "clearPrintArea" }
  | {
      kind: "addManualPageBreak";
      axis: SpreadsheetPrintPageBreakAxis;
      index: number;
    }
  | {
      kind: "moveManualPageBreak";
      axis: SpreadsheetPrintPageBreakAxis;
      fromIndex: number;
      toIndex: number;
    }
  | {
      kind: "removeManualPageBreak";
      axis: SpreadsheetPrintPageBreakAxis;
      index: number;
    }
  | { kind: "clearManualPageBreaks" }
  | { kind: "setRepeatTitleRowsFromSelection" }
  | { kind: "setRepeatTitleColumnsFromSelection" }
  | { kind: "clearRepeatTitleRows" }
  | { kind: "clearRepeatTitleColumns" }
  | { kind: "clearRepeatTitles" }
  | {
      kind: "setHeaderFooterField";
      location: SpreadsheetPrintHeaderFooterLocation;
      alignment: SpreadsheetPrintHeaderFooterAlignment;
      field: WorksheetHeaderFooterField;
    }
  | {
      kind: "clearHeaderFooterField";
      location: SpreadsheetPrintHeaderFooterLocation;
      alignment: SpreadsheetPrintHeaderFooterAlignment;
    }
  | { kind: "clearHeaderFooter" };

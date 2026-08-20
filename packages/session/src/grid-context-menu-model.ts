import { normalizeBounds, type RectBounds } from "@msheet/core/bounds";
import type {
  CellValue,
  SelectionState,
} from "@msheet/core/types";
import type {
  SpreadsheetFillDirectionReadModel,
  SpreadsheetFillSelectionCommand,
} from "./fill-session";
import type {
  SpreadsheetCellShiftReadModel,
  SpreadsheetStructuralCommand,
} from "./structural-session";
import type {
  SpreadsheetClipboard,
  SpreadsheetClipboardInsertShift,
  SpreadsheetPasteSpecialMode,
} from "./clipboard";
import type { SpreadsheetTrimWhitespaceCommand } from "./trim-whitespace-session";
import type {
  SpreadsheetHyperlinkAuthoringReadModel,
  SpreadsheetHyperlinkCommand,
} from "./hyperlink-session";

export type GridContextMenuKind = "cell" | "row" | "column";

export type GridContextMenuCommand =
  | SpreadsheetFillSelectionCommand
  | SpreadsheetTrimWhitespaceCommand
  | Extract<SpreadsheetHyperlinkCommand, { kind: "activateHyperlink" | "removeHyperlink" }>
  | Extract<SpreadsheetStructuralCommand, { kind: "deleteCells" | "insertCells" }>
  | { kind: "clearAll" }
  | { kind: "clearContent" }
  | { kind: "clearFilter" }
  | { kind: "clearFormatting" }
  | { kind: "copy" }
  | { kind: "createFilter" }
  | { kind: "cut" }
  | { kind: "deleteColumns" }
  | { kind: "deleteRows" }
  | { kind: "deleteTableColumns" }
  | { kind: "deleteTableRows" }
  | { kind: "filterByCellValue" }
  | { kind: "hideColumns" }
  | { kind: "hideRows" }
  | { kind: "groupColumns" }
  | { kind: "groupRows" }
  | { kind: "editHyperlink" }
  | {
      kind: "selectPivotTableRegion";
      pivotTableId: string;
      target: "report" | "labels" | "values";
    }
  | {
      kind: "showPivotTableDetails";
      pivotTableId: string;
      sheetId: string;
      row: number;
      col: number;
    }
  | {
      kind: "groupPivotTableItems";
      pivotTableId: string;
      fieldId: string;
      groupId: string;
      name: string;
      items: readonly CellValue[];
    }
  | { kind: "insertClipboardCells"; shift: SpreadsheetClipboardInsertShift }
  | { kind: "insertColumnsLeft" }
  | { kind: "insertColumnsRight" }
  | { kind: "insertRowsAbove" }
  | { kind: "insertRowsBelow" }
  | { kind: "insertTableColumnsLeft" }
  | { kind: "insertTableColumnsRight" }
  | { kind: "insertTableRowsAbove" }
  | { kind: "insertTableRowsBelow" }
  | { kind: "paste" }
  | { kind: "pasteSpecial"; mode: SpreadsheetPasteSpecialMode }
  | {
      kind: "ungroupPivotTableItems";
      pivotTableId: string;
      fieldId: string;
      groupIds: readonly string[];
    }
  | { kind: "showHiddenColumns" }
  | { kind: "showHiddenRows" }
  | { kind: "ungroupColumns" }
  | { kind: "ungroupRows" };

interface GridContextMenuCommandModel {
  clearAll: GridContextMenuCommand;
  clearContent: GridContextMenuCommand;
  clearFilter: GridContextMenuCommand;
  clearFormatting: GridContextMenuCommand;
  copy: GridContextMenuCommand;
  createFilter: GridContextMenuCommand;
  createPasteSpecialCommand: (mode: SpreadsheetPasteSpecialMode) => GridContextMenuCommand;
  cut: GridContextMenuCommand;
  deleteCellsLeft: GridContextMenuCommand;
  deleteCellsUp: GridContextMenuCommand;
  deleteColumns: GridContextMenuCommand;
  deleteRows: GridContextMenuCommand;
  deleteTableColumns: GridContextMenuCommand;
  deleteTableRows: GridContextMenuCommand;
  filterByCellValue: GridContextMenuCommand;
  hideColumns: GridContextMenuCommand;
  hideRows: GridContextMenuCommand;
  groupColumns: GridContextMenuCommand;
  groupRows: GridContextMenuCommand;
  insertClipboardCells: GridContextMenuCommand;
  insertCellsDown: GridContextMenuCommand;
  insertCellsRight: GridContextMenuCommand;
  insertColumnsLeft: GridContextMenuCommand;
  insertColumnsRight: GridContextMenuCommand;
  insertRowsAbove: GridContextMenuCommand;
  insertRowsBelow: GridContextMenuCommand;
  insertTableColumnsLeft: GridContextMenuCommand;
  insertTableColumnsRight: GridContextMenuCommand;
  insertTableRowsAbove: GridContextMenuCommand;
  insertTableRowsBelow: GridContextMenuCommand;
  paste: GridContextMenuCommand;
  pasteSpecialModes: readonly SpreadsheetPasteSpecialMode[];
  showHiddenColumns: GridContextMenuCommand;
  showHiddenRows: GridContextMenuCommand;
  ungroupColumns: GridContextMenuCommand;
  ungroupRows: GridContextMenuCommand;
}

export type GridContextMenuCommandItemKind =
  | "clearAll"
  | "clearContent"
  | "clearFormatting"
  | "clearFilter"
  | "copy"
  | "createFilter"
  | "cut"
  | "deleteCellsLeft"
  | "deleteCellsUp"
  | "deleteColumns"
  | "deleteRows"
  | "deleteTableColumns"
  | "deleteTableRows"
  | "filterByCellValue"
  | "fillDown"
  | "fillUp"
  | "fillLeft"
  | "fillRight"
  | "hideColumns"
  | "hideRows"
  | "groupColumns"
  | "groupRows"
  | "editHyperlink"
  | "activateHyperlink"
  | "removeHyperlink"
  | "groupPivotTableItems"
  | "insertClipboardCells"
  | "insertCellsDown"
  | "insertCellsRight"
  | "insertColumnsLeft"
  | "insertColumnsRight"
  | "insertRowsAbove"
  | "insertRowsBelow"
  | "insertTableColumnsLeft"
  | "insertTableColumnsRight"
  | "insertTableRowsAbove"
  | "insertTableRowsBelow"
  | "paste"
  | "selectPivotTableLabels"
  | "selectPivotTableReport"
  | "selectPivotTableValues"
  | "showPivotTableDetails"
  | "trimWhitespace"
  | "ungroupPivotTableItems"
  | "showHiddenColumns"
  | "showHiddenRows"
  | "ungroupColumns"
  | "ungroupRows";

export interface GridContextMenuCommandItem {
  kind: GridContextMenuCommandItemKind;
  command: GridContextMenuCommand;
  enabled: boolean;
}

export interface GridContextMenuPasteSpecialModeItem {
  kind: "pasteSpecialMode";
  mode: SpreadsheetPasteSpecialMode;
  command: GridContextMenuCommand;
  enabled: boolean;
}

export interface GridContextMenuPasteSpecialItem {
  kind: "pasteSpecial";
  enabled: boolean;
  items: readonly GridContextMenuPasteSpecialModeItem[];
}

export interface GridContextMenuTableStructuralItem {
  kind: "tableStructural";
  columnItems: readonly GridContextMenuCommandItem[];
  rowItems: readonly GridContextMenuCommandItem[];
}

export interface GridContextMenuRemoveDuplicatesItem {
  kind: "removeDuplicates";
  enabled: boolean;
}

export interface GridContextMenuPivotSelectionItem {
  kind: "pivotSelection";
  items: readonly GridContextMenuCommandItem[];
}

export type GridContextMenuItem =
  | GridContextMenuCommandItem
  | GridContextMenuPasteSpecialItem
  | GridContextMenuPivotSelectionItem
  | GridContextMenuRemoveDuplicatesItem
  | GridContextMenuTableStructuralItem;

export type GridContextMenuSectionKind =
  | "clipboard"
  | "hyperlink"
  | "cellStructural"
  | "clear"
  | "dataCleanup"
  | "filter"
  | "fill"
  | "pivot"
  | "rowVisibility"
  | "columnVisibility"
  | "rowOutline"
  | "columnOutline"
  | "rowStructural"
  | "columnStructural";

export interface GridContextMenuSection {
  kind: GridContextMenuSectionKind;
  items: readonly GridContextMenuItem[];
}

interface GridContextMenuSectionVisibility {
  showColumnActions: boolean;
  showColumnVisibilityActions: boolean;
  showFilterActions: boolean;
  showRowActions: boolean;
  showRowVisibilityActions: boolean;
  showStructuralActions: boolean;
}

export interface GridContextMenuModel {
  clipboardMode: "copy" | "cut" | null;
  dispatchCommand: (command: GridContextMenuCommand) => boolean;
  sections: readonly GridContextMenuSection[];
}

export interface GridContextMenuModelInput {
  canGroupColumns?: boolean;
  canGroupRows?: boolean;
  canClearFilter: boolean;
  canEditTableColumns: boolean;
  canCreateFilter: boolean;
  canRemoveDuplicates?: boolean;
  canTrimWhitespace?: boolean;
  canEditTableRows: boolean;
  canFilterByCellValue: boolean;
  canUngroupColumns?: boolean;
  canUngroupRows?: boolean;
  clipboard: SpreadsheetClipboard | null;
  clipboardMode: "copy" | "cut" | null;
  cellShifts?: SpreadsheetCellShiftReadModel;
  cols: number;
  dispatchCommand?: (command: GridContextMenuCommand) => boolean;
  fillDirections?: readonly SpreadsheetFillDirectionReadModel[];
  hiddenColumns: Record<number, boolean>;
  hiddenRows: Record<number, boolean>;
  manuallyHiddenColumns?: Record<number, boolean>;
  manuallyHiddenRows?: Record<number, boolean>;
  kind: GridContextMenuKind;
  hyperlink?: SpreadsheetHyperlinkAuthoringReadModel;
  pivotGroupCommand?: Extract<
    GridContextMenuCommand,
    { kind: "groupPivotTableItems" }
  >;
  pivotShowDetailsCommand?: Extract<
    GridContextMenuCommand,
    { kind: "showPivotTableDetails" }
  >;
  pivotSelectionCommands?: readonly Extract<
    GridContextMenuCommand,
    { kind: "selectPivotTableRegion" }
  >[];
  pivotUngroupCommand?: Extract<
    GridContextMenuCommand,
    { kind: "ungroupPivotTableItems" }
  >;
  rows: number;
  selection: SelectionState;
  trimWhitespaceCommand?: SpreadsheetTrimWhitespaceCommand;
}

function getWholeRowSelectionBounds(
  selection: SelectionState,
  cols: number,
): RectBounds | null {
  if (selection.ranges.length !== 1) return null;

  const bounds = normalizeBounds(selection.ranges[0]);
  return bounds.topLeft.col === 0 && bounds.bottomRight.col === cols - 1
    ? bounds
    : null;
}

function getWholeColumnSelectionBounds(
  selection: SelectionState,
  rows: number,
): RectBounds | null {
  if (selection.ranges.length !== 1) return null;

  const bounds = normalizeBounds(selection.ranges[0]);
  return bounds.topLeft.row === 0 && bounds.bottomRight.row === rows - 1
    ? bounds
    : null;
}

function countVisibleAxisEntries(
  hiddenMap: Record<number, boolean>,
  start: number,
  end: number,
): number {
  let visible = 0;
  for (let index = start; index <= end; index += 1) {
    if (!hiddenMap[index]) {
      visible += 1;
    }
  }
  return visible;
}

function canHideAxisSelection(
  hiddenMap: Record<number, boolean>,
  start: number,
  end: number,
  total: number,
): boolean {
  const visibleInSelection = countVisibleAxisEntries(hiddenMap, start, end);
  const visibleTotal = total - Object.keys(hiddenMap).length;
  return visibleInSelection > 0 && visibleTotal - visibleInSelection > 0;
}

function hasAdjacentHiddenAxisEntries(
  hiddenMap: Record<number, boolean>,
  start: number,
  end: number,
  total: number,
): boolean {
  return (start > 0 && !!hiddenMap[start - 1]) || (end < total - 1 && !!hiddenMap[end + 1]);
}

function getPasteSpecialModes(kind: GridContextMenuKind): readonly SpreadsheetPasteSpecialMode[] {
  return kind === "row"
    ? ["values", "formats", "formula", "validation"]
    : ["values", "formats", "formula", "validation", "column-width"];
}

function getInsertClipboardCellsShift(kind: GridContextMenuKind): SpreadsheetClipboardInsertShift {
  return kind === "column" ? "right" : "down";
}

function createGridContextMenuCommandModel(
  kind: GridContextMenuKind,
): GridContextMenuCommandModel {
  return {
    clearAll: { kind: "clearAll" },
    clearContent: { kind: "clearContent" },
    clearFilter: { kind: "clearFilter" },
    clearFormatting: { kind: "clearFormatting" },
    copy: { kind: "copy" },
    createFilter: { kind: "createFilter" },
    createPasteSpecialCommand: (mode) => ({ kind: "pasteSpecial", mode }),
    cut: { kind: "cut" },
    deleteCellsLeft: { kind: "deleteCells", shift: "left" },
    deleteCellsUp: { kind: "deleteCells", shift: "up" },
    deleteColumns: { kind: "deleteColumns" },
    deleteRows: { kind: "deleteRows" },
    deleteTableColumns: { kind: "deleteTableColumns" },
    deleteTableRows: { kind: "deleteTableRows" },
    filterByCellValue: { kind: "filterByCellValue" },
    hideColumns: { kind: "hideColumns" },
    hideRows: { kind: "hideRows" },
    groupColumns: { kind: "groupColumns" },
    groupRows: { kind: "groupRows" },
    insertClipboardCells: {
      kind: "insertClipboardCells",
      shift: getInsertClipboardCellsShift(kind),
    },
    insertCellsDown: { kind: "insertCells", shift: "down" },
    insertCellsRight: { kind: "insertCells", shift: "right" },
    insertColumnsLeft: { kind: "insertColumnsLeft" },
    insertColumnsRight: { kind: "insertColumnsRight" },
    insertRowsAbove: { kind: "insertRowsAbove" },
    insertRowsBelow: { kind: "insertRowsBelow" },
    insertTableColumnsLeft: { kind: "insertTableColumnsLeft" },
    insertTableColumnsRight: { kind: "insertTableColumnsRight" },
    insertTableRowsAbove: { kind: "insertTableRowsAbove" },
    insertTableRowsBelow: { kind: "insertTableRowsBelow" },
    paste: { kind: "paste" },
    pasteSpecialModes: getPasteSpecialModes(kind),
    showHiddenColumns: { kind: "showHiddenColumns" },
    showHiddenRows: { kind: "showHiddenRows" },
    ungroupColumns: { kind: "ungroupColumns" },
    ungroupRows: { kind: "ungroupRows" },
  };
}

function createGridContextMenuSectionVisibility({
  canClearFilter,
  canCreateFilter,
  canFilterByCellValue,
  canHideColumns,
  canHideRows,
  canShowHiddenColumns,
  canShowHiddenRows,
  kind,
}: {
  canClearFilter: boolean;
  canCreateFilter: boolean;
  canFilterByCellValue: boolean;
  canHideColumns: boolean;
  canHideRows: boolean;
  canShowHiddenColumns: boolean;
  canShowHiddenRows: boolean;
  kind: GridContextMenuKind;
}): GridContextMenuSectionVisibility {
  const showRowActions = kind !== "column";
  const showColumnActions = kind !== "row";

  return {
    showColumnActions,
    showColumnVisibilityActions: kind === "column" && (canHideColumns || canShowHiddenColumns),
    showFilterActions: kind === "cell" && (
      canCreateFilter || canFilterByCellValue || canClearFilter
    ),
    showRowActions,
    showRowVisibilityActions: kind === "row" && (canHideRows || canShowHiddenRows),
    showStructuralActions: showRowActions || showColumnActions,
  };
}

function createCommandItem(
  kind: GridContextMenuCommandItemKind,
  command: GridContextMenuCommand,
  enabled = true,
): GridContextMenuCommandItem {
  return {
    kind,
    command,
    enabled,
  };
}

function createPasteSpecialItem(
  commands: GridContextMenuCommandModel,
  enabled: boolean,
): GridContextMenuPasteSpecialItem {
  return {
    kind: "pasteSpecial",
    enabled,
    items: commands.pasteSpecialModes.map((mode) => ({
      kind: "pasteSpecialMode",
      mode,
      command: commands.createPasteSpecialCommand(mode),
      enabled,
    })),
  };
}

function createTableStructuralItem({
  canEditTableColumns,
  canEditTableRows,
  commands,
}: {
  canEditTableColumns: boolean;
  canEditTableRows: boolean;
  commands: GridContextMenuCommandModel;
}): GridContextMenuTableStructuralItem | null {
  const rowItems = canEditTableRows
    ? [
        createCommandItem("insertTableRowsAbove", commands.insertTableRowsAbove),
        createCommandItem("insertTableRowsBelow", commands.insertTableRowsBelow),
        createCommandItem("deleteTableRows", commands.deleteTableRows),
      ]
    : [];
  const columnItems = canEditTableColumns
    ? [
        createCommandItem("insertTableColumnsLeft", commands.insertTableColumnsLeft),
        createCommandItem("insertTableColumnsRight", commands.insertTableColumnsRight),
        createCommandItem("deleteTableColumns", commands.deleteTableColumns),
      ]
    : [];

  return rowItems.length > 0 || columnItems.length > 0
    ? {
        kind: "tableStructural",
        columnItems,
        rowItems,
      }
    : null;
}

interface GridContextMenuSectionsInput {
  canClearFilter: boolean;
  canCreateFilter: boolean;
  canEditTableColumns: boolean;
  canEditTableRows: boolean;
  canFilterByCellValue: boolean;
  canGroupColumns: boolean;
  canGroupRows: boolean;
  canHideColumns: boolean;
  canHideRows: boolean;
  canInsertClipboardCells: boolean;
  canPasteSpecial: boolean;
  canRemoveDuplicates: boolean;
  canTrimWhitespace: boolean;
  canShowHiddenColumns: boolean;
  canShowHiddenRows: boolean;
  canStructuralEdit: boolean;
  canUngroupColumns: boolean;
  canUngroupRows: boolean;
  cellShifts?: SpreadsheetCellShiftReadModel;
  commands: GridContextMenuCommandModel;
  fillDirections: readonly SpreadsheetFillDirectionReadModel[];
  kind: GridContextMenuKind;
  hyperlink?: SpreadsheetHyperlinkAuthoringReadModel;
  pivotGroupCommand?: Extract<
    GridContextMenuCommand,
    { kind: "groupPivotTableItems" }
  >;
  pivotShowDetailsCommand?: Extract<
    GridContextMenuCommand,
    { kind: "showPivotTableDetails" }
  >;
  pivotSelectionCommands?: readonly Extract<
    GridContextMenuCommand,
    { kind: "selectPivotTableRegion" }
  >[];
  pivotUngroupCommand?: Extract<
    GridContextMenuCommand,
    { kind: "ungroupPivotTableItems" }
  >;
  trimWhitespaceCommand?: SpreadsheetTrimWhitespaceCommand;
  visibility: GridContextMenuSectionVisibility;
}

function createGridContextMenuSections({
  canClearFilter,
  canCreateFilter,
  canEditTableColumns,
  canEditTableRows,
  canFilterByCellValue,
  canGroupColumns,
  canGroupRows,
  canHideColumns,
  canHideRows,
  canInsertClipboardCells,
  canPasteSpecial,
  canRemoveDuplicates,
  canTrimWhitespace,
  canShowHiddenColumns,
  canShowHiddenRows,
  canStructuralEdit,
  canUngroupColumns,
  canUngroupRows,
  cellShifts,
  commands,
  fillDirections,
  kind,
  hyperlink,
  pivotGroupCommand,
  pivotShowDetailsCommand,
  pivotSelectionCommands,
  pivotUngroupCommand,
  trimWhitespaceCommand,
  visibility,
}: GridContextMenuSectionsInput): readonly GridContextMenuSection[] {
  const sections: GridContextMenuSection[] = [
    {
      kind: "clipboard",
      items: [
        createCommandItem("cut", commands.cut),
        createCommandItem("copy", commands.copy),
        createCommandItem("paste", commands.paste),
        createCommandItem(
          "insertClipboardCells",
          commands.insertClipboardCells,
          canInsertClipboardCells,
        ),
        createPasteSpecialItem(commands, canPasteSpecial),
      ],
    },
    {
      kind: "clear",
      items: [
        createCommandItem("clearContent", commands.clearContent),
        createCommandItem("clearFormatting", commands.clearFormatting),
        createCommandItem("clearAll", commands.clearAll),
      ],
    },
  ];

  if (kind === "cell" && hyperlink) {
    sections.push({
      kind: "hyperlink",
      items: [
        createCommandItem(
          "editHyperlink",
          { kind: "editHyperlink" },
          hyperlink.errorCode !== "editing",
        ),
        ...(hyperlink.activateCommand
          ? [createCommandItem("activateHyperlink", hyperlink.activateCommand)]
          : []),
        ...(hyperlink.removeCommand
          ? [createCommandItem("removeHyperlink", hyperlink.removeCommand)]
          : []),
      ],
    });
  }

  if (kind === "cell" && fillDirections.length > 0) {
    sections.push({
      kind: "fill",
      items: fillDirections.map((option) => createCommandItem(
        option.direction === "down"
          ? "fillDown"
          : option.direction === "up"
            ? "fillUp"
            : option.direction === "left"
              ? "fillLeft"
              : "fillRight",
        option.command,
        option.enabled,
      )),
    });
  }

  if (kind === "cell") {
    sections.push({
      kind: "dataCleanup",
      items: [
        { kind: "removeDuplicates", enabled: canRemoveDuplicates },
        ...(trimWhitespaceCommand
          ? [createCommandItem(
              "trimWhitespace",
              trimWhitespaceCommand,
              canTrimWhitespace,
            )]
          : []),
      ],
    });
  }

  if (kind === "cell" && cellShifts) {
    const optionEnabled = (kind: "deleteCells" | "insertCells", shift: string) => (
      (kind === "insertCells" ? cellShifts.insertOptions : cellShifts.deleteOptions)
        .find((option) => option.shift === shift)?.enabled ?? false
    );
    sections.push({
      kind: "cellStructural",
      items: [
        createCommandItem(
          "insertCellsDown",
          commands.insertCellsDown,
          optionEnabled("insertCells", "down"),
        ),
        createCommandItem(
          "insertCellsRight",
          commands.insertCellsRight,
          optionEnabled("insertCells", "right"),
        ),
        createCommandItem(
          "deleteCellsUp",
          commands.deleteCellsUp,
          optionEnabled("deleteCells", "up"),
        ),
        createCommandItem(
          "deleteCellsLeft",
          commands.deleteCellsLeft,
          optionEnabled("deleteCells", "left"),
        ),
      ],
    });
  }

  if (
    pivotShowDetailsCommand
    || pivotGroupCommand
    || pivotUngroupCommand
    || pivotSelectionCommands?.length
  ) {
    sections.push({
      kind: "pivot",
      items: [
        ...(pivotShowDetailsCommand
          ? [createCommandItem(
              "showPivotTableDetails",
              pivotShowDetailsCommand,
            )]
          : []),
        ...(pivotGroupCommand
          ? [createCommandItem(
              "groupPivotTableItems",
              pivotGroupCommand,
            )]
          : []),
        ...(pivotUngroupCommand
          ? [createCommandItem(
              "ungroupPivotTableItems",
              pivotUngroupCommand,
            )]
          : []),
        ...(pivotSelectionCommands?.length
          ? [{
              kind: "pivotSelection" as const,
              items: pivotSelectionCommands.map((command) => createCommandItem(
                command.target === "report"
                  ? "selectPivotTableReport"
                  : command.target === "labels"
                    ? "selectPivotTableLabels"
                    : "selectPivotTableValues",
                command,
              )),
            }]
          : []),
      ],
    });
  }

  if (visibility.showFilterActions) {
    sections.push({
      kind: "filter",
      items: [
        ...(canCreateFilter
          ? [createCommandItem("createFilter", commands.createFilter)]
          : []),
        ...(canFilterByCellValue
          ? [createCommandItem("filterByCellValue", commands.filterByCellValue)]
          : []),
        ...(canClearFilter
          ? [createCommandItem("clearFilter", commands.clearFilter)]
          : []),
      ],
    });
  }

  if (visibility.showRowVisibilityActions) {
    sections.push({
      kind: "rowVisibility",
      items: [
        ...(canHideRows
          ? [createCommandItem("hideRows", commands.hideRows)]
          : []),
        ...(canShowHiddenRows
          ? [createCommandItem("showHiddenRows", commands.showHiddenRows)]
          : []),
      ],
    });
  }

  if (visibility.showColumnVisibilityActions) {
    sections.push({
      kind: "columnVisibility",
      items: [
        ...(canHideColumns
          ? [createCommandItem("hideColumns", commands.hideColumns)]
          : []),
        ...(canShowHiddenColumns
          ? [createCommandItem("showHiddenColumns", commands.showHiddenColumns)]
          : []),
      ],
    });
  }

  if (kind === "row") {
    sections.push({
      kind: "rowOutline",
      items: [
        createCommandItem("groupRows", commands.groupRows, canGroupRows),
        createCommandItem("ungroupRows", commands.ungroupRows, canUngroupRows),
      ],
    });
  }

  if (kind === "column") {
    sections.push({
      kind: "columnOutline",
      items: [
        createCommandItem("groupColumns", commands.groupColumns, canGroupColumns),
        createCommandItem("ungroupColumns", commands.ungroupColumns, canUngroupColumns),
      ],
    });
  }

  if (visibility.showRowActions) {
    const tableItem = createTableStructuralItem({
      canEditTableColumns,
      canEditTableRows,
      commands,
    });

    sections.push({
      kind: "rowStructural",
      items: [
        ...(tableItem ? [tableItem] : []),
        createCommandItem("insertRowsAbove", commands.insertRowsAbove, canStructuralEdit),
        createCommandItem("insertRowsBelow", commands.insertRowsBelow, canStructuralEdit),
        createCommandItem("deleteRows", commands.deleteRows, canStructuralEdit),
      ],
    });
  }

  if (visibility.showColumnActions) {
    const tableItem = createTableStructuralItem({
      canEditTableColumns: visibility.showRowActions ? false : canEditTableColumns,
      canEditTableRows: false,
      commands,
    });

    sections.push({
      kind: "columnStructural",
      items: [
        ...(tableItem ? [tableItem] : []),
        createCommandItem("insertColumnsLeft", commands.insertColumnsLeft, canStructuralEdit),
        createCommandItem("insertColumnsRight", commands.insertColumnsRight, canStructuralEdit),
        createCommandItem("deleteColumns", commands.deleteColumns, canStructuralEdit),
      ],
    });
  }

  return sections;
}

export function createGridContextMenuModel({
  canGroupColumns = false,
  canGroupRows = false,
  canClearFilter,
  canEditTableColumns,
  canCreateFilter,
  canRemoveDuplicates = false,
  canTrimWhitespace = false,
  canEditTableRows,
  canFilterByCellValue,
  canUngroupColumns = false,
  canUngroupRows = false,
  cellShifts,
  clipboard,
  clipboardMode,
  cols,
  dispatchCommand = () => false,
  fillDirections = [],
  hiddenColumns,
  hiddenRows,
  manuallyHiddenColumns = hiddenColumns,
  manuallyHiddenRows = hiddenRows,
  kind,
  hyperlink,
  pivotGroupCommand,
  pivotShowDetailsCommand,
  pivotSelectionCommands,
  pivotUngroupCommand,
  rows,
  selection,
  trimWhitespaceCommand,
}: GridContextMenuModelInput): GridContextMenuModel {
  const rowSelectionBounds = getWholeRowSelectionBounds(selection, cols);
  const columnSelectionBounds = getWholeColumnSelectionBounds(selection, rows);
  const canHideColumns = columnSelectionBounds
    ? canHideAxisSelection(
        hiddenColumns,
        columnSelectionBounds.topLeft.col,
        columnSelectionBounds.bottomRight.col,
        cols,
      )
    : false;
  const canHideRows = rowSelectionBounds
    ? canHideAxisSelection(
        hiddenRows,
        rowSelectionBounds.topLeft.row,
        rowSelectionBounds.bottomRight.row,
        rows,
      )
    : false;
  const canShowHiddenColumns = columnSelectionBounds
    ? hasAdjacentHiddenAxisEntries(
        manuallyHiddenColumns,
        columnSelectionBounds.topLeft.col,
        columnSelectionBounds.bottomRight.col,
        cols,
      )
    : false;
  const canShowHiddenRows = rowSelectionBounds
    ? hasAdjacentHiddenAxisEntries(
        manuallyHiddenRows,
        rowSelectionBounds.topLeft.row,
        rowSelectionBounds.bottomRight.row,
        rows,
      )
    : false;
  const canInsertClipboardCells = !!clipboard && !!clipboardMode;
  const canPasteSpecial = !!clipboard && !!clipboardMode;
  const canStructuralEdit = selection.ranges.length === 1;
  const commands = createGridContextMenuCommandModel(kind);
  const visibility = createGridContextMenuSectionVisibility({
    canClearFilter,
    canCreateFilter,
    canFilterByCellValue,
    canHideColumns,
    canHideRows,
    canShowHiddenColumns,
    canShowHiddenRows,
    kind,
  });

  return {
    clipboardMode,
    dispatchCommand,
    sections: createGridContextMenuSections({
      canClearFilter,
      canCreateFilter,
      canEditTableColumns,
      canEditTableRows,
      canFilterByCellValue,
      canGroupColumns,
      canGroupRows,
      canHideColumns,
      canHideRows,
      canInsertClipboardCells,
      canPasteSpecial,
      canRemoveDuplicates,
      canTrimWhitespace,
      canShowHiddenColumns,
      canShowHiddenRows,
      canStructuralEdit,
      canUngroupColumns,
      canUngroupRows,
      cellShifts,
      commands,
      fillDirections,
      kind,
      hyperlink,
      pivotGroupCommand,
      pivotShowDetailsCommand,
      pivotSelectionCommands,
      pivotUngroupCommand,
      trimWhitespaceCommand,
      visibility,
    }),
  };
}

import type {
  GridContextMenuCommand,
  SpreadsheetPrintCommand,
  SpreadsheetFormulaSuggestionCommand,
  SpreadsheetFillCommand,
  SpreadsheetFormatPainterCommand,
  SpreadsheetToolbarCommand,
  SpreadsheetStructuralCommand,
  SpreadsheetTextToColumnsCommand,
} from "./spreadsheet-ui-session";

export type SpreadsheetSemanticCommand =
  | GridContextMenuCommand
  | SpreadsheetFillCommand
  | SpreadsheetFormatPainterCommand
  | SpreadsheetFormulaSuggestionCommand
  | SpreadsheetPrintCommand
  | SpreadsheetStructuralCommand
  | SpreadsheetTextToColumnsCommand
  | SpreadsheetToolbarCommand;

function toKebabCase(value: string): string {
  return value.replace(/([a-z0-9])([A-Z])/g, "$1-$2").toLowerCase();
}

/**
 * Stable identity for semantic commands shared by menus, toolbar controls,
 * shortcuts, the command finder, and context menus.
 */
export function getSpreadsheetSemanticCommandId(
  command: SpreadsheetSemanticCommand,
): string {
  switch (command.kind) {
    case "clearRangeFilters":
    case "clearFilter":
      return "clear-filter";
    case "createRangeFilterFromSelection":
    case "createFilter":
      return "create-filter";
    case "mergeSelection":
      return `merge-${command.mode}`;
    case "splitSelection":
      return "split-cells";
    case "pasteSpecial":
      return "options" in command
        ? `paste-special-${command.options.mode}-${command.options.operation}-${
            command.options.skipBlanks ? "skip-blanks" : "include-blanks"
          }-${command.options.transpose ? "transpose" : "normal"}`
        : `paste-special-${command.mode}`;
    case "freezePanesAtActiveCell":
      return "view-freeze-panes";
    case "freezeTopRow":
      return "view-freeze-top-row";
    case "freezeFirstColumn":
      return "view-freeze-first-column";
    case "unfreezePanes":
      return "view-unfreeze";
    case "setWorksheetGridlines":
      return "view-gridlines";
    case "setHorizontalAlign":
      return `align-${command.align}`;
    case "setVerticalAlign":
      return `align-${command.verticalAlign}`;
    case "setWrapStyle":
      return `wrap-${command.wrapStyle}`;
    case "startFormulaSuggestion":
      return `formula-suggestion-${command.function}`;
    case "fillSelection":
      return `fill-${command.direction}`;
    case "captureFormatPainter":
      return "format-painter";
    case "fillSeries":
      return "fill-series";
    case "insertCells":
      return `insert-cells-shift-${command.shift}`;
    case "deleteCells":
      return `delete-cells-shift-${command.shift}`;
    case "textToColumns":
      return "text-to-columns";
    case "toggleTextStyle":
      return `format-${command.style}`;
    case "applyBorderPreset":
      return `border-${command.preset}`;
    case "stepDisplayFormatDecimalPlaces":
      return command.delta > 0 ? "increase-decimal-places" : "decrease-decimal-places";
    case "setTableStyleOption":
      return `table-style-${toKebabCase(command.option)}`;
    case "addManualPageBreak":
      return `add-${command.axis}-page-break`;
    case "moveManualPageBreak":
      return `move-${command.axis}-page-break`;
    case "removeManualPageBreak":
      return `remove-${command.axis}-page-break`;
    case "clearManualPageBreaks":
      return "clear-page-breaks";
    case "setRepeatTitleRowsFromSelection":
      return "set-repeat-title-rows";
    case "setRepeatTitleColumnsFromSelection":
      return "set-repeat-title-columns";
    case "clearRepeatTitleRows":
      return "clear-repeat-title-rows";
    case "clearRepeatTitleColumns":
      return "clear-repeat-title-columns";
    case "clearRepeatTitles":
      return "clear-repeat-titles";
    case "setHeaderFooterField":
      return `set-${command.location}-${command.alignment}-field`;
    case "clearHeaderFooterField":
      return `clear-${command.location}-${command.alignment}-field`;
    case "clearHeaderFooter":
      return "clear-headers-footers";
    case "selectPivotTableRegion":
      return `select-pivot-${command.target}`;
    default:
      return toKebabCase(command.kind);
  }
}

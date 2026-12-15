import {getWorkbookFilterReapplyReadModel} from "./workbook-filter-reapply";
import {getWorkbookColorThemeReadModel} from "./workbook-color-theme";
import {getWorkbookProtectionReadModel} from "./workbook-protection";
import {getWorkbookNoteReadModel} from "./workbook-note";
import {getWorkbookFormatPainterReadModel} from "./workbook-format-painter";
import {getWorkbookFormulaSuggestionsReadModel, type WorkbookFormulaSuggestionFunction} from "./workbook-formula-suggestions";
import {getWorkbookStructuralReadModel} from "./workbook-splice-selection";
import {getWorkbookCellShiftReadModel} from "./workbook-cell-shift-selection";
import {ownData, type Immutable} from "@msheet/core/owned-data";
import type {WorkbookSessionCommand, WorkbookSessionSnapshot} from "./workbook-session";
import {getWorkbookToolbarFormattingReadModel} from "./workbook-toolbar-formatting";
import {getWorkbookToolbarClearReadModel} from "./workbook-toolbar-clear";
import {getWorkbookToolbarFillReadModel} from "./workbook-toolbar-fill";
import {getWorkbookToolbarMergeReadModel} from "./workbook-toolbar-merges";
import {getWorkbookToolbarSheetViewReadModel} from "./workbook-toolbar-sheet-view";
import {getWorkbookToolbarFilterReadModel} from "./workbook-toolbar-filter";
import {getWorkbookTrimWhitespaceReadModel} from "./workbook-trim-whitespace";
import {getWorkbookPrintControlsReadModel} from "./workbook-print-controls";
import {createWorkbookPrintSettingsCommand} from "./workbook-print-settings";
import {getDisplayFormatMenuSections} from "./display-format-menu";
import {getWorkbookPasteSpecialReadModel} from "./workbook-paste-special";
import {getWorkbookHyperlinkReadModel, getWorkbookHyperlinkDestination} from "./workbook-hyperlink";

export type WorkbookCatalogCommand = Extract<WorkbookSessionCommand, {kind:
  | "session.formatSelection" | "session.toggleTextStyle" | "session.stepDecimalPlaces"
  | "session.clearSelection" | "session.fillSelection" | "session.spliceSelection" | "session.shiftSelectionCells"
  | "session.setSelectedAxisVisibility" | "session.groupSelection"
  | "filter.reapply" | "cells.merge" | "cells.unmerge" | "session.confirmMerge" | "sheet.setFreeze" | "sheet.setGridlines"
  | "session.editProtection" | "session.editNote" | "session.trimWhitespace" | "session.editPrintSettings" | "session.pasteSpecial" | "session.editHyperlink"
}> | NonNullable<ReturnType<typeof getWorkbookToolbarFilterReadModel>["primary"]["command"]>;

/** Host dispatch uses session history methods and existing clipboard/hyperlink bridges. */
export type WorkbookCatalogOperation = {readonly kind: "editColorTheme"} | {readonly kind: "formatPainter"}
  | {readonly kind: "formulaSuggestion"; readonly function: WorkbookFormulaSuggestionFunction}
  | {readonly kind: "history"; readonly direction: "undo" | "redo"}
  | {readonly kind: "clipboard"; readonly mode: "copy" | "cut" | "paste"}
  | {readonly kind: "openHyperlink"; readonly destination: Extract<ReturnType<typeof getWorkbookHyperlinkDestination>, {ok: true}>};

export type WorkbookCommandCatalogItem = {
  readonly id: string;
  readonly category: "edit" | "format" | "view" | "file" | "data" | "insert";
  readonly enabled: boolean;
  /** Why the item is disabled, where its read model says (workbook color themes, Paste Special, filters, fill). */
  readonly disabledReason?: ReturnType<typeof getWorkbookFilterReapplyReadModel>["disabledReason"]
    | ReturnType<typeof getWorkbookColorThemeReadModel>["disabledReason"]
    | ReturnType<typeof getWorkbookPasteSpecialReadModel>["disabledReason"]
    | ReturnType<typeof getWorkbookToolbarFilterReadModel>["primary"]["disabledReason"]
    | ReturnType<typeof getWorkbookToolbarFillReadModel>["directions"][number]["disabledReason"];
  readonly active?: boolean;
  /** The ordinary command rejects covered content. Dispatch this only after confirmation. */
  readonly confirmationCommand?: Immutable<WorkbookCatalogCommand> | null;
} & ({readonly command: Immutable<WorkbookCatalogCommand> | null; readonly operation?: never}
  | {readonly command: null; readonly operation: Immutable<WorkbookCatalogOperation>});
const FONT_SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48, 72] as const;

/** Hosts supply localized labels, dialog entries, and dispatch operation requests.
 * Resolve the current catalog item by ID before dispatching a host operation. */
export function getWorkbookCommandCatalogReadModel(snapshot: WorkbookSessionSnapshot) {
  const format = getWorkbookToolbarFormattingReadModel(snapshot), clear = getWorkbookToolbarClearReadModel(snapshot);
  const fill = getWorkbookToolbarFillReadModel(snapshot), merge = getWorkbookToolbarMergeReadModel(snapshot);
  const view = getWorkbookToolbarSheetViewReadModel(snapshot), filter = getWorkbookToolbarFilterReadModel(snapshot);
  const trim = getWorkbookTrimWhitespaceReadModel(snapshot), print = getWorkbookPrintControlsReadModel(snapshot);
  const structure = getWorkbookStructuralReadModel(snapshot), shifts = getWorkbookCellShiftReadModel(snapshot);
  const items: WorkbookCommandCatalogItem[] = [];
  const add = (id: string, category: WorkbookCommandCatalogItem["category"], item: {
    enabled: boolean; active?: boolean; command: Immutable<WorkbookCatalogCommand> | null;
    discardCommand?: Immutable<WorkbookCatalogCommand> | null; disabledReason?: WorkbookCommandCatalogItem["disabledReason"];
  }) => items.push({id, category, enabled: item.enabled && item.command !== null, command: item.command,
    ...(item.active !== undefined ? {active: item.active} : {}),
    ...(item.disabledReason ? {disabledReason: item.disabledReason} : {}),
    ...(item.discardCommand ? {confirmationCommand: item.discardCommand} : {}),
  });
  for (const direction of ["undo", "redo"] as const) items.push({id: direction, category: "edit",
    enabled: snapshot.history[direction === "undo" ? "undoDepth" : "redoDepth"] > 0,
    command: null, operation: {kind: "history", direction}});
  for (const mode of ["cut", "copy", "paste"] as const) items.push({id: mode, category: "edit",
    enabled: snapshot.editing === null, command: null, operation: {kind: "clipboard", mode}});
  for (const option of getWorkbookFormulaSuggestionsReadModel(snapshot).options) items.push({
    id: `formula-suggestion-${option.function}`, category: "insert", enabled: option.enabled,
    command: null, operation: {kind: "formulaSuggestion", function: option.function}});
  const theme = getWorkbookColorThemeReadModel(snapshot);
  items.push({id: "workbook-color-themes", category: "format", enabled: theme.enabled, disabledReason: theme.disabledReason, command: null, operation: {kind: "editColorTheme"}});
  const painter = getWorkbookFormatPainterReadModel(snapshot);
  items.push({id: "format-painter", category: "format", enabled: painter.enabled, active: painter.active,
    command: null, operation: {kind: "formatPainter"}});
  const hyperlink = getWorkbookHyperlinkReadModel(snapshot), destination = getWorkbookHyperlinkDestination(snapshot);
  add("remove-hyperlink", "insert", {enabled: !!hyperlink.removeCommand, command: hyperlink.removeCommand ?? null});
  items.push(destination.ok
    ? {id: "activate-hyperlink", category: "insert", enabled: true, command: null, operation: {kind: "openHyperlink", destination}}
    : {id: "activate-hyperlink", category: "insert", enabled: false, command: null});
  for (const item of getWorkbookPasteSpecialReadModel(snapshot).pasteTypeOptions) {
    add(`paste-special-${item.mode}`, "edit", item);
  }
  for (const item of format.textStyles) add(`format-${item.style}`, "format", item);
  for (const item of format.horizontalAligns) add(`align-${item.align}`, "format", item);
  for (const item of format.verticalAligns) add(`align-${item.verticalAlign}`, "format", item);
  for (const item of format.wrapStyles) add(`wrap-${item.wrapStyle}`, "format", item);
  for (const option of getWorkbookProtectionReadModel(snapshot).lockOptions) add(option.locked ? "lock-cells" : "unlock-cells","format",option);
  const note = getWorkbookNoteReadModel(snapshot);
  if (note.note) add("delete-note","edit",{enabled:!!note.removeCommand,command:note.removeCommand});
  for (const option of getDisplayFormatMenuSections({currencySymbol: format.currencySymbol, locale: format.locale,
    dateOrderPreference: format.dateOrderPreference, includeCustom: false}).flat()) {
    add(`format-number-${option.id}`, "format", {enabled: format.enabled,
      active: (format.currentDisplayFormat ?? null) === (option.displayFormat ?? null),
      command: {kind: "session.formatSelection", format: {displayFormat: option.displayFormat ?? null}}});
  }
  for (const fontSize of FONT_SIZES) add(`format-font-size-${fontSize}`, "format", {enabled: format.enabled,
    active: format.currentFontSize === fontSize, command: {kind: "session.formatSelection", format: {fontSize}}});
  for (const item of format.displayFormatShortcuts.filter(item => item.id === "decreaseDecimalPlaces" || item.id === "increaseDecimalPlaces")) {
    add(item.id === "decreaseDecimalPlaces" ? "decrease-decimal-places" : "increase-decimal-places", "format", item);
  }
  for (const axis of structure.axes) for (const item of axis.options) {
    const rows = axis.axis === "row", noun = rows ? "rows" : "columns";
    if (item.command.kind === "session.setSelectedAxisVisibility") {
      add(`${item.command.operation}-${noun}`, "format", {enabled: item.enabled, command: item.command});
      continue;
    }
    if (item.command.kind === "session.groupSelection") {
      add(`${item.command.operation}-${noun}`, "data", {enabled: item.enabled, command: item.command});
      continue;
    }
    if (item.command.kind !== "session.spliceSelection") continue;
    const operation = item.command.operation;
    const id = operation === "delete" ? rows ? "delete-rows" : "delete-columns"
      : rows ? operation === "insertBefore" ? "insert-rows-above" : "insert-rows-below"
      : operation === "insertBefore" ? "insert-columns-left" : "insert-columns-right";
    add(id, operation === "delete" ? "edit" : "insert", {enabled: item.enabled, command: item.command});
  }
  for (const item of shifts.options) {
    const direction = item.axis === "row" ? item.operation === "insert" ? "down" : "up" : item.operation === "insert" ? "right" : "left";
    add(`${item.operation}-cells-shift-${direction}`, item.operation === "insert" ? "insert" : "edit", item);
  }
  for (const item of clear.options) add(`clear-${item.id}`, item.id === "formatting" ? "format" : "edit", item);
  for (const item of fill.directions) add(`fill-${item.direction}`, "edit", item);
  add(merge.primary.active ? "split-cells" : "merge-all", "format", merge.primary);
  for (const item of merge.options.filter(item => item.mode !== "all")) add(`merge-${item.mode}`, "format", item);
  for (const item of view.freeze.options) add(`view-${item.id}`, "view", item);
  add("view-gridlines", "view", {...view.gridlines, active: view.gridlines.checked});
  add(filter.primary.active ? "clear-filter" : "create-filter", "data", filter.primary);
  add("reapply-filter", "data", getWorkbookFilterReapplyReadModel(snapshot));
  add("trim-whitespace", "data", trim);
  const printItems = [
    ["set-print-area-from-selection", print.activeSheetPrintArea.setFromSelection],
    ["clear-print-area", print.activeSheetPrintArea.clear],
    ["add-row-page-break", print.activeSheetPageBreaks.insertRowAtActiveCell],
    ["add-column-page-break", print.activeSheetPageBreaks.insertColumnAtActiveCell],
    ["clear-page-breaks", print.activeSheetPageBreaks.clearAll],
    ["set-repeat-title-rows", print.activeSheetRepeatTitles.rows.setFromSelection],
    ["set-repeat-title-columns", print.activeSheetRepeatTitles.columns.setFromSelection],
    ["clear-repeat-titles", print.activeSheetRepeatTitles.clearAll],
    ["clear-headers-footers", print.activeSheetHeaderFooter.clearAll],
  ] as const;
  for (const [id, item] of printItems) add(id, "file", {...item, command: createWorkbookPrintSettingsCommand(snapshot, item.command)});
  return ownData({sheetId: snapshot.activeSheetId, revision: snapshot.workbook.revision,
    preparation: {cellShifts: {status: shifts.status, canCheck: shifts.canCheck, retryable: shifts.retryable}}, items});
}

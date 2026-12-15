import {getWorkbookFilterReapplyReadModel} from "./workbook-filter-reapply";
import {getWorkbookNoteReadModel, type WorkbookNoteCommand} from "./workbook-note";
import {getWorkbookToolbarTableReadModel} from "./workbook-toolbar-table";
import {getWorkbookCellValueFilterCommand} from "./workbook-cell-value-filter";
import {getWorkbookPivotSelectedGroupingReadModel} from "./workbook-pivot-manual-grouping";
import type {WorkbookPivotEditorCommand} from "./workbook-pivot-editor";
import {getWorkbookPivotSelectionReadModel, type WorkbookPivotSelectionCommand} from "./workbook-pivot-selection";
import {getWorkbookCellShiftReadModel, type WorkbookCellShiftSelectionCommand} from "./workbook-cell-shift-selection";
import {getWorkbookPivotDetailsReadModel, type WorkbookPivotDetailsCommand} from "./workbook-pivot-details";
import {getWorkbookInsertCutReadModel, getWorkbookInsertCopiedReadModel, type WorkbookInsertCutCommand, type WorkbookInsertCopiedCommand} from "./workbook-clipboard";
import {getWorkbookTrimWhitespaceReadModel, type WorkbookTrimWhitespaceCommand} from "./workbook-trim-whitespace";
import {getWorkbookHyperlinkReadModel, getWorkbookHyperlinkDestination, type WorkbookHyperlinkCommand} from "./workbook-hyperlink";
import {normalizeBounds, isCoordInBounds} from "@msheet/core/bounds";
import {expandBoundsToMergedRegions, resolveMergeAnchor} from "@msheet/core/merges";
import {ownData} from "@msheet/core/owned-data";
import type {WorkbookSessionSnapshot} from "./workbook-session";
import {getWorkbookStructuralReadModel} from "./workbook-splice-selection";
import {getWholeAxisSelection} from "./workbook-selection-axes";
import {getWorkbookToolbarClearReadModel} from "./workbook-toolbar-clear";
import {getWorkbookToolbarFillReadModel} from "./workbook-toolbar-fill";
import {getWorkbookToolbarFilterReadModel} from "./workbook-toolbar-filter";
import {getWorkbookPasteSpecialReadModel} from "./workbook-paste-special";
import {getWorkbookDataValidationReadModel} from "./workbook-data-validation";

export type WorkbookContextMenuTarget = {readonly kind: "cell"; readonly row: number; readonly col: number}
  | {readonly kind: "row" | "column"; readonly index: number} | {readonly kind: "all" | "selection"};
export type WorkbookContextMenuKind = "cell" | "row" | "column" | "all";
type ContextCommand = ReturnType<typeof getWorkbookFilterReapplyReadModel>["command"] | WorkbookNoteCommand | ReturnType<typeof getWorkbookToolbarTableReadModel>["rowEdits"][number]["command"] | ReturnType<typeof getWorkbookToolbarTableReadModel>["columnEdits"][number]["command"] | ReturnType<typeof getWorkbookCellValueFilterCommand> | WorkbookPivotEditorCommand | WorkbookPivotSelectionCommand | WorkbookCellShiftSelectionCommand | WorkbookPivotDetailsCommand | WorkbookInsertCutCommand | WorkbookInsertCopiedCommand | WorkbookTrimWhitespaceCommand | WorkbookHyperlinkCommand | ReturnType<typeof getWorkbookStructuralReadModel>["axes"][number]["options"][number]["command"]
  | ReturnType<typeof getWorkbookToolbarClearReadModel>["options"][number]["command"]
  | ReturnType<typeof getWorkbookToolbarFillReadModel>["directions"][number]["command"]
  | ReturnType<typeof getWorkbookToolbarFilterReadModel>["primary"]["command"]
  | ReturnType<typeof getWorkbookPasteSpecialReadModel>["pasteTypeOptions"][number]["command"];
export type WorkbookContextMenuItem = {readonly id: string; readonly enabled: boolean;
  readonly command: ContextCommand; readonly unavailableReason?: "threaded" | "protected" | "editing" | null; readonly clipboard?: "copy" | "cut" | "paste";
  /** Why the item is unavailable, from the read model that owns it: Paste Special (`getWorkbookPasteSpecialReadModel`),
   * Create/Clear filter (`getWorkbookToolbarFilterReadModel`), Reapply filter (`getWorkbookFilterReapplyReadModel`) or Fill
   * (`getWorkbookToolbarFillReadModel`). */
  readonly disabledReason?: ReturnType<typeof getWorkbookPasteSpecialReadModel>["disabledReason"]
    | ReturnType<typeof getWorkbookToolbarFilterReadModel>["primary"]["disabledReason"]
    | ReturnType<typeof getWorkbookFilterReapplyReadModel>["disabledReason"]
    | ReturnType<typeof getWorkbookToolbarFillReadModel>["directions"][number]["disabledReason"];
  readonly effect?: {readonly kind:"openNoteDialog"; readonly mode:"view" | "edit"} | {readonly kind: "openPasteSpecialDialog" | "openRemoveDuplicatesDialog" | "openDataValidationPanel"} | {readonly kind: "openHyperlinkDialog"} | {readonly kind: "openHyperlink"; readonly destination: Extract<ReturnType<typeof getWorkbookHyperlinkDestination>, {ok: true}>}};

/** The menu target changes selection only when it lies outside the corresponding
 * selected cell area or whole-axis band. Right-click never picks a formula reference. */
export function resolveWorkbookContextMenuSelection(snapshot: WorkbookSessionSnapshot, sheetId: string, target: WorkbookContextMenuTarget) {
  const sheet = snapshot.workbook.sheet(sheetId);
  if (sheet.visibility !== "visible") throw new RangeError("Context menus require a visible worksheet.");
  if (!["cell", "row", "column", "all", "selection"].includes(target.kind)) throw new RangeError("Unknown context menu target.");
  const sameSheet = sheetId === snapshot.activeSheetId;
  const selectionKind = (): WorkbookContextMenuKind => {
    const {rows, columns} = getWholeAxisSelection(snapshot.selection.ranges);
    return rows && columns ? "all" : rows ? "row" : columns ? "column" : "cell";
  };
  if (target.kind === "selection") {
    if (!sameSheet) throw new RangeError("The selection belongs to another worksheet.");
    return {kind: selectionKind(), selection: snapshot.selection, focus: snapshot.selectionFocus};
  }
  const cell = target.kind === "cell" ? {row: target.row, col: target.col} : target.kind === "row" ? {row: target.index, col: 0}
    : target.kind === "column" ? {row: 0, col: target.index} : {row: 0, col: 0};
  if (![cell.row, cell.col].every(value => Number.isSafeInteger(value) && value >= 0) || cell.row >= sheet.rows || cell.col >= sheet.columns)
    throw new RangeError("Context menu target is outside the worksheet.");
  const keep = sameSheet && snapshot.selection.ranges.some(range => {
    const bounds = normalizeBounds(range), whole = getWholeAxisSelection([range]);
    return target.kind === "cell" ? isCoordInBounds(bounds, cell)
      : target.kind === "row" ? whole.rows && target.index >= bounds.topLeft.row && target.index <= bounds.bottomRight.row
        : target.kind === "column" ? whole.columns && target.index >= bounds.topLeft.col && target.index <= bounds.bottomRight.col
          : whole.rows && whole.columns;
  });
  if (keep) return {kind: target.kind === "cell" ? selectionKind() : target.kind, selection: snapshot.selection, focus: snapshot.selectionFocus};
  const end = target.kind === "row" ? {row: cell.row, col: sheet.columns - 1} : target.kind === "column" ? {row: sheet.rows - 1, col: cell.col}
    : target.kind === "all" ? {row: sheet.rows - 1, col: sheet.columns - 1} : cell;
  const bounds = expandBoundsToMergedRegions(sheet, {topLeft: cell, bottomRight: end});
  return {kind: target.kind, selection: {activeCell: resolveMergeAnchor(sheet, cell), ranges: [{start: bounds.topLeft, end: bounds.bottomRight, whole: target.kind === "cell" ? undefined : target.kind === "row" ? "rows" as const : target.kind === "column" ? "columns" as const : "sheet" as const}]},
    focus: {...cell, axis: target.kind === "row" ? "row" as const : target.kind === "column" ? "column" as const : "none" as const}};
}
export function getWorkbookContextMenuReadModel(snapshot: WorkbookSessionSnapshot, kind: WorkbookContextMenuKind) {
  const enabled = !snapshot.editing;
  const sections: {id: string; items: WorkbookContextMenuItem[]}[] = [{id: "clipboard", items:
    (["cut", "copy", "paste"] as const).map(clipboard => ({id: clipboard, clipboard, enabled, command: null}))}];
  if (snapshot.clipboard?.mode === "cut") sections.push({id: "insertCut", items: getWorkbookInsertCutReadModel(snapshot).options.map(option =>
    ({id: `insertCut.${option.shift}`, enabled: option.enabled, command: option.command}))});
  if (snapshot.clipboard?.mode === "copy") sections.push({id: "insertCopied", items: getWorkbookInsertCopiedReadModel(snapshot).options.map(option =>
    ({id: `insertCopied.${option.shift}`, enabled: option.enabled, command: option.command}))});
  const pasteSpecial = getWorkbookPasteSpecialReadModel(snapshot);
  sections.push({id: "pasteSpecial", items: [...pasteSpecial.pasteTypeOptions.filter(option => kind !== "row" || option.mode !== "column-width").map(option =>
    ({id: `pasteSpecial.${option.mode}`, enabled: option.enabled, disabledReason: option.disabledReason, command: option.command})),
    {id: "pasteSpecial.dialog", enabled: pasteSpecial.enabled, disabledReason: pasteSpecial.disabledReason, command: null, effect: {kind: "openPasteSpecialDialog"}}]});
  const clear = {id: "clear", items: getWorkbookToolbarClearReadModel(snapshot).options.map(option =>
    ({id: `clear.${option.id}`, enabled: option.enabled, command: option.command}))};
  if (kind !== "cell") {
    // Header and select-all menus stay flat, as in Excel: one structural section, then Clear.
    if (kind !== "all") sections.push({id: "structure", items: getWorkbookStructuralReadModel(snapshot).axes.filter(axis => axis.axis === kind)
      .flatMap(axis => axis.options.map(option => ({id: `${axis.axis}.${option.operation}`, enabled: option.enabled, command: option.command})))});
    sections.push(clear);
    return ownData({kind, sheetId: snapshot.activeSheetId, revision: snapshot.workbook.revision, sections});
  }
  // The cell menu groups related commands into sections the app may render as submenus.
  const splices = getWorkbookStructuralReadModel(snapshot).axes.flatMap(axis => axis.options
    .filter(option => option.command.kind === "session.spliceSelection")
    .map(option => ({id: `${axis.axis}.${option.operation}`, enabled: option.enabled, command: option.command, insert: option.operation !== "delete"})));
  const shifts = getWorkbookCellShiftReadModel(snapshot).options.map(option =>
    ({id: `cellShift.${option.operation}.${option.axis}`, enabled: option.enabled, command: option.command, insert: option.operation === "insert"}));
  const structural = (insert: boolean): WorkbookContextMenuItem[] => [...splices, ...shifts].filter(item => item.insert === insert)
    .map(({id, enabled, command}) => ({id, enabled, command}));
  sections.push({id: "insert", items: structural(true)}, {id: "delete", items: structural(false)}, clear);
  const filter = getWorkbookToolbarFilterReadModel(snapshot).primary;
  const reapply = getWorkbookFilterReapplyReadModel(snapshot);
  const byCell = getWorkbookCellValueFilterCommand(snapshot);
  sections.push({id: "filter", items: [{id: "filterByCellValue", enabled: !!byCell, command: byCell},
    {id: filter.active ? "clearFilter" : "createFilter", enabled: filter.enabled, disabledReason: filter.disabledReason, command: filter.command},
    ...(reapply.disabledReason !== "noFilter" ? [{id: "reapplyFilter", enabled: reapply.enabled, disabledReason: reapply.disabledReason, command: reapply.command}] : [])]});
  sections.push({id: "fill", items: getWorkbookToolbarFillReadModel(snapshot).directions.map(option =>
    ({id: `fill.${option.direction}`, enabled: option.enabled, disabledReason: option.disabledReason, command: option.command}))});
  const trim = getWorkbookTrimWhitespaceReadModel(snapshot);
  sections.push({id: "dataTools", items: [{id: "trimWhitespace", enabled: trim.enabled, command: trim.command},
    {id: "removeDuplicates", enabled, command: null, effect: {kind: "openRemoveDuplicatesDialog"}},
    {id: "dataValidation", enabled: getWorkbookDataValidationReadModel(snapshot).enabled, command: null, effect: {kind: "openDataValidationPanel"}}]});
  sections.push({id:"note",items:[...getWorkbookNoteReadModel(snapshot).options]});
  const hyperlink = getWorkbookHyperlinkReadModel(snapshot), destination = getWorkbookHyperlinkDestination(snapshot);
  sections.push({id: "hyperlink", items: [
    {id: hyperlink.existing ? "hyperlink.edit" : "hyperlink.insert", enabled: hyperlink.enabled, command: null, effect: {kind: "openHyperlinkDialog"}},
    ...(hyperlink.existing ? [{id: "hyperlink.open", enabled: destination.ok, command: null,
      ...(destination.ok ? {effect: {kind: "openHyperlink" as const, destination}} : {})},
      {id: "hyperlink.remove", enabled: !!hyperlink.removeCommand, command: hyperlink.removeCommand ?? null}] : []),
  ]});
  const table = getWorkbookToolbarTableReadModel(snapshot);
  if (table.activeTable) sections.push({id: "table", items: [
    ...table.rowEdits.map(option => ({id: `table.row.${option.id}`, enabled: option.enabled, command: option.command})),
    ...table.columnEdits.map(option => ({id: `table.column.${option.id}`, enabled: option.enabled, command: option.command})),
  ]});
  const pivotSelection = getWorkbookPivotSelectionReadModel(snapshot);
  if (pivotSelection) sections.push({id: "pivotSelection", items: pivotSelection.options.map(option =>
    ({id: `pivot.select.${option.target}`, enabled: option.enabled, command: option.command}))});
  const grouping = getWorkbookPivotSelectedGroupingReadModel(snapshot);
  if (grouping?.groupCommand || grouping?.ungroupCommand) sections.push({id: "pivotGrouping", items: [
    {id: "pivot.group", enabled: !!grouping.groupCommand, command: grouping.groupCommand},
    {id: "pivot.ungroup", enabled: !!grouping.ungroupCommand, command: grouping.ungroupCommand},
  ]});
  const details = getWorkbookPivotDetailsReadModel(snapshot);
  if (details.enabled) sections.push({id: "pivot", items: [{id: "pivot.showDetails", enabled: true, command: details.command}]});
  return ownData({kind, sheetId: snapshot.activeSheetId, revision: snapshot.workbook.revision, sections});
}
export type WorkbookContextMenuReadModel = ReturnType<typeof getWorkbookContextMenuReadModel>;

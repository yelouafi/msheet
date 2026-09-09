import type {
  CellCoord,
  CellFormat,
  ConditionalFormatCondition,
  FilterHeaderMenuCommand,
  RectBounds,
  SelectionRange,
  SessionState,
  SpreadsheetClipboardPayload,
  SpreadsheetCreateTableCommand,
  SpreadsheetCreateTableResult,
  SpreadsheetNameBoxCommitResult,
  SpreadsheetPasteSpecialMode,
  SpreadsheetSettings,
  SpreadsheetSheetTabCommand,
  SpreadsheetTable,
  SpreadsheetTableStructureCommand,
  SpreadsheetTableTotalFunction,
  SpreadsheetToolbarActionsViewModel,
  SpreadsheetToolbarBorderCommand,
  SpreadsheetToolbarClearCommand,
  SpreadsheetToolbarFilterCommand,
  SpreadsheetToolbarFormattingCommand,
  SpreadsheetToolbarFreezePaneCommand,
  SpreadsheetToolbarMergeCommand,
  SpreadsheetToolbarTableCommand,
  Worksheet,
} from "@msheet/session";
import { engine, interaction, session } from "../store/spreadsheet-runtime";

export interface ClipboardState {
  clipboard: SessionState["clipboard"];
  clipboardMode: SessionState["clipboardMode"];
}

export function setCellInput(row: number, col: number, input: string): void {
  engine.setCellInput(session.getState().activeSheetId, row, col, input);
  session.clipboard.dismissOverlay();
}

export function setSettings(settings: Partial<SpreadsheetSettings>): void {
  session.toolbar.dispatchSettingsCommand({
    kind: "setToolbarSettings",
    settings,
  });
}

export function dispatchFilterHeaderMenuCommand(
  command: FilterHeaderMenuCommand,
): boolean {
  return session.filters.dispatchHeaderMenuCommand(command);
}

export function dispatchCreateTableCommand(
  command: SpreadsheetCreateTableCommand,
): SpreadsheetCreateTableResult {
  return session.tables.dispatchCreateCommand(command);
}

export function dispatchSheetTabCommand(command: SpreadsheetSheetTabCommand): boolean {
  return session.sheets.dispatch(command);
}

export function createToolbarActionsViewModel(): SpreadsheetToolbarActionsViewModel {
  return session.toolbar.getActionsModel();
}

export function dispatchToolbarClearCommand(
  command: SpreadsheetToolbarClearCommand,
): boolean {
  const result = session.toolbar.dispatchClearCommand(command);
  return typeof result === "boolean" ? result : result.handled;
}

export function dispatchToolbarFilterCommand(
  command: SpreadsheetToolbarFilterCommand,
): boolean {
  return session.toolbar.dispatchFilterCommand(command);
}

export function dispatchToolbarFreezePaneCommand(
  command: SpreadsheetToolbarFreezePaneCommand,
): boolean {
  return session.toolbar.dispatchFreezePaneCommand(command);
}

export function dispatchToolbarMergeCommand(
  command: SpreadsheetToolbarMergeCommand,
): boolean {
  return session.toolbar.dispatchMergeCommand(command);
}

export function dispatchToolbarTableCommand(
  command: SpreadsheetToolbarTableCommand,
): boolean {
  return session.toolbar.dispatchTableCommand(command);
}

export function dispatchToolbarFormattingCommand(
  command: SpreadsheetToolbarFormattingCommand,
): boolean {
  return session.toolbar.dispatchFormattingCommand(command);
}

export function dispatchToolbarBorderCommand(
  command: SpreadsheetToolbarBorderCommand,
): boolean {
  return session.toolbar.dispatchBorderCommand(command);
}

export function undo(): void {
  session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
}

export function redo(): void {
  session.toolbar.executeHistoryClipboardCommand({ kind: "redo" });
}

export function copy(): void {
  session.clipboard.copy();
}

export function cut(): void {
  session.clipboard.cut();
}

export function paste(): void {
  session.clipboard.paste();
}

export function pasteSpecial(mode: SpreadsheetPasteSpecialMode): void {
  session.clipboard.pasteSpecial(mode);
}

export function copySelectionAsTSV(): string {
  return session.clipboard.copySelectionAsTSV();
}

export function getClipboardState(): ClipboardState {
  const state = session.getState();
  return {
    clipboard: state.clipboard,
    clipboardMode: state.clipboardMode,
  };
}

export function getClipboardPayload(): SpreadsheetClipboardPayload | null {
  return session.clipboard.getPayload();
}

export function pasteText(text: string): void {
  session.clipboard.pasteText(text);
}

export function startEditing(initialValue?: string): void {
  session.editor.startEditing(initialValue);
  interaction.focusEditor();
  session.clipboard.dismissOverlay();
}

export function setEditValue(value: string): void {
  session.editor.setEditValue(value);
  session.clipboard.dismissOverlay();
}

export function setEditorSelection(
  start: number,
  end: number = start,
  preserveFormulaAutocomplete = false,
): void {
  const state = session.getState();
  if (state.editorSelectionStart === start && state.editorSelectionEnd === end) {
    return;
  }
  session.editor.setEditorSelection(start, end, preserveFormulaAutocomplete);
  session.clipboard.dismissOverlay();
}

export function commitEdit(): void {
  session.editor.commitEdit();
  session.clipboard.dismissOverlay();
}

export function doubleClickCell(coord: CellCoord): void {
  session.editor.doubleClickCell(coord);
  interaction.focusEditor();
  session.clipboard.dismissOverlay();
}

export function getFormulaAssistState() {
  return session.editor.getFormulaAssistState();
}

export function setFormulaAutocompleteIndex(index: number): void {
  session.editor.setFormulaAutocompleteIndex(index);
}

export function defineNamedRange(name: string): boolean {
  return session.goTo.defineNamedRange(name);
}

export function commitNameBoxValue(value: string): SpreadsheetNameBoxCommitResult {
  return session.goTo.dispatchNameBoxCommand({
    kind: "commitNameBoxValue",
    value,
  });
}

export function getActiveSheet(): Worksheet {
  return engine.createDocumentSnapshot().sheets[session.getState().activeSheetId]!;
}

export function getCellData(
  sheetId: string,
  row: number,
  col: number,
) {
  // UI assertions read the effective cell, including generated PivotTable
  // output. Authored document snapshots intentionally omit those results.
  return engine.getCellData(sheetId, row, col);
}

export function setActiveCell(coord: CellCoord): void {
  session.selection.setActiveCell(coord);
  interaction.focusGrid();
}

export function setSelection(anchor: CellCoord, extent: CellCoord): void {
  session.selection.setRange(anchor, extent);
}

export function addSelectionRange(anchor: CellCoord, extent?: CellCoord): void {
  session.selection.addRange(anchor, extent);
}

export function setColumnWidth(col: number, width: number): void {
  session.structural.setColumnWidth(col, width);
  session.clipboard.dismissOverlay();
}

export function setRowHeight(row: number, height: number): void {
  session.structural.setRowHeight(row, height);
  session.clipboard.dismissOverlay();
}

export function hideRows(): boolean {
  return session.structural.dispatch({ kind: "hideRows" });
}

export function hideColumns(): boolean {
  return session.structural.dispatch({ kind: "hideColumns" });
}

export function dispatchTableStructureCommand(
  command: SpreadsheetTableStructureCommand,
): SpreadsheetTable | null {
  const table = session.tables.dispatchStructureCommand(command);
  if (table) {
    interaction.focusGrid();
  }
  return table;
}

export function resizeTable(
  tableIdOrName: string,
  bounds: RectBounds,
): SpreadsheetTable | null {
  return dispatchTableStructureCommand({
    kind: "resizeTable",
    tableId: tableIdOrName,
    bounds,
  });
}

export function setTableColumnTotal(
  tableIdOrName: string,
  columnIdOrIndex: string | number,
  totalFunction: SpreadsheetTableTotalFunction,
): SpreadsheetTable | null {
  return dispatchTableStructureCommand({
    kind: "setTableColumnTotal",
    tableId: tableIdOrName,
    columnIdOrIndex,
    totalFunction,
  });
}

export function addConditionalFormatRule(
  condition: ConditionalFormatCondition,
  format: Partial<CellFormat>,
  ranges?: SelectionRange[],
  stopIfTrue?: boolean,
): boolean {
  return session.conditionalFormats.dispatchRuleCommand({
    kind: "addConditionalFormatRule",
    condition,
    format,
    ranges,
    stopIfTrue,
  });
}

export function addGreaterThanConditionalFormatRule(
  value: number,
  format: Partial<CellFormat>,
  ranges?: SelectionRange[],
  stopIfTrue?: boolean,
): boolean {
  return session.conditionalFormats.dispatchRuleCommand({
    kind: "addGreaterThanConditionalFormatRule",
    value,
    format,
    ranges,
    stopIfTrue,
  });
}

export function getActiveReferenceHighlights() {
  return session.grid.getActiveReferenceHighlights();
}

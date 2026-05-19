import type {
  CellCoord,
  CellData,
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
  session.dismissClipboardOverlay();
}

export function setSettings(settings: Partial<SpreadsheetSettings>): void {
  session.setSettings(settings);
  session.dismissClipboardOverlay();
}

export function dispatchFilterHeaderMenuCommand(
  command: FilterHeaderMenuCommand,
): boolean {
  return session.dispatchFilterHeaderMenuCommand(command);
}

export function dispatchCreateTableCommand(
  command: SpreadsheetCreateTableCommand,
): SpreadsheetCreateTableResult {
  return session.dispatchCreateTableCommand(command);
}

export function dispatchSheetTabCommand(command: SpreadsheetSheetTabCommand): boolean {
  return session.dispatchSheetTabCommand(command);
}

export function createToolbarActionsViewModel(): SpreadsheetToolbarActionsViewModel {
  return session.getToolbarActionsViewModel();
}

export function dispatchToolbarClearCommand(
  command: SpreadsheetToolbarClearCommand,
): boolean {
  return session.dispatchToolbarClearCommand(command);
}

export function dispatchToolbarFilterCommand(
  command: SpreadsheetToolbarFilterCommand,
): boolean {
  return session.dispatchToolbarFilterCommand(command);
}

export function dispatchToolbarFreezePaneCommand(
  command: SpreadsheetToolbarFreezePaneCommand,
): boolean {
  return session.dispatchToolbarFreezePaneCommand(command);
}

export function dispatchToolbarMergeCommand(
  command: SpreadsheetToolbarMergeCommand,
): boolean {
  return session.dispatchToolbarMergeCommand(command);
}

export function dispatchToolbarTableCommand(
  command: SpreadsheetToolbarTableCommand,
): boolean {
  return session.dispatchToolbarTableCommand(command);
}

export function dispatchToolbarFormattingCommand(
  command: SpreadsheetToolbarFormattingCommand,
): boolean {
  return session.dispatchToolbarFormattingCommand(command);
}

export function dispatchToolbarBorderCommand(
  command: SpreadsheetToolbarBorderCommand,
): boolean {
  return session.dispatchToolbarBorderCommand(command);
}

export function undo(): void {
  session.undo();
}

export function redo(): void {
  session.redo();
}

export function copy(): void {
  session.copy();
}

export function cut(): void {
  session.cut();
}

export function paste(): void {
  session.paste();
}

export function pasteSpecial(mode: SpreadsheetPasteSpecialMode): void {
  session.pasteSpecial(mode);
}

export function copySelectionAsTSV(): string {
  return session.copySelectionAsTSV();
}

export function getClipboardState(): ClipboardState {
  const state = session.getState();
  return {
    clipboard: state.clipboard,
    clipboardMode: state.clipboardMode,
  };
}

export function getClipboardPayload(): SpreadsheetClipboardPayload | null {
  return session.getClipboardPayload();
}

export function pasteText(text: string): void {
  session.pasteText(text);
}

export function startEditing(initialValue?: string): void {
  session.startEditing(initialValue);
  interaction.focusEditor();
  session.dismissClipboardOverlay();
}

export function setEditValue(value: string): void {
  session.setEditValue(value);
  session.dismissClipboardOverlay();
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
  session.setEditorSelection(start, end, preserveFormulaAutocomplete);
  session.dismissClipboardOverlay();
}

export function commitEdit(): void {
  session.commitEdit();
  session.dismissClipboardOverlay();
}

export function doubleClickCell(coord: CellCoord): void {
  session.doubleClickCell(coord);
  interaction.focusEditor();
  session.dismissClipboardOverlay();
}

export function getFormulaAssistState() {
  return session.getFormulaAssistState();
}

export function setFormulaAutocompleteIndex(index: number): void {
  session.setFormulaAutocompleteIndex(index);
}

export function defineNamedRange(name: string): boolean {
  return session.defineNamedRange(name);
}

export function commitNameBoxValue(value: string): SpreadsheetNameBoxCommitResult {
  return session.dispatchNameBoxCommand({
    kind: "commitNameBoxValue",
    value,
  });
}

export function getActiveSheet(): Worksheet {
  return session.getActiveSheet();
}

export function getCellData(
  sheetId: string,
  row: number,
  col: number,
): CellData | undefined {
  return session.getCellData(sheetId, row, col);
}

export function setActiveCell(coord: CellCoord): void {
  session.setActiveCell(coord);
  interaction.focusGrid();
}

export function setSelection(anchor: CellCoord, extent: CellCoord): void {
  session.setSelection(anchor, extent);
}

export function addSelectionRange(anchor: CellCoord, extent?: CellCoord): void {
  session.addSelectionRange(anchor, extent);
}

export function setColumnWidth(col: number, width: number): void {
  session.setColumnWidth(col, width);
  session.dismissClipboardOverlay();
}

export function setRowHeight(row: number, height: number): void {
  session.setRowHeight(row, height);
  session.dismissClipboardOverlay();
}

function dismissClipboardOverlayIfChanged(changed: boolean): boolean {
  if (changed) {
    session.dismissClipboardOverlay();
  }
  return changed;
}

export function hideRows(): boolean {
  return dismissClipboardOverlayIfChanged(session.hideRows());
}

export function hideColumns(): boolean {
  return dismissClipboardOverlayIfChanged(session.hideColumns());
}

export function dispatchTableStructureCommand(
  command: SpreadsheetTableStructureCommand,
): SpreadsheetTable | null {
  const table = session.dispatchTableStructureCommand(command);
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
  return session.dispatchConditionalFormatRuleCommand({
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
  return session.dispatchConditionalFormatRuleCommand({
    kind: "addGreaterThanConditionalFormatRule",
    value,
    format,
    ranges,
    stopIfTrue,
  });
}

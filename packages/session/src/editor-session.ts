import type { DeepReadonly } from "@msheet/core/readonly";
import type {
  CellCoord,
  SelectionState,
  SpreadsheetTable,
  Worksheet,
} from "@msheet/core/types";
import { isCoordInBounds, type RectBounds } from "@msheet/core/bounds";
import { cellKey } from "@msheet/core/cell-address";
import {
  resolveNamedRange,
  resolveQualifiedNamedRange,
} from "@msheet/core/named-ranges";
import {
  findSpreadsheetTableByName,
  getSpreadsheetTableBounds,
  getSpreadsheetTableDataBodyBounds,
  getSpreadsheetTableTotalRowBounds,
  getSpreadsheetTableVisibleBounds,
  normalizeSpreadsheetTableNameKey,
} from "@msheet/core/tables";
import type {
  DataValidationMessageCode,
  DataValidationWarning,
  SpreadsheetDocumentState,
  SpreadsheetEngine,
} from "@msheet/workbook";
import type {
  DataValidationSourceError,
} from "@msheet/data-validation";
import { resolveFormulaDialect } from "@msheet/formula/dialect";
import type { StructuredReferenceNode } from "@msheet/formula/ast";
import type {
  FormulaAutocompleteResult,
  FormulaRef,
  FormulaReferenceEditState,
  FormulaSignatureHelpResult,
} from "@msheet/formula-language";
import {
  applyFormulaAutocompleteSuggestion,
  applyFormulaSignatureOption as applyFormulaSignatureHelpOption,
  buildFormulaRangeReferenceLabel,
  buildFormulaReferenceLabel,
  extractFormulaRefs,
  getFormulaAutocomplete,
  getFormulaExpression,
  getFormulaInputParts,
  getLocalizedCellEditorInput,
  getFormulaSignatureHelp,
  isFormulaInput,
  replaceFormulaReferenceEdit,
  resolveFormulaSignatureOptionIndex as resolveFormulaSignatureOptionIndexValue,
  startFormulaReferenceEdit,
} from "@msheet/formula-language";
import { cellValueToClipboardText } from "./clipboard";
import { findCurrentStructuredReferenceTable } from "./table-session";
import { buildPivotTableFormulaReferenceLabel } from "./pivot-table-formula-reference";
import type { SpreadsheetDataValidationFeedbackReadModel } from "./data-validation-session";

function cellsForBounds(bounds: RectBounds): CellCoord[] {
  const cells: CellCoord[] = [];
  for (let row = bounds.topLeft.row; row <= bounds.bottomRight.row; row += 1) {
    for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
      cells.push({ row, col });
    }
  }
  return cells;
}

function resolveStructuredReferenceColumnIndex(
  table: SpreadsheetTable,
  columnName: string,
): number {
  const key = normalizeSpreadsheetTableNameKey(columnName);
  return table.columns.findIndex((column) =>
    normalizeSpreadsheetTableNameKey(column.name) === key
  );
}

function resolveStructuredReferenceColumnBounds(
  table: SpreadsheetTable,
  baseBounds: RectBounds,
  columnNames: readonly string[],
): RectBounds | null {
  if (columnNames.length === 0) return baseBounds;

  const indexes = columnNames.map((name) => resolveStructuredReferenceColumnIndex(table, name));
  if (indexes.some((index) => index < 0)) return null;

  const tableBounds = getSpreadsheetTableBounds(table);
  const startCol = tableBounds.topLeft.col + Math.min(...indexes);
  const endCol = tableBounds.topLeft.col + Math.max(...indexes);
  if (startCol > baseBounds.bottomRight.col || endCol < baseBounds.topLeft.col) {
    return null;
  }

  return {
    topLeft: {
      row: baseBounds.topLeft.row,
      col: Math.max(startCol, baseBounds.topLeft.col),
    },
    bottomRight: {
      row: baseBounds.bottomRight.row,
      col: Math.min(endCol, baseBounds.bottomRight.col),
    },
  };
}

function getStructuredReferenceAreaBounds(
  table: SpreadsheetTable,
  reference: StructuredReferenceNode,
  currentCell: CellCoord | undefined,
): RectBounds | null {
  const tableBounds = getSpreadsheetTableBounds(table);
  const visibleBounds = getSpreadsheetTableVisibleBounds(table);
  const area = reference.area ?? "data";

  switch (area) {
    case "all":
      return visibleBounds;
    case "data":
      return getSpreadsheetTableDataBodyBounds(table);
    case "headers":
      return table.hasHeaders && visibleBounds?.topLeft.row === tableBounds.topLeft.row
        ? {
            topLeft: { ...tableBounds.topLeft },
            bottomRight: {
              row: tableBounds.topLeft.row,
              col: tableBounds.bottomRight.col,
            },
          }
        : null;
    case "totals":
      return getSpreadsheetTableTotalRowBounds(table);
    case "thisRow": {
      const bodyBounds = getSpreadsheetTableDataBodyBounds(table);
      if (!currentCell || !bodyBounds || !isCoordInBounds(bodyBounds, currentCell)) {
        return null;
      }
      return {
        topLeft: {
          row: currentCell.row,
          col: tableBounds.topLeft.col,
        },
        bottomRight: {
          row: currentCell.row,
          col: tableBounds.bottomRight.col,
        },
      };
    }
  }
}

function resolveStructuredReferenceHighlightRef(
  reference: StructuredReferenceNode,
  document: DeepReadonly<SpreadsheetDocumentState>,
  currentSheetId: string,
  currentCell: CellCoord | undefined,
): { cells: CellCoord[]; sheet?: string } | null {
  const table = reference.tableName
    ? findSpreadsheetTableByName(
        document.tables as Record<string, SpreadsheetTable>,
        reference.tableName,
      )
    : findCurrentStructuredReferenceTable(
        document.tables as Record<string, SpreadsheetTable>,
        currentSheetId,
        currentCell,
      );
  if (!table) return null;

  const areaBounds = getStructuredReferenceAreaBounds(table, reference, currentCell);
  if (!areaBounds) return null;

  const bounds = resolveStructuredReferenceColumnBounds(table, areaBounds, reference.columns);
  if (!bounds) return null;

  return {
    cells: cellsForBounds(bounds),
    sheet: document.sheets[table.sheetId]?.name,
  };
}

export type FormulaSignatureOption = NonNullable<
  FormulaSignatureHelpResult["signature"]["parameters"][number]["options"]
>[number];

export interface FormulaSignatureOptionState {
  help: FormulaSignatureHelpResult;
  options: readonly FormulaSignatureOption[];
  activeIndex: number;
}

export interface FormulaAssistState {
  autocompleteIndex: number;
  signatureOptionIndex: number;
}

export interface FormulaAutocompleteAssistModel {
  activeIndex: number;
  result: FormulaAutocompleteResult | null;
}

export interface FormulaSignatureHelpAssistModel {
  activeOptionIndex: number;
  result: FormulaSignatureHelpResult | null;
}

export interface FormulaAssistModel {
  argumentSeparator: string;
  autocomplete: FormulaAutocompleteAssistModel;
  signatureHelp: FormulaSignatureHelpAssistModel;
}

export interface FormulaAssistKeyInput {
  key: string;
}

export type SpreadsheetEditorCommand =
  | {
      kind: "applyFormulaAutocomplete";
      index?: number;
    }
  | {
      kind: "applyFormulaSignatureOption";
      value: string;
    }
  | {
      kind: "commitEdit";
    }
  | {
      coord: CellCoord;
      kind: "doubleClickCell";
    }
  | {
      key: string;
      kind: "handleFormulaAssistKey";
    }
  | {
      initialValue?: string;
      kind: "startEditing";
    }
  | {
      index: number;
      kind: "setFormulaAutocompleteIndex";
    }
  | {
      index: number;
      kind: "setFormulaSignatureOptionIndex";
    }
  | {
      end?: number;
      kind: "setEditorSelection";
      preserveFormulaAutocomplete?: boolean;
      start: number;
    }
  | {
      kind: "updateEditValue";
      selectionEnd?: number;
      selectionStart: number;
      startIfNotEditing?: boolean;
      value: string;
    };

export interface SpreadsheetEditorCommandResult {
  handled: boolean;
}

export interface FormulaRefTextSegment {
  text: string;
  color?: string;
}

export interface EditorSessionState {
  activeSheetId: string;
  editCursorPos: number;
  editValidationError: string | null;
  editValidationMessageCode: DataValidationMessageCode | null;
  editValidationSourceError: DataValidationSourceError | null;
  dataValidationFeedback: SpreadsheetDataValidationFeedbackReadModel | null;
  editingSheetId: string | null;
  editValue: string;
  editingCell: CellCoord | null;
  editorSelectionEnd: number;
  editorSelectionStart: number;
  formulaAutocompleteIndex: number;
  formulaRefAnchor: CellCoord | null;
  formulaRefCurrent: CellCoord | null;
  formulaRefInsertPos: number;
  formulaRefLength: number;
  formulaRefSheetId: string | null;
  formulaSignatureOptionIndex: number;
  selection: SelectionState;
}

export type EditorSessionStatePatch = Partial<EditorSessionState>;

export interface EditorSessionContext {
  buildSelectionState(anchor: CellCoord, extent: CellCoord, sheetId?: string): SelectionState;
  dismissClipboardOverlay(): void;
  engine: SpreadsheetEngine;
  getState(): EditorSessionState;
  moveActiveCellBy(dRow: number, dCol: number): void;
  setSelectionFocus(coord: CellCoord, sheetId?: string): CellCoord;
  setState(partial: EditorSessionStatePatch): void;
  tabWithinActiveTable(backwards: boolean): boolean;
  withDocumentHistory(action: () => void): void;
  withDocumentHistoryResult<T>(
    action: () => T,
    shouldRecord?: (result: T) => boolean,
  ): T;
  withCellInputHistoryResult<T>(
    sheetId: string,
    row: number,
    col: number,
    action: () => T,
    shouldRecord?: (result: T) => boolean,
  ): T;
}

export interface SpreadsheetEditorSessionApi {
  applyFormulaAutocomplete(index?: number): boolean;
  applyFormulaSignatureOption(value: string): boolean;
  cancelEdit(): void;
  commitEdit(): boolean;
  commitEditAndMove(dRow: number, dCol: number): boolean;
  dismissFormulaAutocomplete(): void;
  doubleClickCell(coord: CellCoord): boolean;
  dispatch(command: unknown): SpreadsheetEditorCommandResult;
  execute(command: SpreadsheetEditorCommand): SpreadsheetEditorCommandResult;
  finishFormulaRef(): void;
  focusEditor(start?: number, end?: number): void;
  getFormulaArgumentSeparator(): string;
  getFormulaAssistModel(): FormulaAssistModel;
  getFormulaAssistState(): FormulaAssistState;
  getFormulaAutocompleteResult(): FormulaAutocompleteResult | null;
  getFormulaBarDisplayValue(): string;
  getFormulaRefs(): FormulaRef[];
  getFormulaRefTextSegments(refs?: readonly FormulaRef[]): FormulaRefTextSegment[];
  getFormulaSignatureHelpResult(): FormulaSignatureHelpResult | null;
  getFormulaSignatureOptionState(preferredIndex?: number): FormulaSignatureOptionState | null;
  handleFormulaAssistKey(input: FormulaAssistKeyInput): boolean;
  insertFormulaRef(coord: CellCoord): void;
  insertText(text: string): void;
  isAtRefInsertPoint(): boolean;
  isFormulaMode(): boolean;
  moveFormulaRef(dRow: number, dCol: number, extend: boolean): void;
  resetFormulaAssist(): void;
  resolveFormulaSignatureOptionIndex(
    help: FormulaSignatureHelpResult,
    preferredIndex?: number,
    input?: string,
  ): number | null;
  setEditValue(value: string): void;
  setEditorSelection(
    start: number,
    end?: number,
    preserveFormulaAutocomplete?: boolean,
  ): void;
  setFormulaAutocompleteIndex(index: number): void;
  setFormulaSignatureOptionIndex(index: number): void;
  startEditing(initialValue?: string): void;
  extendFormulaRef(coord: CellCoord): void;
}

export class EditorSessionFacet implements SpreadsheetEditorSessionApi {
  constructor(private readonly context: EditorSessionContext) {}

  applyFormulaAutocomplete(index: number = this.context.getState().formulaAutocompleteIndex): boolean {
    if (index < 0) return false;

    const result = this.getFormulaAutocompleteResult();
    if (!result || result.suggestions.length === 0) return false;

    const suggestionIndex = Math.max(0, Math.min(result.suggestions.length - 1, index));
    const suggestion = result.suggestions[suggestionIndex];
    if (!suggestion) return false;

    const applied = applyFormulaAutocompleteSuggestion(
      this.context.getState().editValue,
      suggestion,
      result,
    );
    this.context.setState({
      editValue: applied.value,
      editValidationError: null,
      editValidationSourceError: null,
      editorSelectionStart: applied.cursor,
      editorSelectionEnd: applied.cursor,
      editCursorPos: applied.cursor,
      ...this.resetFormulaRefState(),
      ...this.resetFormulaAssistState(),
    });
    if (suggestion.continueAutocomplete && this.getFormulaAutocompleteResult()) {
      this.context.setState({
        formulaAutocompleteIndex: 0,
        formulaSignatureOptionIndex: -1,
      });
    }
    return true;
  }

  applyFormulaSignatureOption(value: string): boolean {
    const help = this.getFormulaSignatureHelpResult();
    if (!help || help.activeParameterIndex === null) return false;

    const activeParameter = help.signature.parameters[help.activeParameterIndex];
    if (!activeParameter?.options?.some((option) => option.value === value)) {
      return false;
    }

    const applied = applyFormulaSignatureHelpOption(
      this.context.getState().editValue,
      help,
      value,
    );
    this.context.setState({
      editValue: applied.value,
      editValidationError: null,
      editValidationSourceError: null,
      editorSelectionStart: applied.cursor,
      editorSelectionEnd: applied.cursor,
      editCursorPos: applied.cursor,
      ...this.resetFormulaRefState(),
      ...this.resetFormulaAssistState(),
    });
    return true;
  }

  cancelEdit(): void {
    const targetSheetId =
      this.context.getState().editingSheetId ?? this.context.getState().activeSheetId;
    this.context.setState(this.resetEditingState(targetSheetId));
  }

  commitEdit(): boolean {
    const { editingCell, editValue, editingSheetId, activeSheetId } = this.context.getState();
    if (!editingCell) return false;

    if (this.context.getState().formulaRefAnchor) {
      this.finishFormulaRef();
    }

    const targetSheetId = editingSheetId ?? activeSheetId;
    const result = this.context.withCellInputHistoryResult(
      targetSheetId,
      editingCell.row,
      editingCell.col,
      () => this.context.engine.setCellInput(
        targetSheetId,
        editingCell.row,
        editingCell.col,
        editValue,
      ),
      (next) => next.ok,
    );
    if (!result.ok) {
      this.context.setState({
        dataValidationFeedback: null,
        editValidationError: result.error.message,
        editValidationMessageCode: result.error.code === "dataValidation"
          ? result.error.messageCode ?? null
          : null,
        editValidationSourceError: result.error.code === "dataValidation"
          ? result.error.sourceError ?? null
          : null,
      });
      return false;
    }

    this.context.setSelectionFocus(editingCell, targetSheetId);
    const warning = result.warning;
    this.context.setState({
      ...this.resetEditingState(targetSheetId),
      selection: this.context.buildSelectionState(editingCell, editingCell, targetSheetId),
      ...(warning ? { dataValidationFeedback: this.createValidationFeedback(warning) } : {}),
    });
    return true;
  }

  commitEditAndMove(dRow: number, dCol: number): boolean {
    if (!this.context.getState().editingCell) return false;
    if (!this.commitEdit()) return false;
    if (dRow === 0 && dCol !== 0 && this.context.tabWithinActiveTable(dCol < 0)) {
      return true;
    }
    this.context.moveActiveCellBy(dRow, dCol);
    return true;
  }

  dismissFormulaAutocomplete(): void {
    this.context.setState(this.resetFormulaAutocompleteState());
  }

  doubleClickCell(coord: CellCoord): boolean {
    if (this.context.getState().editingCell && !this.commitEdit()) return false;
    const nextActiveCell = this.context.setSelectionFocus(coord);
    this.context.setState({
      selection: this.context.buildSelectionState(nextActiveCell, nextActiveCell),
    });
    this.startEditing();
    return true;
  }

  execute(command: SpreadsheetEditorCommand): SpreadsheetEditorCommandResult {
    switch (command.kind) {
      case "applyFormulaAutocomplete": {
        const applied = command.index === undefined
          ? this.applyFormulaAutocomplete()
          : this.applyFormulaAutocomplete(command.index);
        if (applied) {
          this.context.dismissClipboardOverlay();
        }
        return { handled: applied };
      }
      case "applyFormulaSignatureOption": {
        const applied = this.applyFormulaSignatureOption(command.value);
        if (applied) {
          this.context.dismissClipboardOverlay();
        }
        return { handled: applied };
      }
      case "commitEdit":
        if (!this.context.getState().editingCell) return { handled: false };
        this.commitEdit();
        this.context.dismissClipboardOverlay();
        return { handled: true };
      case "doubleClickCell":
        if (!this.doubleClickCell(command.coord)) return { handled: false };
        this.context.dismissClipboardOverlay();
        return { handled: true };
      case "handleFormulaAssistKey": {
        const handled = this.handleFormulaAssistKey({ key: command.key });
        if (handled && (command.key === "Enter" || command.key === "Tab")) {
          this.context.dismissClipboardOverlay();
        }
        return { handled };
      }
      case "setEditorSelection": {
        const state = this.context.getState();
        if (!state.editingCell) return { handled: false };
        const end = command.end ?? command.start;
        if (
          state.editorSelectionStart === command.start
          && state.editorSelectionEnd === end
        ) {
          return { handled: false };
        }
        this.setEditorSelection(
          command.start,
          end,
          command.preserveFormulaAutocomplete === true,
        );
        this.context.dismissClipboardOverlay();
        return { handled: true };
      }
      case "setFormulaAutocompleteIndex":
        this.setFormulaAutocompleteIndex(command.index);
        return { handled: true };
      case "setFormulaSignatureOptionIndex":
        this.setFormulaSignatureOptionIndex(command.index);
        return { handled: true };
      case "startEditing":
        this.startEditing(command.initialValue);
        this.context.dismissClipboardOverlay();
        return { handled: true };
      case "updateEditValue": {
        if (!this.context.getState().editingCell) {
          if (!command.startIfNotEditing) return { handled: false };
          this.startEditing(command.value);
        } else {
          this.setEditValue(command.value);
        }
        this.setEditorSelection(
          command.selectionStart,
          command.selectionEnd ?? command.selectionStart,
          true,
        );
        this.setFormulaAutocompleteIndex(0);
        this.context.dismissClipboardOverlay();
        return { handled: true };
      }
    }
  }

  dispatch(command: unknown): SpreadsheetEditorCommandResult {
    if (!isSpreadsheetEditorCommand(command)) return { handled: false };
    return this.execute(command);
  }

  finishFormulaRef(): void {
    this.context.setState({
      formulaRefAnchor: null,
      formulaRefCurrent: null,
      formulaRefSheetId: null,
      editorSelectionStart: this.context.getState().editCursorPos,
      editorSelectionEnd: this.context.getState().editCursorPos,
      ...this.resetFormulaAssistState(),
    });
  }

  focusEditor(start?: number, end?: number): void {
    const fallback = this.context.getState().editCursorPos;
    this.setEditorSelectionState(start ?? fallback, end ?? start ?? fallback);
  }

  getFormulaArgumentSeparator(): string {
    const settings = this.context.engine.getSettings();
    return resolveFormulaDialect({
      locale: this.context.engine.getLocale(),
      functionLanguage: settings.functionLanguage,
      decimalSeparator: settings.decimalSeparator,
    }).argumentSeparator;
  }

  getFormulaAssistModel(): FormulaAssistModel {
    const {
      autocompleteIndex,
      signatureOptionIndex,
    } = this.getFormulaAssistState();
    const autocompleteResult = autocompleteIndex >= 0
      ? this.getFormulaAutocompleteResult()
      : null;
    const signatureHelpResult = this.getFormulaSignatureHelpResult();

    return {
      argumentSeparator: this.getFormulaArgumentSeparator(),
      autocomplete: {
        activeIndex: autocompleteResult
          ? Math.max(
              0,
              Math.min(autocompleteIndex, autocompleteResult.suggestions.length - 1),
            )
          : 0,
        result: autocompleteResult,
      },
      signatureHelp: {
        activeOptionIndex: signatureHelpResult
          ? this.resolveFormulaSignatureOptionIndex(
              signatureHelpResult,
              signatureOptionIndex,
            ) ?? -1
          : -1,
        result: signatureHelpResult,
      },
    };
  }

  getFormulaAssistState(): FormulaAssistState {
    const state = this.context.getState();
    return {
      autocompleteIndex: state.formulaAutocompleteIndex,
      signatureOptionIndex: state.formulaSignatureOptionIndex,
    };
  }

  getFormulaAutocompleteResult(): FormulaAutocompleteResult | null {
    const state = this.context.getState();
    if (!this.canShowFormulaAssist()) return null;
    return getFormulaAutocomplete(
      state.editValue,
      state.editorSelectionEnd,
      this.getFormulaAssistOptions(),
    );
  }

  getFormulaBarDisplayValue(): string {
    const state = this.context.getState();
    if (state.editingCell) {
      return state.editValue;
    }

    const { activeCell } = state.selection;
    const cell = this.context.engine.getCellData(
      state.activeSheetId,
      activeCell.row,
      activeCell.col,
    );

    if (cell?.input === "") {
      return cellValueToClipboardText(cell.value);
    }

    const settings = this.context.engine.getSettings();
    return getLocalizedCellEditorInput(
      cell,
      this.context.engine.getLocale(),
      settings.dateOrderPreference,
      settings.decimalSeparator,
      settings.functionLanguage,
      this.context.engine.getFormulaFunctionRegistry(),
    );
  }

  getFormulaRefs(): FormulaRef[] {
    const state = this.context.getState();
    if (!state.editingCell) return [];

    const formula = getFormulaExpression(state.editValue);
    if (formula === null) return [];

    const document = this.context.engine.getState();
    const namedRanges = this.context.engine.getNamedRanges();
    const options = this.getFormulaAssistOptions();
    const currentSheetId = state.editingSheetId ?? state.activeSheetId;
    const currentCell = state.editingCell ?? undefined;
    const workbookName = this.context.engine.getWorkbookName();
    return extractFormulaRefs(formula, {
      locale: options.locale,
      decimalSeparator: options.decimalSeparator,
      resolveDefinedName(name, qualifier) {
        const namedRange = qualifier
          ? resolveQualifiedNamedRange(
              namedRanges,
              name,
              qualifier,
              document.sheets as Record<string, Worksheet>,
              workbookName,
            )
          : resolveNamedRange(namedRanges, name, currentSheetId);
        if (!namedRange || namedRange.referenceError || namedRange.refersTo) return undefined;

        const sheet = document.sheets[namedRange.sheetId];
        if (!sheet) return undefined;

        const cells: CellCoord[] = [];
        for (let row = namedRange.start.row; row <= namedRange.end.row; row += 1) {
          for (let col = namedRange.start.col; col <= namedRange.end.col; col += 1) {
            cells.push({ row, col });
          }
        }

        return {
          cells,
          sheet: sheet.name,
        };
      },
      resolveStructuredReference(reference) {
        return resolveStructuredReferenceHighlightRef(
          reference,
          document,
          currentSheetId,
          currentCell,
        );
      },
    });
  }

  getFormulaRefTextSegments(refs?: readonly FormulaRef[]): FormulaRefTextSegment[] {
    const state = this.context.getState();
    const formula = getFormulaInputParts(state.editValue);
    const formulaRefs = refs ?? this.getFormulaRefs();
    if (!formula || formulaRefs.length === 0) {
      return [{ text: state.editValue }];
    }

    const segments: FormulaRefTextSegment[] = [];
    const body = formula.expression;
    let pos = 0;

    if (formula.prefixIndex > 0) {
      segments.push({ text: state.editValue.slice(0, formula.prefixIndex) });
    }
    segments.push({ text: formula.prefix });

    for (const ref of formulaRefs) {
      if (ref.start > pos) {
        segments.push({ text: body.slice(pos, ref.start) });
      }
      segments.push({ text: ref.label, color: ref.color });
      pos = ref.end;
    }
    if (pos < body.length) {
      segments.push({ text: body.slice(pos) });
    }

    return segments;
  }

  getFormulaSignatureHelpResult(): FormulaSignatureHelpResult | null {
    const state = this.context.getState();
    if (!this.canShowFormulaAssist()) return null;
    return getFormulaSignatureHelp(
      state.editValue,
      state.editorSelectionEnd,
      this.getFormulaAssistOptions(),
    );
  }

  getFormulaSignatureOptionState(preferredIndex?: number): FormulaSignatureOptionState | null {
    const help = this.getFormulaSignatureHelpResult();
    if (!help || help.activeParameterIndex === null) return null;

    const activeIndex = this.resolveFormulaSignatureOptionIndex(help, preferredIndex);
    if (activeIndex === null) return null;

    const options = help.signature.parameters[help.activeParameterIndex]?.options ?? [];
    if (options.length === 0) return null;

    return {
      help,
      options,
      activeIndex,
    };
  }

  handleFormulaAssistKey(input: FormulaAssistKeyInput): boolean {
    const { autocompleteIndex, signatureOptionIndex } = this.getFormulaAssistState();
    const autocompleteResult = autocompleteIndex >= 0
      ? this.getFormulaAutocompleteResult()
      : null;

    if (autocompleteResult && autocompleteResult.suggestions.length > 0) {
      switch (input.key) {
        case "ArrowDown":
          this.setFormulaAutocompleteIndex(
            (autocompleteIndex + 1) % autocompleteResult.suggestions.length,
          );
          return true;
        case "ArrowUp":
          this.setFormulaAutocompleteIndex(
            (
              autocompleteIndex
              + autocompleteResult.suggestions.length
              - 1
            ) % autocompleteResult.suggestions.length,
          );
          return true;
        case "Enter":
        case "Tab":
          return this.applyFormulaAutocomplete();
        case "Escape":
          this.dismissFormulaAutocomplete();
          return true;
        default:
          return false;
      }
    }

    const optionState = this.getFormulaSignatureOptionState(signatureOptionIndex);
    if (!optionState) return false;

    switch (input.key) {
      case "ArrowDown":
        this.setFormulaSignatureOptionIndex(
          (optionState.activeIndex + 1) % optionState.options.length,
        );
        return true;
      case "ArrowUp":
        this.setFormulaSignatureOptionIndex(
          (
            optionState.activeIndex
            + optionState.options.length
            - 1
          ) % optionState.options.length,
        );
        return true;
      case "Enter":
      case "Tab":
        return this.applyFormulaSignatureOption(
          optionState.options[optionState.activeIndex]?.value ?? "",
        );
      default:
        return false;
    }
  }

  insertFormulaRef(coord: CellCoord): void {
    const state = this.context.getState();
    const target = this.context.engine.getResolvedCoord(state.activeSheetId, coord);
    const label = this.makeRefLabel(target, state.activeSheetId);
    const edit = startFormulaReferenceEdit({
      value: state.editValue,
      label,
      selectionStart: state.editCursorPos,
      target,
      sheetId: state.activeSheetId,
      activeState: this.getFormulaReferenceEditState(),
    });

    this.context.setState({
      editValue: edit.value,
      editValidationError: null,
      editValidationSourceError: null,
      editCursorPos: edit.cursor,
      ...this.toRuntimeFormulaRefState(edit.referenceState),
      editorSelectionStart: edit.cursor,
      editorSelectionEnd: edit.cursor,
      ...this.resetFormulaAssistState(),
    });
  }

  insertText(text: string): void {
    const state = this.context.getState();
    if (!state.editingCell) {
      this.startEditing(text);
      return;
    }

    if (state.formulaRefAnchor) {
      this.finishFormulaRef();
    }

    const latestState = this.context.getState();
    const { start, end } = this.clampSelection(
      latestState.editorSelectionStart,
      latestState.editorSelectionEnd,
    );
    const nextValue =
      latestState.editValue.slice(0, start) +
      text +
      latestState.editValue.slice(end);
    const nextPos = start + text.length;

    this.context.setState({
      editValue: nextValue,
      editValidationError: null,
      editValidationSourceError: null,
      editorSelectionStart: nextPos,
      editorSelectionEnd: nextPos,
      editCursorPos: nextPos,
      ...this.resetFormulaAssistState(),
    });
  }

  isAtRefInsertPoint(): boolean {
    const state = this.context.getState();
    if (state.formulaRefAnchor) return true;
    if (state.editCursorPos !== state.editValue.length) return false;
    if (state.editValue.length === 0) return false;
    const lastChar = state.editValue[state.editValue.length - 1];
    return (`=+-*/(&><:${this.getFormulaArgumentSeparator()}`).includes(lastChar);
  }

  isFormulaMode(): boolean {
    const state = this.context.getState();
    return state.editingCell !== null && isFormulaInput(state.editValue);
  }

  moveFormulaRef(dRow: number, dCol: number, extend: boolean): void {
    const state = this.context.getState();
    const { rows, cols } = this.context.engine.getState().config;
    const from = state.formulaRefCurrent ?? state.editingCell;
    if (!from) return;

    const refSheetId = state.formulaRefSheetId ?? state.activeSheetId;
    const target = this.context.engine.getResolvedCoord(refSheetId, {
      row: Math.max(0, Math.min(rows - 1, from.row + dRow)),
      col: Math.max(0, Math.min(cols - 1, from.col + dCol)),
    });

    if (!state.formulaRefAnchor) {
      this.insertFormulaRef(target);
      return;
    }

    if (extend) {
      this.extendFormulaRef(target);
      return;
    }

    const label = this.makeRefLabel(target, refSheetId);
    const edit = startFormulaReferenceEdit({
      value: state.editValue,
      label,
      selectionStart: state.editCursorPos,
      target,
      sheetId: refSheetId,
      activeState: this.getFormulaReferenceEditState(),
    });

    this.context.setState({
      editValue: edit.value,
      editValidationError: null,
      editValidationSourceError: null,
      editCursorPos: edit.cursor,
      ...this.toRuntimeFormulaRefState(edit.referenceState),
      editorSelectionStart: edit.cursor,
      editorSelectionEnd: edit.cursor,
      ...this.resetFormulaAssistState(),
    });
  }

  resetFormulaAssist(): void {
    this.context.setState(this.resetFormulaAssistState());
  }

  resolveFormulaSignatureOptionIndex(
    help: FormulaSignatureHelpResult,
    preferredIndex?: number,
    input?: string,
  ): number | null {
    return resolveFormulaSignatureOptionIndexValue(
      input ?? this.context.getState().editValue,
      help,
      preferredIndex ?? -1,
    );
  }

  setEditValue(value: string): void {
    const state = this.context.getState();
    if (!state.editingCell) return;

    if (state.formulaRefAnchor) {
      this.finishFormulaRef();
    }

    const latestState = this.context.getState();
    const nextEnd = Math.min(latestState.editorSelectionEnd, value.length);
    const nextStart = Math.min(latestState.editorSelectionStart, nextEnd);
    this.context.setState({
      editValue: value,
      editValidationError: null,
      editValidationSourceError: null,
      editorSelectionStart: nextStart,
      editorSelectionEnd: nextEnd,
      editCursorPos: nextEnd,
      ...this.resetFormulaAssistState(),
    });
  }

  setEditorSelection(
    start: number,
    end: number = start,
    preserveFormulaAutocomplete = false,
  ): void {
    if (!this.context.getState().editingCell) return;
    this.setEditorSelectionState(start, end, preserveFormulaAutocomplete);
  }

  setFormulaAutocompleteIndex(index: number): void {
    this.context.setState({
      formulaAutocompleteIndex: Math.max(0, index),
      formulaSignatureOptionIndex: -1,
    });
  }

  setFormulaSignatureOptionIndex(index: number): void {
    this.context.setState({
      formulaSignatureOptionIndex: Math.max(0, index),
      formulaAutocompleteIndex: -1,
    });
  }

  startEditing(initialValue?: string): void {
    const state = this.context.getState();
    const { activeCell } = state.selection;
    const sheet = this.context.engine.getSheet(state.activeSheetId);
    const cell = sheet?.cells[cellKey(activeCell.row, activeCell.col)];
    const value = initialValue ?? getLocalizedCellEditorInput(
      cell,
      this.context.engine.getLocale(),
      this.context.engine.getDateOrderPreference(),
      this.context.engine.getSettings().decimalSeparator,
      this.context.engine.getFunctionLanguage(),
      this.context.engine.getFormulaFunctionRegistry(),
    );

    this.context.setState({
      editingCell: activeCell,
      editingSheetId: state.activeSheetId,
      editValue: value,
      editValidationError: null,
      editValidationSourceError: null,
      dataValidationFeedback: null,
      editCursorPos: value.length,
      ...this.resetFormulaRefState(),
      ...this.resetFormulaAssistState(),
      editorSelectionStart: value.length,
      editorSelectionEnd: value.length,
    });
  }

  extendFormulaRef(coord: CellCoord): void {
    const state = this.context.getState();
    if (!state.formulaRefAnchor) return;

    const refSheetId = state.formulaRefSheetId ?? state.activeSheetId;
    const anchor = state.formulaRefAnchor;
    const target = this.context.engine.getResolvedCoord(refSheetId, coord);
    const refText =
      anchor.row === target.row && anchor.col === target.col
        ? this.makeRefLabel(anchor, refSheetId)
        : this.makeRangeLabel(anchor, target, refSheetId);
    const edit = replaceFormulaReferenceEdit({
      value: state.editValue,
      label: refText,
      state: this.getFormulaReferenceEditState(),
      current: target,
    });
    if (!edit) return;

    this.context.setState({
      editValue: edit.value,
      editValidationError: null,
      editValidationSourceError: null,
      editCursorPos: edit.cursor,
      ...this.toRuntimeFormulaRefState(edit.referenceState),
      editorSelectionStart: edit.cursor,
      editorSelectionEnd: edit.cursor,
      ...this.resetFormulaAssistState(),
    });
  }

  private makeRefLabel(coord: CellCoord, refSheetId: string): string {
    const state = this.context.getState();
    const pivotReference = buildPivotTableFormulaReferenceLabel(
      this.context.engine,
      refSheetId,
      coord.row,
      coord.col,
      state.editingSheetId,
    );
    if (pivotReference) return pivotReference;

    const document = this.context.engine.getState();
    return buildFormulaReferenceLabel(coord, refSheetId, {
      sheets: document.sheets,
      namedRanges: this.context.engine.getNamedRanges(),
      tables: this.context.engine.getTables(),
      editingSheetId: state.editingSheetId,
      editingCell: state.editingCell,
    });
  }

  private makeRangeLabel(anchor: CellCoord, end: CellCoord, refSheetId: string): string {
    const state = this.context.getState();
    const document = this.context.engine.getState();
    return buildFormulaRangeReferenceLabel(anchor, end, refSheetId, {
      sheets: document.sheets,
      namedRanges: document.namedRanges,
      tables: this.context.engine.getTables(),
      editingSheetId: state.editingSheetId,
      editingCell: state.editingCell,
    });
  }

  private getFormulaReferenceEditState(): FormulaReferenceEditState {
    const state = this.context.getState();
    return {
      anchor: state.formulaRefAnchor ? { ...state.formulaRefAnchor } : null,
      current: state.formulaRefCurrent ? { ...state.formulaRefCurrent } : null,
      sheetId: state.formulaRefSheetId,
      refStart: state.formulaRefInsertPos,
      refLength: state.formulaRefLength,
    };
  }

  private toRuntimeFormulaRefState(state: FormulaReferenceEditState): Pick<
    EditorSessionState,
    | "formulaRefAnchor"
    | "formulaRefCurrent"
    | "formulaRefSheetId"
    | "formulaRefInsertPos"
    | "formulaRefLength"
  > {
    return {
      formulaRefAnchor: state.anchor ? { ...state.anchor } : null,
      formulaRefCurrent: state.current ? { ...state.current } : null,
      formulaRefSheetId: state.sheetId,
      formulaRefInsertPos: state.refStart,
      formulaRefLength: state.refLength,
    };
  }

  private clampSelection(start: number, end: number): { start: number; end: number } {
    const length = this.context.getState().editValue.length;
    const min = Math.max(0, Math.min(start, end, length));
    const max = Math.max(0, Math.min(Math.max(start, end), length));
    return { start: min, end: max };
  }

  private setEditorSelectionState(
    start: number,
    end: number,
    preserveFormulaAutocomplete = false,
  ): void {
    const next = this.clampSelection(start, end);
    this.context.setState({
      editorSelectionStart: next.start,
      editorSelectionEnd: next.end,
      editCursorPos: next.end,
      ...(preserveFormulaAutocomplete
        ? this.resetFormulaSignatureOptionState()
        : this.resetFormulaAssistState()),
    });
  }

  private resetFormulaRefState(): Pick<
    EditorSessionState,
    | "formulaRefAnchor"
    | "formulaRefCurrent"
    | "formulaRefSheetId"
    | "formulaRefInsertPos"
    | "formulaRefLength"
  > {
    return {
      formulaRefAnchor: null,
      formulaRefCurrent: null,
      formulaRefSheetId: null,
      formulaRefInsertPos: 0,
      formulaRefLength: 0,
    };
  }

  private resetEditingState(targetSheetId: string): Pick<
    EditorSessionState,
    | "activeSheetId"
    | "editingCell"
    | "editingSheetId"
    | "editValue"
    | "editValidationError"
    | "editValidationMessageCode"
    | "editValidationSourceError"
    | "dataValidationFeedback"
    | "editCursorPos"
    | "formulaRefAnchor"
    | "formulaRefCurrent"
    | "formulaRefSheetId"
    | "formulaRefInsertPos"
    | "formulaRefLength"
    | "editorSelectionStart"
    | "editorSelectionEnd"
    | "formulaAutocompleteIndex"
    | "formulaSignatureOptionIndex"
  > {
    return {
      activeSheetId: targetSheetId,
      editingCell: null,
      editingSheetId: null,
      editValue: "",
      editValidationError: null,
      editValidationMessageCode: null,
      editValidationSourceError: null,
      dataValidationFeedback: null,
      editCursorPos: 0,
      ...this.resetFormulaRefState(),
      ...this.resetFormulaAssistState(),
      editorSelectionStart: 0,
      editorSelectionEnd: 0,
    };
  }

  private createValidationFeedback(warning: DataValidationWarning) {
    return {
      kind: "warning" as const,
      message: warning.message,
      sheetId: warning.sheetId,
      coord: { ...warning.coord },
      ...(warning.messageCode ? { messageCode: warning.messageCode } : {}),
      ...(warning.sourceError ? { sourceError: warning.sourceError } : {}),
    };
  }

  private getFormulaAssistOptions() {
    const state = this.context.getState();
    const document = this.context.engine.getState();
    const settings = this.context.engine.getSettings();
    return {
      locale: this.context.engine.getLocale() ?? settings.locale,
      functionLanguage: settings.functionLanguage,
      decimalSeparator: settings.decimalSeparator,
      namedRanges: document.namedRanges,
      sheetNames: Object.fromEntries(
        Object.entries(document.sheets).map(([sheetId, sheet]) => [sheetId, sheet.name]),
      ),
      tables: this.context.engine.getTables(),
      currentSheetId: state.editingSheetId ?? state.activeSheetId,
      currentCell: state.editingCell,
      functionRegistry: this.context.engine.getFormulaFunctionRegistry(),
    };
  }

  private canShowFormulaAssist(): boolean {
    const state = this.context.getState();
    return (
      state.editingCell !== null
      && !state.formulaRefAnchor
      && state.editorSelectionStart === state.editorSelectionEnd
    );
  }

  private resetFormulaAutocompleteState(): Pick<
    EditorSessionState,
    "formulaAutocompleteIndex"
  > {
    return {
      formulaAutocompleteIndex: -1,
    };
  }

  private resetFormulaSignatureOptionState(): Pick<
    EditorSessionState,
    "formulaSignatureOptionIndex"
  > {
    return {
      formulaSignatureOptionIndex: -1,
    };
  }

  private resetFormulaAssistState(): Pick<
    EditorSessionState,
    "formulaAutocompleteIndex" | "formulaSignatureOptionIndex"
  > {
    return {
      ...this.resetFormulaAutocompleteState(),
      ...this.resetFormulaSignatureOptionState(),
    };
  }
}

function isSpreadsheetEditorCommand(
  command: unknown,
): command is SpreadsheetEditorCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) {
    return false;
  }

  if (command.kind === "applyFormulaAutocomplete") {
    return !("index" in command)
      || command.index === undefined
      || isFiniteNumber(command.index);
  }
  if (command.kind === "applyFormulaSignatureOption" && "value" in command) {
    return typeof command.value === "string";
  }
  if (command.kind === "commitEdit") {
    return true;
  }
  if (command.kind === "doubleClickCell" && "coord" in command) {
    return isCellCoord(command.coord);
  }
  if (command.kind === "handleFormulaAssistKey" && "key" in command) {
    return typeof command.key === "string";
  }
  if (command.kind === "startEditing") {
    return !("initialValue" in command)
      || command.initialValue === undefined
      || typeof command.initialValue === "string";
  }
  if (command.kind === "setFormulaAutocompleteIndex" && "index" in command) {
    return isFiniteNumber(command.index);
  }
  if (command.kind === "setFormulaSignatureOptionIndex" && "index" in command) {
    return isFiniteNumber(command.index);
  }
  if (command.kind === "setEditorSelection" && "start" in command) {
    return isFiniteNumber(command.start)
      && (!("end" in command) || command.end === undefined || isFiniteNumber(command.end))
      && (
        !("preserveFormulaAutocomplete" in command)
        || command.preserveFormulaAutocomplete === undefined
        || typeof command.preserveFormulaAutocomplete === "boolean"
      );
  }
  if (
    command.kind === "updateEditValue"
    && "value" in command
    && "selectionStart" in command
  ) {
    return typeof command.value === "string"
      && isFiniteNumber(command.selectionStart)
      && (
        !("selectionEnd" in command)
        || command.selectionEnd === undefined
        || isFiniteNumber(command.selectionEnd)
      )
      && (
        !("startIfNotEditing" in command)
        || command.startIfNotEditing === undefined
        || typeof command.startIfNotEditing === "boolean"
      );
  }

  return false;
}

function isFiniteNumber(value: unknown): value is number {
  return typeof value === "number" && Number.isFinite(value);
}

function isCellCoord(value: unknown): value is CellCoord {
  return !!value
    && typeof value === "object"
    && "row" in value
    && "col" in value
    && isFiniteNumber(value.row)
    && isFiniteNumber(value.col);
}

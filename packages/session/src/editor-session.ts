import type { CellCoord } from "@msheet/core/types";
import type {
  FormulaAutocompleteResult,
  FormulaRef,
  FormulaSignatureHelpResult,
} from "@msheet/formula-language";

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

export interface EditorSessionContext {
  applyFormulaAutocomplete(index?: number): boolean;
  applyFormulaSignatureOption(value: string): boolean;
  cancelEdit(): void;
  commitEdit(): void;
  commitEditAndMove(dRow: number, dCol: number): void;
  dismissFormulaAutocomplete(): void;
  doubleClickCell(coord: CellCoord): void;
  executeCommand(command: SpreadsheetEditorCommand): SpreadsheetEditorCommandResult;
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
  isCommand(command: unknown): command is SpreadsheetEditorCommand;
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

export interface SpreadsheetEditorSessionApi {
  applyFormulaAutocomplete(index?: number): boolean;
  applyFormulaSignatureOption(value: string): boolean;
  cancelEdit(): void;
  commitEdit(): void;
  commitEditAndMove(dRow: number, dCol: number): void;
  dismissFormulaAutocomplete(): void;
  doubleClickCell(coord: CellCoord): void;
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

  applyFormulaAutocomplete(index?: number): boolean {
    return this.context.applyFormulaAutocomplete(index);
  }

  applyFormulaSignatureOption(value: string): boolean {
    return this.context.applyFormulaSignatureOption(value);
  }

  cancelEdit(): void {
    this.context.cancelEdit();
  }

  commitEdit(): void {
    this.context.commitEdit();
  }

  commitEditAndMove(dRow: number, dCol: number): void {
    this.context.commitEditAndMove(dRow, dCol);
  }

  dismissFormulaAutocomplete(): void {
    this.context.dismissFormulaAutocomplete();
  }

  doubleClickCell(coord: CellCoord): void {
    this.context.doubleClickCell(coord);
  }

  execute(command: SpreadsheetEditorCommand): SpreadsheetEditorCommandResult {
    return this.context.executeCommand(command);
  }

  dispatch(command: unknown): SpreadsheetEditorCommandResult {
    if (!this.context.isCommand(command)) return { handled: false };
    return this.execute(command);
  }

  finishFormulaRef(): void {
    this.context.finishFormulaRef();
  }

  focusEditor(start?: number, end?: number): void {
    this.context.focusEditor(start, end);
  }

  getFormulaArgumentSeparator(): string {
    return this.context.getFormulaArgumentSeparator();
  }

  getFormulaAssistModel(): FormulaAssistModel {
    return this.context.getFormulaAssistModel();
  }

  getFormulaAssistState(): FormulaAssistState {
    return this.context.getFormulaAssistState();
  }

  getFormulaAutocompleteResult(): FormulaAutocompleteResult | null {
    return this.context.getFormulaAutocompleteResult();
  }

  getFormulaBarDisplayValue(): string {
    return this.context.getFormulaBarDisplayValue();
  }

  getFormulaRefs(): FormulaRef[] {
    return this.context.getFormulaRefs();
  }

  getFormulaRefTextSegments(refs?: readonly FormulaRef[]): FormulaRefTextSegment[] {
    return this.context.getFormulaRefTextSegments(refs);
  }

  getFormulaSignatureHelpResult(): FormulaSignatureHelpResult | null {
    return this.context.getFormulaSignatureHelpResult();
  }

  getFormulaSignatureOptionState(preferredIndex?: number): FormulaSignatureOptionState | null {
    return this.context.getFormulaSignatureOptionState(preferredIndex);
  }

  handleFormulaAssistKey(input: FormulaAssistKeyInput): boolean {
    return this.context.handleFormulaAssistKey(input);
  }

  insertFormulaRef(coord: CellCoord): void {
    this.context.insertFormulaRef(coord);
  }

  insertText(text: string): void {
    this.context.insertText(text);
  }

  isAtRefInsertPoint(): boolean {
    return this.context.isAtRefInsertPoint();
  }

  isFormulaMode(): boolean {
    return this.context.isFormulaMode();
  }

  moveFormulaRef(dRow: number, dCol: number, extend: boolean): void {
    this.context.moveFormulaRef(dRow, dCol, extend);
  }

  resetFormulaAssist(): void {
    this.context.resetFormulaAssist();
  }

  resolveFormulaSignatureOptionIndex(
    help: FormulaSignatureHelpResult,
    preferredIndex?: number,
    input?: string,
  ): number | null {
    return this.context.resolveFormulaSignatureOptionIndex(help, preferredIndex, input);
  }

  setEditValue(value: string): void {
    this.context.setEditValue(value);
  }

  setEditorSelection(
    start: number,
    end: number = start,
    preserveFormulaAutocomplete = false,
  ): void {
    this.context.setEditorSelection(start, end, preserveFormulaAutocomplete);
  }

  setFormulaAutocompleteIndex(index: number): void {
    this.context.setFormulaAutocompleteIndex(index);
  }

  setFormulaSignatureOptionIndex(index: number): void {
    this.context.setFormulaSignatureOptionIndex(index);
  }

  startEditing(initialValue?: string): void {
    this.context.startEditing(initialValue);
  }

  extendFormulaRef(coord: CellCoord): void {
    this.context.extendFormulaRef(coord);
  }
}

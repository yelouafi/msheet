import { cellKey } from "@msheet/core/cell-address";
import type { CellCoord, SelectionState } from "@msheet/core/types";
import type {
  CellWrite,
  CellWriteResult,
  SpreadsheetFindErrorCode,
  SpreadsheetFindMatch,
  SpreadsheetFindNextResult,
  SpreadsheetFindOptions,
} from "@msheet/workbook";
import {
  replaceSpreadsheetFindText,
  type SpreadsheetEngine,
} from "@msheet/workbook";
import type { SessionKernel } from "./session-kernel";

export type SpreadsheetFindSessionOptions = Omit<SpreadsheetFindOptions, "sheetId" | "startAfter">;
export type SpreadsheetReplaceSessionOptions =
  Omit<SpreadsheetFindSessionOptions, "lookIn"> & {
    replacement: string;
  };
export type SpreadsheetFindMutationErrorCode =
  | SpreadsheetFindErrorCode
  | "dataValidation"
  | "protectedPivotTableRegion"
  | "spillChildDestination";
type SpreadsheetFindMutationError = Extract<CellWriteResult, { ok: false }>["error"];
export type SpreadsheetReplaceResult =
  | {
      ok: true;
      match: SpreadsheetFindMatch;
      replacementCount: number;
    }
  | {
      ok: false;
      code: SpreadsheetFindMutationErrorCode;
      error?: SpreadsheetFindMutationError;
    };
export type SpreadsheetReplaceAllResult =
  | {
      ok: true;
      replacementCount: number;
    }
  | {
      ok: false;
      code: SpreadsheetFindMutationErrorCode;
      error?: SpreadsheetFindMutationError;
    };
export type SpreadsheetFindDialogCommand =
  | {
      kind: "findAll";
      options: SpreadsheetFindSessionOptions;
    }
  | {
      kind: "findNext";
      options: SpreadsheetFindSessionOptions;
    }
  | {
      kind: "replaceAll";
      options: SpreadsheetReplaceSessionOptions;
    }
  | {
      kind: "replaceMatch";
      match: SpreadsheetFindMatch;
      options: SpreadsheetReplaceSessionOptions;
    }
  | {
      kind: "replaceNext";
      options: SpreadsheetReplaceSessionOptions;
    }
  | {
      kind: "selectFindMatch";
      match: SpreadsheetFindMatch;
    };
export type SpreadsheetFindDialogCommandResult<
  T extends SpreadsheetFindDialogCommand = SpreadsheetFindDialogCommand,
> = T extends { kind: "findAll" }
  ? SpreadsheetFindMatch[]
  : T extends { kind: "findNext" }
    ? SpreadsheetFindNextResult
    : T extends { kind: "replaceAll" }
      ? SpreadsheetReplaceAllResult
      : T extends { kind: "replaceMatch" | "replaceNext" }
        ? SpreadsheetReplaceResult
        : T extends { kind: "selectFindMatch" }
          ? boolean
          : never;

export interface FindSessionState {
  activeSheetId: string;
  editCursorPos: number;
  editingCell: CellCoord | null;
  editingSheetId: string | null;
  editValue: string;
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

export type FindSessionStatePatch = Partial<FindSessionState>;

export interface FindSessionContext
  extends SessionKernel<FindSessionState, FindSessionStatePatch> {
  readonly engine: SpreadsheetEngine;
  buildSelectionState(anchor: CellCoord, extent: CellCoord, sheetId?: string): SelectionState;
  setSelectionFocus(coord: CellCoord, sheetId?: string): CellCoord;
}

export interface SpreadsheetFindSessionApi {
  findAll(options: SpreadsheetFindSessionOptions): SpreadsheetFindMatch[];
  findNext(options: SpreadsheetFindSessionOptions): SpreadsheetFindNextResult;
  replaceAll(options: SpreadsheetReplaceSessionOptions): SpreadsheetReplaceAllResult;
  replaceMatch(
    match: SpreadsheetFindMatch,
    options: SpreadsheetReplaceSessionOptions,
  ): SpreadsheetReplaceResult;
  replaceNext(options: SpreadsheetReplaceSessionOptions): SpreadsheetReplaceResult;
  selectMatch(match: SpreadsheetFindMatch): boolean;
  execute<T extends SpreadsheetFindDialogCommand>(
    command: T,
  ): SpreadsheetFindDialogCommandResult<T>;
  dispatch<T extends SpreadsheetFindDialogCommand>(
    command: T,
  ): SpreadsheetFindDialogCommandResult<T>;
}

export class FindSessionFacet implements SpreadsheetFindSessionApi {
  constructor(private readonly context: FindSessionContext) {}

  findAll(options: SpreadsheetFindSessionOptions): SpreadsheetFindMatch[] {
    return this.context.engine.findCells({
      ...options,
      sheetId: this.context.getState().activeSheetId,
    });
  }

  findNext(options: SpreadsheetFindSessionOptions): SpreadsheetFindNextResult {
    const state = this.context.getState();
    const { activeCell } = state.selection;
    const result = this.context.engine.findNextCell({
      ...options,
      sheetId: state.activeSheetId,
      startAfter: {
        sheetId: state.activeSheetId,
        row: activeCell.row,
        col: activeCell.col,
      },
    });
    if (!result.ok) return result;

    this.selectMatch(result.match);

    return result;
  }

  replaceAll(options: SpreadsheetReplaceSessionOptions): SpreadsheetReplaceAllResult {
    const { replacement, ...findOptions } = options;
    if (findOptions.query === "") return { ok: false, code: "empty" };

    const matches = this.context.engine.findCells({
      ...findOptions,
      lookIn: "formulas",
      sheetId: this.context.getState().activeSheetId,
    });
    if (matches.length === 0) return { ok: false, code: "noMatch" };

    const writes: CellWrite[] = [];
    let replacementCount = 0;
    for (const match of matches) {
      const replacementResult = replaceSpreadsheetFindText(
        match.text,
        findOptions.query,
        replacement,
        {
          matchCase: findOptions.matchCase,
          matchEntireCell: findOptions.matchEntireCell,
          replaceAllOccurrences: true,
        },
      );
      if (!replacementResult || replacementResult.count === 0) continue;

      const write = this.createReplaceCellWrite(match, replacementResult.text);
      if (!write) continue;

      writes.push(write);
      replacementCount += replacementResult.count;
    }

    const writeResult = this.context.withDocumentHistoryResult(
      () => {
        return writes.length > 0
          ? this.context.engine.writeCells(writes)
          : { ok: true } as const;
      },
      (result) => result.ok,
    );
    if (!writeResult.ok) {
      return { ok: false, code: writeResult.error.code, error: writeResult.error };
    }

    return {
      ok: true,
      replacementCount,
    };
  }

  replaceMatch(
    match: SpreadsheetFindMatch,
    options: SpreadsheetReplaceSessionOptions,
  ): SpreadsheetReplaceResult {
    const { replacement, ...findOptions } = options;
    if (findOptions.query === "") return { ok: false, code: "empty" };

    const currentMatch = this.findCurrentReplaceMatch(match, findOptions);
    if (!currentMatch) return { ok: false, code: "noMatch" };

    return this.replaceResolvedMatch(currentMatch, findOptions, replacement);
  }

  replaceNext(options: SpreadsheetReplaceSessionOptions): SpreadsheetReplaceResult {
    const { replacement, ...findOptions } = options;
    const state = this.context.getState();
    const { activeCell } = state.selection;
    const result = this.context.engine.findNextCell({
      ...findOptions,
      lookIn: "formulas",
      sheetId: state.activeSheetId,
      startAfter: {
        sheetId: state.activeSheetId,
        row: activeCell.row,
        col: activeCell.col,
      },
    });
    if (!result.ok) return result;

    return this.replaceResolvedMatch(result.match, findOptions, replacement);
  }

  selectMatch(match: SpreadsheetFindMatch): boolean {
    const document = this.context.engine.getState();
    if (!document.sheets[match.sheetId]) return false;
    if (
      !Number.isInteger(match.row)
      || !Number.isInteger(match.col)
      || match.row < 0
      || match.col < 0
      || match.row >= document.config.rows
      || match.col >= document.config.cols
    ) {
      return false;
    }

    const coord = { row: match.row, col: match.col };
    const selection = this.context.buildSelectionState(coord, coord, match.sheetId);
    this.context.setSelectionFocus(selection.activeCell, match.sheetId);
    this.context.setState({
      ...this.resetEditingState(match.sheetId),
      selection,
    });

    return true;
  }

  private createReplaceCellWrite(match: SpreadsheetFindMatch, input: string): CellWrite | null {
    const sheet = this.context.engine.getState().sheets[match.sheetId];
    const cell = sheet?.cells[cellKey(match.row, match.col)];
    if (!cell) return null;

    if (input === "") {
      return {
        kind: "clear-input",
        sheetId: match.sheetId,
        row: match.row,
        col: match.col,
      };
    }

    return {
      kind: "input",
      sheetId: match.sheetId,
      row: match.row,
      col: match.col,
      input,
      format: cell.format,
    };
  }

  private findCurrentReplaceMatch(
    match: SpreadsheetFindMatch,
    options: Omit<SpreadsheetReplaceSessionOptions, "replacement">,
  ): SpreadsheetFindMatch | null {
    return this.context.engine.findCells({
      ...options,
      lookIn: "formulas",
      sheetId: match.sheetId,
      within: "sheet",
      range: {
        start: { row: match.row, col: match.col },
        end: { row: match.row, col: match.col },
      },
    })[0] ?? null;
  }

  private replaceResolvedMatch(
    match: SpreadsheetFindMatch,
    options: Omit<SpreadsheetReplaceSessionOptions, "replacement">,
    replacement: string,
  ): SpreadsheetReplaceResult {
    const replacementResult = replaceSpreadsheetFindText(
      match.text,
      options.query,
      replacement,
      {
        matchCase: options.matchCase,
        matchEntireCell: options.matchEntireCell,
      },
    );
    if (!replacementResult || replacementResult.count === 0) {
      this.selectMatch(match);
      return {
        ok: true,
        match,
        replacementCount: 0,
      };
    }

    const write = this.createReplaceCellWrite(match, replacementResult.text);
    const writeResult = this.context.withDocumentHistoryResult(
      () => {
        if (!write) return { ok: true } as const;
        return this.context.engine.writeCells([write]);
      },
      (result) => result.ok,
    );
    if (!writeResult.ok) {
      return {
        ok: false,
        code: writeResult.error.code,
        error: writeResult.error,
      };
    }

    this.selectMatch(match);

    return {
      ok: true,
      match,
      replacementCount: replacementResult.count,
    };
  }

  private resetEditingState(activeSheetId: string): FindSessionStatePatch {
    return {
      activeSheetId,
      editingCell: null,
      editingSheetId: null,
      editValue: "",
      editCursorPos: 0,
      formulaRefAnchor: null,
      formulaRefCurrent: null,
      formulaRefSheetId: null,
      formulaRefInsertPos: 0,
      formulaRefLength: 0,
      editorSelectionStart: 0,
      editorSelectionEnd: 0,
      formulaAutocompleteIndex: -1,
      formulaSignatureOptionIndex: -1,
    };
  }

  execute<T extends SpreadsheetFindDialogCommand>(
    command: T,
  ): SpreadsheetFindDialogCommandResult<T> {
    switch (command.kind) {
      case "findAll":
        return this.findAll(command.options) as SpreadsheetFindDialogCommandResult<T>;
      case "findNext": {
        const result = this.findNext(command.options);
        if (result.ok) {
          this.context.dismissClipboardOverlay();
        }
        return result as SpreadsheetFindDialogCommandResult<T>;
      }
      case "replaceAll": {
        const result = this.replaceAll(command.options);
        if (result.ok) {
          this.context.dismissClipboardOverlay();
        }
        return result as SpreadsheetFindDialogCommandResult<T>;
      }
      case "replaceMatch": {
        const result = this.replaceMatch(command.match, command.options);
        if (result.ok) {
          this.context.dismissClipboardOverlay();
        }
        return result as SpreadsheetFindDialogCommandResult<T>;
      }
      case "replaceNext": {
        const result = this.replaceNext(command.options);
        if (result.ok) {
          this.context.dismissClipboardOverlay();
        }
        return result as SpreadsheetFindDialogCommandResult<T>;
      }
      case "selectFindMatch": {
        const selected = this.selectMatch(command.match);
        if (selected) {
          this.context.dismissClipboardOverlay();
        }
        return selected as SpreadsheetFindDialogCommandResult<T>;
      }
    }
  }

  dispatch<T extends SpreadsheetFindDialogCommand>(
    command: T,
  ): SpreadsheetFindDialogCommandResult<T> {
    return this.execute(command);
  }
}

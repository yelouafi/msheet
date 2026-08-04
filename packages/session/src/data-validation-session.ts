import type {
  CellCoord,
  DataValidationMessage,
  DataValidationRule,
  DataValidationInvalidBehavior,
  SelectionRange,
} from "@msheet/core/types";
import type {
  DataValidationError,
  DataValidationListRuleInput,
  DataValidationWarning,
  SpreadsheetEngine,
} from "@msheet/workbook";
import { dataValidationRulesIntersectRanges } from "@msheet/workbook";
import { formatCellRange } from "./conditional-format-ranges";

export type SpreadsheetDataValidationCommand =
  | {
      kind: "applyListRule";
      ranges?: SelectionRange[];
      values: string[];
      invalidBehavior?: DataValidationInvalidBehavior;
      allowBlank?: boolean;
      inputMessage?: DataValidationMessage;
      errorMessage?: DataValidationMessage;
    }
  | {
      kind: "clearSelectedRules";
    }
  | {
      kind: "selectListValue";
      sheetId: string;
      coord: CellCoord;
      value: string;
    };

export type SpreadsheetDataValidationCommandResult =
  | { ok: true; changed: boolean; ruleId?: string }
  | {
      ok: false;
      code: "invalidRule" | "writeFailed";
      error?: DataValidationError;
    };

export interface SpreadsheetDataValidationOptionReadModel {
  label: string;
  selected: boolean;
  value: string;
  command: Extract<SpreadsheetDataValidationCommand, { kind: "selectListValue" }>;
}

export interface SpreadsheetDataValidationDropdownReadModel {
  activeCell: CellCoord;
  currentValue: string;
  inputMessage?: DataValidationMessage;
  options: SpreadsheetDataValidationOptionReadModel[];
  ruleId: string;
  sheetId: string;
}

export interface SpreadsheetDataValidationSelectionReadModel {
  activeCell: CellCoord;
  activeSheetId: string;
  activeRule: DataValidationRule | null;
  rules: DataValidationRule[];
  selectionRangeText: string;
  selectionRanges: SelectionRange[];
}

export interface SpreadsheetDataValidationFeedbackReadModel {
  kind: "warning" | "error";
  message: string;
  sheetId: string;
  coord: CellCoord;
}

export interface DataValidationSessionState {
  activeSheetId: string;
  dataValidationFeedback: SpreadsheetDataValidationFeedbackReadModel | null;
  selection: {
    activeCell: CellCoord;
    ranges: SelectionRange[];
  };
}

export interface DataValidationSessionContext {
  readonly engine: SpreadsheetEngine;
  getState(): DataValidationSessionState;
  setDataValidationFeedback(warning: DataValidationWarning | null): void;
  withDocumentHistoryResult<T>(
    action: () => T,
    shouldRecord?: (result: T) => boolean,
  ): T;
}

export interface SpreadsheetDataValidationSessionApi {
  clearFeedback(): void;
  formatRanges(ranges: readonly SelectionRange[], separator?: string): string;
  getSelectionViewModel(separator?: string): SpreadsheetDataValidationSelectionReadModel;
  getDropdownReadModel(
    sheetId?: string,
    coord?: CellCoord,
  ): SpreadsheetDataValidationDropdownReadModel | null;
  getFeedbackReadModel(): SpreadsheetDataValidationFeedbackReadModel | null;
  applyListRule(input: Omit<DataValidationListRuleInput, "ranges"> & {
    ranges?: SelectionRange[];
  }): SpreadsheetDataValidationCommandResult;
  clearSelectedRules(): SpreadsheetDataValidationCommandResult;
  selectListValue(
    sheetId: string,
    coord: CellCoord,
    value: string,
  ): SpreadsheetDataValidationCommandResult;
  dispatchCommand(command: SpreadsheetDataValidationCommand): SpreadsheetDataValidationCommandResult;
}

export class DataValidationSessionFacet implements SpreadsheetDataValidationSessionApi {
  constructor(private readonly context: DataValidationSessionContext) {}

  clearFeedback(): void {
    this.context.setDataValidationFeedback(null);
  }

  formatRanges(ranges: readonly SelectionRange[], separator = ","): string {
    return ranges.map(formatCellRange).join(`${separator} `);
  }

  getSelectionViewModel(separator = ","): SpreadsheetDataValidationSelectionReadModel {
    const state = this.context.getState();
    const selectionRanges = state.selection.ranges.map((range) => ({
      start: { ...range.start },
      end: { ...range.end },
    }));
    const rules = this.context.engine.getDataValidationRules(state.activeSheetId)
      .filter((rule) => dataValidationRulesIntersectRanges([rule], selectionRanges));

    return {
      activeCell: { ...state.selection.activeCell },
      activeSheetId: state.activeSheetId,
      activeRule: this.context.engine.getDataValidationRule(
        state.activeSheetId,
        state.selection.activeCell,
      ),
      rules,
      selectionRangeText: this.formatRanges(selectionRanges, separator),
      selectionRanges,
    };
  }

  getDropdownReadModel(
    sheetId = this.context.getState().activeSheetId,
    coord = this.context.getState().selection.activeCell,
  ): SpreadsheetDataValidationDropdownReadModel | null {
    const rule = this.context.engine.getDataValidationRule(sheetId, coord);
    if (!rule || rule.condition.kind !== "list") return null;
    const currentValue = this.context.engine.getCellData(sheetId, coord.row, coord.col)?.input ?? "";
    return {
      activeCell: { ...coord },
      currentValue,
      options: rule.condition.values.map((value) => ({
        label: value,
        selected: value.trim().toLocaleLowerCase() === currentValue.trim().toLocaleLowerCase(),
        value,
        command: {
          kind: "selectListValue",
          sheetId,
          coord: { ...coord },
          value,
        },
      })),
      ruleId: rule.id,
      sheetId,
      ...(rule.inputMessage ? { inputMessage: rule.inputMessage } : {}),
    };
  }

  getFeedbackReadModel(): SpreadsheetDataValidationFeedbackReadModel | null {
    const feedback = this.context.getState().dataValidationFeedback;
    return feedback
      ? {
          ...feedback,
          coord: { ...feedback.coord },
        }
      : null;
  }

  applyListRule(
    input: Omit<DataValidationListRuleInput, "ranges"> & { ranges?: SelectionRange[] },
  ): SpreadsheetDataValidationCommandResult {
    const state = this.context.getState();
    const ranges = input.ranges ?? state.selection.ranges;
    const result = this.context.withDocumentHistoryResult(
      () => this.context.engine.addListDataValidationRule(state.activeSheetId, {
        ...input,
        ranges,
      }),
      (ruleId) => ruleId !== null,
    );
    return result
      ? { ok: true, changed: true, ruleId: result }
      : { ok: false, code: "invalidRule" };
  }

  clearSelectedRules(): SpreadsheetDataValidationCommandResult {
    const state = this.context.getState();
    const changed = this.context.withDocumentHistoryResult(
      () => this.context.engine.clearDataValidationRules(
        state.activeSheetId,
        state.selection.ranges,
      ),
      Boolean,
    );
    return { ok: true, changed };
  }

  selectListValue(
    sheetId: string,
    coord: CellCoord,
    value: string,
  ): SpreadsheetDataValidationCommandResult {
    const result = this.context.withDocumentHistoryResult(
      () => this.context.engine.setCellInput(sheetId, coord.row, coord.col, value),
      (next) => next.ok,
    );
    if (!result.ok) {
      return {
        ok: false,
        code: "writeFailed",
        ...(result.error.code === "dataValidation" ? { error: result.error } : {}),
      };
    }
    this.context.setDataValidationFeedback(null);
    return { ok: true, changed: true };
  }

  dispatchCommand(command: SpreadsheetDataValidationCommand): SpreadsheetDataValidationCommandResult {
    switch (command.kind) {
      case "applyListRule":
        return this.applyListRule(command);
      case "clearSelectedRules":
        return this.clearSelectedRules();
      case "selectListValue":
        return this.selectListValue(command.sheetId, command.coord, command.value);
    }
  }
}

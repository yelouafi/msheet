import type {
  CellCoord,
  DataValidationComparisonOperator,
  DataValidationMessage,
  DataValidationRule,
  DataValidationInvalidBehavior,
  DataValidationListSource,
  DataValidationNumericMode,
  DataValidationOperand,
  SelectionRange,
} from "@msheet/core/types";
import { getVisibleNamedRanges } from "@msheet/core/named-ranges";
import { resolveNumericSeparators } from "@msheet/core/numeric";
import { formatTemporalInput, type DateOrderPreference } from "@msheet/core/temporal";
import { localizeFormulaInput } from "@msheet/formula-language";
import type {
  DataValidationError,
  DataValidationBooleanRuleInput,
  DataValidationCustomFormulaRuleInput,
  DataValidationListRuleInput,
  DataValidationNumericRuleInput,
  DataValidationMessageCode,
  DataValidationWarning,
  SpreadsheetEngine,
} from "@msheet/workbook";
import type {
  DataValidationSourceError,
} from "@msheet/data-validation";
import {dataValidationRulesIntersectRanges} from "@msheet/data-validation";
import { formatCellRange, parseCellRangeText } from "./conditional-format-ranges";
import { formatCellValue } from "./cell-display";

export type SpreadsheetDataValidationCommand =
  | {
      kind: "applyListRule";
      ranges?: SelectionRange[];
      source?: DataValidationListSource;
      /** Legacy literal-list command shape. */
      values?: string[];
      invalidBehavior?: DataValidationInvalidBehavior;
      allowBlank?: boolean;
      inputMessage?: DataValidationMessage;
      errorMessage?: DataValidationMessage;
    }
  | {
      kind: "clearSelectedRules";
    }
  | {
      kind: "applyCheckboxRule";
      ranges?: SelectionRange[];
      invalidBehavior?: DataValidationInvalidBehavior;
      allowBlank?: boolean;
      inputMessage?: DataValidationMessage;
      errorMessage?: DataValidationMessage;
    }
  | {
      kind: "applyNumericRule";
      ranges?: SelectionRange[];
      mode: DataValidationNumericMode;
      operator: DataValidationComparisonOperator;
      operand: number | string;
      operand2?: number | string;
      invalidBehavior?: DataValidationInvalidBehavior;
      allowBlank?: boolean;
      inputMessage?: DataValidationMessage;
      errorMessage?: DataValidationMessage;
    }
  | {
      kind: "applyCustomFormulaRule";
      ranges?: SelectionRange[];
      formula: string;
      invalidBehavior?: DataValidationInvalidBehavior;
      allowBlank?: boolean;
      inputMessage?: DataValidationMessage;
      errorMessage?: DataValidationMessage;
    }
  | {
      kind: "toggleCheckbox";
      sheetId: string;
      coord: CellCoord;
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
      code: "invalidRule" | "writeFailed" | "notCheckbox";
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
  source?: DataValidationListSource;
  sourceError?: DataValidationSourceError;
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
  sourceSheets: Array<{ id: string; name: string }>;
  namedRangeNames: string[];
  numericOperandText?: string;
  numericOperand2Text?: string;
  customFormulaText?: string;
  sourceError?: DataValidationSourceError;
}

function formatNumericValidationOperand(
  operand: DataValidationOperand,
  mode: DataValidationNumericMode,
  locale: string,
  dateOrderPreference: DateOrderPreference,
  decimalSeparator: string,
  functionLanguage?: string,
): string {
  if (operand.kind === "formula") {
    return localizeFormulaInput(operand.formula, {
      locale,
      decimalSeparator,
      functionLanguage,
    });
  }
  if (mode === "date" || mode === "time") {
    return formatTemporalInput(operand.value, mode, locale, dateOrderPreference);
  }
  const resolvedDecimalSeparator = resolveNumericSeparators({
    locale,
    decimalSeparator,
  }).decimalSeparator;
  return String(operand.value).replace(".", resolvedDecimalSeparator);
}

export interface SpreadsheetDataValidationFeedbackReadModel {
  kind: "warning" | "error";
  message: string;
  sheetId: string;
  coord: CellCoord;
  messageCode?: DataValidationMessageCode;
  sourceError?: DataValidationSourceError;
}

export type SpreadsheetCheckboxState = "checked" | "unchecked" | "blank" | "invalid";

export interface SpreadsheetCheckboxReadModel {
  coord: CellCoord;
  input: string;
  ruleId: string;
  sheetId: string;
  state: SpreadsheetCheckboxState;
  value: boolean | null;
  toggleCommand: Extract<SpreadsheetDataValidationCommand, { kind: "toggleCheckbox" }>;
}

export function createSpreadsheetCheckboxReadModel(
  engine: SpreadsheetEngine,
  sheetId: string,
  coord: CellCoord,
): SpreadsheetCheckboxReadModel | null {
  const rule = engine.getDataValidationRule(sheetId, coord);
  if (
    !rule
    || rule.condition.kind !== "boolean"
    || (rule.presentation && rule.presentation.kind !== "checkbox")
  ) return null;

  const cell = engine.getCellData(sheetId, coord.row, coord.col);
  const isBlank = !cell || (cell.input === "" && cell.value === null);
  const isFormula = cell?.source?.kind === "formula" || cell?.input.trimStart().startsWith("=");
  const value = !isFormula && typeof cell?.value === "boolean" ? cell.value : null;
  const state: SpreadsheetCheckboxState = isBlank
    ? "blank"
    : value === true
      ? "checked"
      : value === false
        ? "unchecked"
        : "invalid";
  return {
    coord: { ...coord },
    input: cell?.input ?? "",
    ruleId: rule.id,
    sheetId,
    state,
    value,
    toggleCommand: {
      kind: "toggleCheckbox",
      sheetId,
      coord: { ...coord },
    },
  };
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
  getCheckboxReadModel(sheetId?: string, coord?: CellCoord): SpreadsheetCheckboxReadModel | null;
  getFeedbackReadModel(): SpreadsheetDataValidationFeedbackReadModel | null;
  parseRangeText(sheetId: string, text: string): SelectionRange | null;
  applyListRule(input: Omit<DataValidationListRuleInput, "ranges"> & {
    ranges?: SelectionRange[];
  }): SpreadsheetDataValidationCommandResult;
  applyCheckboxRule(input: Omit<DataValidationBooleanRuleInput, "ranges"> & {
    ranges?: SelectionRange[];
  }): SpreadsheetDataValidationCommandResult;
  applyNumericRule(input: Omit<DataValidationNumericRuleInput, "ranges"> & {
    ranges?: SelectionRange[];
  }): SpreadsheetDataValidationCommandResult;
  applyCustomFormulaRule(input: Omit<DataValidationCustomFormulaRuleInput, "ranges"> & {
    ranges?: SelectionRange[];
  }): SpreadsheetDataValidationCommandResult;
  clearSelectedRules(): SpreadsheetDataValidationCommandResult;
  selectListValue(
    sheetId: string,
    coord: CellCoord,
    value: string,
  ): SpreadsheetDataValidationCommandResult;
  toggleCheckbox(sheetId: string, coord: CellCoord): SpreadsheetDataValidationCommandResult;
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
    const activeRule = this.context.engine.getDataValidationRule(
      state.activeSheetId,
      state.selection.activeCell,
    );
    const sourceError = activeRule?.condition.kind === "list"
      ? this.context.engine.resolveDataValidationSource(
          activeRule.condition.source,
          state.activeSheetId,
        ).error
      : undefined;
    const document = this.context.engine.getState();
    const settings = this.context.engine.getSettings();
    const numericCondition = activeRule?.condition.kind === "number"
      ? activeRule.condition
      : null;
    const customFormulaCondition = activeRule?.condition.kind === "customFormula"
      ? activeRule.condition
      : null;

    return {
      activeCell: { ...state.selection.activeCell },
      activeSheetId: state.activeSheetId,
      activeRule,
      rules,
      selectionRangeText: this.formatRanges(selectionRanges, separator),
      selectionRanges,
      sourceSheets: document.sheetOrder.flatMap((id) => {
        const sheet = document.sheets[id];
        return sheet ? [{ id, name: sheet.name }] : [];
      }),
      namedRangeNames: getVisibleNamedRanges(document.namedRanges, state.activeSheetId)
        .map((namedRange) => namedRange.name)
        .sort((left, right) => left.localeCompare(right)),
      ...(numericCondition
        ? {
            numericOperandText: formatNumericValidationOperand(
              numericCondition.operand,
              numericCondition.mode,
              settings.locale,
              settings.dateOrderPreference,
              settings.decimalSeparator,
              settings.functionLanguage,
            ),
            ...(numericCondition.operand2 !== undefined
              ? {
                  numericOperand2Text: formatNumericValidationOperand(
                    numericCondition.operand2,
                    numericCondition.mode,
                    settings.locale,
                    settings.dateOrderPreference,
                    settings.decimalSeparator,
                    settings.functionLanguage,
                  ),
                }
              : {}),
          }
        : {}),
      ...(customFormulaCondition
        ? {
            customFormulaText: localizeFormulaInput(customFormulaCondition.formula, {
              locale: settings.locale,
              decimalSeparator: settings.decimalSeparator,
              functionLanguage: settings.functionLanguage,
            }),
          }
        : {}),
      ...(sourceError ? { sourceError } : {}),
    };
  }

  parseRangeText(sheetId: string, text: string): SelectionRange | null {
    if (!this.context.engine.getSheet(sheetId)) return null;
    return parseCellRangeText(text, this.context.engine.getState().config);
  }

  getDropdownReadModel(
    sheetId = this.context.getState().activeSheetId,
    coord = this.context.getState().selection.activeCell,
  ): SpreadsheetDataValidationDropdownReadModel | null {
    const rule = this.context.engine.getDataValidationRule(sheetId, coord);
    if (!rule || rule.condition.kind !== "list") return null;
    const settings = this.context.engine.getSettings();
    const currentValue = formatCellValue(
      this.context.engine.getCellData(sheetId, coord.row, coord.col),
      settings.locale,
      settings.dateOrderPreference,
      settings.decimalSeparator,
      settings.thousandsSeparator,
      settings.functionLanguage,
    );
    const resolution = this.context.engine.resolveDataValidationSource(
      rule.condition.source,
      sheetId,
    );
    return {
      activeCell: { ...coord },
      currentValue,
      options: resolution.values.map((value) => ({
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
      source: rule.condition.source,
      ...(resolution.error ? { sourceError: resolution.error } : {}),
      ...(rule.inputMessage ? { inputMessage: rule.inputMessage } : {}),
    };
  }

  getCheckboxReadModel(
    sheetId = this.context.getState().activeSheetId,
    coord = this.context.getState().selection.activeCell,
  ): SpreadsheetCheckboxReadModel | null {
    return createSpreadsheetCheckboxReadModel(this.context.engine, sheetId, coord);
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

  applyCheckboxRule(
    input: Omit<DataValidationBooleanRuleInput, "ranges"> & { ranges?: SelectionRange[] },
  ): SpreadsheetDataValidationCommandResult {
    const state = this.context.getState();
    const ranges = input.ranges ?? state.selection.ranges;
    const result = this.context.withDocumentHistoryResult(
      () => this.context.engine.addBooleanDataValidationRule(state.activeSheetId, {
        ...input,
        ranges,
      }),
      (ruleId) => ruleId !== null,
    );
    return result
      ? { ok: true, changed: true, ruleId: result }
      : { ok: false, code: "invalidRule" };
  }

  applyNumericRule(
    input: Omit<DataValidationNumericRuleInput, "ranges"> & { ranges?: SelectionRange[] },
  ): SpreadsheetDataValidationCommandResult {
    const state = this.context.getState();
    const ranges = input.ranges ?? state.selection.ranges;
    const result = this.context.withDocumentHistoryResult(
      () => this.context.engine.addNumericDataValidationRule(state.activeSheetId, {
        ...input,
        ranges,
      }),
      (ruleId) => ruleId !== null,
    );
    return result
      ? { ok: true, changed: true, ruleId: result }
      : { ok: false, code: "invalidRule" };
  }

  applyCustomFormulaRule(
    input: Omit<DataValidationCustomFormulaRuleInput, "ranges"> & { ranges?: SelectionRange[] },
  ): SpreadsheetDataValidationCommandResult {
    const state = this.context.getState();
    const ranges = input.ranges ?? state.selection.ranges;
    const result = this.context.withDocumentHistoryResult(
      () => this.context.engine.addCustomFormulaDataValidationRule(state.activeSheetId, {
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

  toggleCheckbox(
    sheetId: string,
    coord: CellCoord,
  ): SpreadsheetDataValidationCommandResult {
    const readModel = this.getCheckboxReadModel(sheetId, coord);
    if (!readModel || readModel.state === "invalid") {
      return { ok: false, code: "notCheckbox" };
    }
    const nextValue = readModel.state !== "checked";
    const result = this.context.withDocumentHistoryResult(
      () => this.context.engine.setCellInput(
        sheetId,
        coord.row,
        coord.col,
        nextValue ? "TRUE" : "FALSE",
      ),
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
      case "applyCheckboxRule":
        return this.applyCheckboxRule(command);
      case "applyNumericRule":
        return this.applyNumericRule(command);
      case "applyCustomFormulaRule":
        return this.applyCustomFormulaRule(command);
      case "clearSelectedRules":
        return this.clearSelectedRules();
      case "selectListValue":
        return this.selectListValue(command.sheetId, command.coord, command.value);
      case "toggleCheckbox":
        return this.toggleCheckbox(command.sheetId, command.coord);
    }
  }
}

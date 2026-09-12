import type { DeepReadonly } from "@msheet/core/readonly";
import type {
  CellCoord,
  CellFormat,
  CellRange,
  ConditionalFormatCondition,
  ConditionalFormatPivotScope,
  ConditionalFormatRule,
  SelectionRange,
} from "@msheet/core/types";
import type {
  SpreadsheetEngine,
  SpreadsheetSettings,
} from "@msheet/workbook";
import {
  isFormulaReferenceInput,
  REF_COLORS,
  type FormulaRef,
} from "@msheet/formula-language";
import {
  formatConditionalFormulaReferenceRanges as formatConditionalFormulaReferenceRangeList,
  getConditionalFormatRangeHighlightRefs as buildConditionalFormatRangeHighlightRefs,
  getConditionalFormulaHighlightRefs as buildConditionalFormulaHighlightRefs,
  localizeConditionalFormulaForUi as localizeConditionalFormulaInputForUi,
  normalizeConditionalFormulaInputForUi as normalizeConditionalFormulaInputValueForUi,
  startConditionalFormulaReferenceEdit as startConditionalFormulaReferenceEditValue,
  type ConditionalFormulaReferenceEditInput,
  type ConditionalFormulaReferenceEditOutput,
} from "./conditional-format-formulas";
import {
  conditionalFormatRulesIntersectRanges,
  formatConditionalFormatRanges,
  normalizeConditionalFormatRanges,
  parseConditionalFormatRangeText,
} from "./conditional-format-ranges";
import {
  isValidConditionalFormatCondition,
  normalizeConditionalFormatRuleFormat,
} from "./conditional-format-validation";

export type SpreadsheetConditionalFormatRuleCommand =
  | {
      kind: "addConditionalFormatRule";
      condition: ConditionalFormatCondition;
      format: Partial<CellFormat>;
      ranges?: SelectionRange[];
      scope?: ConditionalFormatPivotScope;
      stopIfTrue?: boolean;
    }
  | {
      kind: "addCellValueConditionalFormatRule";
      condition: ConditionalFormatCondition;
      format: Partial<CellFormat>;
      ranges?: SelectionRange[];
      scope?: ConditionalFormatPivotScope;
      stopIfTrue?: boolean;
    }
  | {
      kind: "addGreaterThanConditionalFormatRule";
      format: Partial<CellFormat>;
      ranges?: SelectionRange[];
      scope?: ConditionalFormatPivotScope;
      stopIfTrue?: boolean;
      value: number;
    }
  | {
      kind: "updateConditionalFormatRule";
      condition: ConditionalFormatCondition;
      format: Partial<CellFormat>;
      ranges?: SelectionRange[];
      ruleId: string;
      scope?: ConditionalFormatPivotScope;
      stopIfTrue?: boolean;
    }
  | {
      kind: "updateCellValueConditionalFormatRule";
      condition: ConditionalFormatCondition;
      format: Partial<CellFormat>;
      ranges?: SelectionRange[];
      ruleId: string;
      scope?: ConditionalFormatPivotScope;
      stopIfTrue?: boolean;
    }
  | {
      kind: "updateGreaterThanConditionalFormatRule";
      format: Partial<CellFormat>;
      ranges?: SelectionRange[];
      ruleId: string;
      scope?: ConditionalFormatPivotScope;
      stopIfTrue?: boolean;
      value: number;
    }
  | {
      kind: "duplicateConditionalFormatRule";
      ruleId: string;
    }
  | {
      kind: "deleteConditionalFormatRule";
      ruleId: string;
    }
  | {
      kind: "clearSelectedConditionalFormatRules";
    }
  | {
      kind: "clearAllConditionalFormatRules";
    }
  | {
      direction: "up" | "down";
      kind: "moveConditionalFormatRule";
      ruleId: string;
    };

export type SpreadsheetConditionalFormatPanelFormatSettings = Pick<
  SpreadsheetSettings,
  | "currencySymbol"
  | "dateOrderPreference"
  | "decimalSeparator"
  | "functionLanguage"
  | "locale"
  | "thousandsSeparator"
>;

export interface SpreadsheetConditionalFormatPanelViewModel {
  allRules: readonly DeepReadonly<ConditionalFormatRule>[];
  customColors: string[];
  formatSettings: SpreadsheetConditionalFormatPanelFormatSettings;
  pivotScopeOption: SpreadsheetConditionalFormatPivotScopeReadModel | null;
  rangeSeparator: string;
}

export interface SpreadsheetConditionalFormatPivotScopeReadModel {
  measureCaption: string;
  pivotTableName: string;
  scope: ConditionalFormatPivotScope;
}

export interface SpreadsheetConditionalFormatRulesMenuAvailability {
  clearAll: boolean;
  clearSelected: boolean;
}

export interface SpreadsheetConditionalFormatSelectionViewModel {
  activeSheetId: string;
  rulesMenuAvailability: SpreadsheetConditionalFormatRulesMenuAvailability;
  selectionRangeText: string;
  selectionRanges: SelectionRange[];
}

export type FormulaReferenceEditInput = ConditionalFormulaReferenceEditInput;

export type FormulaReferenceEditOutput = ConditionalFormulaReferenceEditOutput;

export interface ConditionalFormatSessionState {
  activeSheetId: string;
  editingCell: CellCoord | null;
  selection: {
    activeCell: CellCoord;
    ranges: SelectionRange[];
  };
}

export interface ConditionalFormatSessionContext {
  readonly engine: SpreadsheetEngine;
  getFormatSettings(): SpreadsheetConditionalFormatPanelFormatSettings;
  getFormulaArgumentSeparator(): string;
  getState(): ConditionalFormatSessionState;
  dismissClipboardOverlay(): void;
  withDocumentHistory(action: () => void): void;
}

const EMPTY_CONDITIONAL_FORMAT_RULES: readonly ConditionalFormatRule[] = [];

export interface SpreadsheetConditionalFormatSessionApi {
  formatRanges(
    ranges: readonly Pick<CellRange, "start" | "end">[],
    separator?: string,
  ): string;
  parseRangeText(text: string, separator?: string): SelectionRange[] | null;
  rulesIntersectRanges(
    rules: readonly DeepReadonly<ConditionalFormatRule>[],
    ranges: readonly SelectionRange[],
  ): boolean;
  getPanelViewModel(): SpreadsheetConditionalFormatPanelViewModel;
  getPivotScopeReadModel(
    scope: ConditionalFormatPivotScope,
  ): SpreadsheetConditionalFormatPivotScopeReadModel | null;
  getRulesMenuAvailability(
    ranges?: SelectionRange[],
  ): SpreadsheetConditionalFormatRulesMenuAvailability;
  getSelectionViewModel(rangeSeparator?: string): SpreadsheetConditionalFormatSelectionViewModel;
  formatFormulaReferenceRanges(
    ranges: readonly Pick<CellRange, "start" | "end">[],
    refSheetId: string,
    separator?: string,
    editingSheetId?: string | null,
  ): string;
  getActiveRules(): readonly DeepReadonly<ConditionalFormatRule>[];
  getRangeHighlightRefs(ranges: SelectionRange[] | null): FormulaRef[];
  getFormulaHighlightRefs(input: string): FormulaRef[];
  isFormulaOperandInput(value: string): boolean;
  normalizeFormulaInputForUi(value: string): string | null;
  isValidFormulaOperandInput(value: string): boolean;
  localizeFormulaForUi(formula: string): string;
  startFormulaReferenceEdit(input: FormulaReferenceEditInput): FormulaReferenceEditOutput;
  addRule(
    condition: ConditionalFormatCondition,
    format: Partial<CellFormat>,
    ranges?: SelectionRange[],
    stopIfTrue?: boolean,
    scope?: ConditionalFormatPivotScope,
  ): boolean;
  addCellValueRule(
    condition: ConditionalFormatCondition,
    format: Partial<CellFormat>,
    ranges?: SelectionRange[],
    stopIfTrue?: boolean,
    scope?: ConditionalFormatPivotScope,
  ): boolean;
  addGreaterThanRule(
    value: number,
    format: Partial<CellFormat>,
    ranges?: SelectionRange[],
    stopIfTrue?: boolean,
    scope?: ConditionalFormatPivotScope,
  ): boolean;
  updateRule(
    ruleId: string,
    condition: ConditionalFormatCondition,
    format: Partial<CellFormat>,
    ranges?: SelectionRange[],
    stopIfTrue?: boolean,
    scope?: ConditionalFormatPivotScope,
  ): boolean;
  updateCellValueRule(
    ruleId: string,
    condition: ConditionalFormatCondition,
    format: Partial<CellFormat>,
    ranges?: SelectionRange[],
    stopIfTrue?: boolean,
    scope?: ConditionalFormatPivotScope,
  ): boolean;
  updateGreaterThanRule(
    ruleId: string,
    value: number,
    format: Partial<CellFormat>,
    ranges?: SelectionRange[],
    stopIfTrue?: boolean,
    scope?: ConditionalFormatPivotScope,
  ): boolean;
  duplicateRule(ruleId: string): boolean;
  deleteRule(ruleId: string): boolean;
  clearSelectedRules(): boolean;
  clearAllRules(): boolean;
  moveRule(ruleId: string, direction: "up" | "down"): boolean;
  executeRuleCommand(command: SpreadsheetConditionalFormatRuleCommand): boolean;
  dispatchRuleCommand(command: SpreadsheetConditionalFormatRuleCommand): boolean;
}

export class ConditionalFormatSessionFacet implements SpreadsheetConditionalFormatSessionApi {
  constructor(private readonly context: ConditionalFormatSessionContext) {}

  formatRanges(
    ranges: readonly Pick<CellRange, "start" | "end">[],
    separator: string = this.context.getFormulaArgumentSeparator(),
  ): string {
    return formatConditionalFormatRanges(ranges, separator);
  }

  parseRangeText(
    text: string,
    separator: string = this.context.getFormulaArgumentSeparator(),
  ): SelectionRange[] | null {
    return parseConditionalFormatRangeText(
      text,
      separator,
      this.context.engine.getState().config,
    );
  }

  rulesIntersectRanges(
    rules: readonly DeepReadonly<ConditionalFormatRule>[],
    ranges: readonly SelectionRange[],
  ): boolean {
    return conditionalFormatRulesIntersectRanges(rules, ranges);
  }

  getPanelViewModel(): SpreadsheetConditionalFormatPanelViewModel {
    return {
      allRules: this.getActiveRules(),
      customColors: this.context.engine.getCustomColors(),
      formatSettings: this.context.getFormatSettings(),
      pivotScopeOption: this.getPivotScopeOptionForActiveCell(),
      rangeSeparator: this.context.getFormulaArgumentSeparator(),
    };
  }

  getPivotScopeReadModel(
    scope: ConditionalFormatPivotScope,
  ): SpreadsheetConditionalFormatPivotScopeReadModel | null {
    const pivotTable = this.context.engine.getPivotTable(scope.pivotTableId);
    if (!pivotTable) return null;
    const measure = pivotTable.definition.measures.find(({ id }) => id === scope.measureId);
    if (!measure) return null;
    return {
      measureCaption: measure.caption,
      pivotTableName: pivotTable.name,
      scope: { ...scope },
    };
  }

  getRulesMenuAvailability(
    ranges: SelectionRange[] = this.context.getState().selection.ranges,
  ): SpreadsheetConditionalFormatRulesMenuAvailability {
    const currentRules = this.getActiveRules();

    return {
      clearAll: currentRules.length > 0,
      clearSelected: this.rulesIntersectRanges(currentRules, ranges),
    };
  }

  getSelectionViewModel(
    rangeSeparator: string = this.context.getFormulaArgumentSeparator(),
  ): SpreadsheetConditionalFormatSelectionViewModel {
    const state = this.context.getState();
    const selectionRanges = state.selection.ranges;

    return {
      activeSheetId: state.activeSheetId,
      rulesMenuAvailability: this.getRulesMenuAvailability(selectionRanges),
      selectionRangeText: this.formatRanges(selectionRanges, rangeSeparator),
      selectionRanges,
    };
  }

  getActiveRules(): readonly DeepReadonly<ConditionalFormatRule>[] {
    const state = this.context.getState();
    return this.context.engine.getSheet(state.activeSheetId)?.conditionalFormats
      ?? EMPTY_CONDITIONAL_FORMAT_RULES;
  }

  formatFormulaReferenceRanges(
    ranges: readonly Pick<CellRange, "start" | "end">[],
    refSheetId: string,
    separator: string = this.context.getFormulaArgumentSeparator(),
    editingSheetId: string | null = this.context.getState().activeSheetId,
  ): string {
    return formatConditionalFormulaReferenceRangeList(
      ranges,
      refSheetId,
      separator,
      editingSheetId,
      this.context.engine.getState(),
    );
  }

  getRangeHighlightRefs(ranges: SelectionRange[] | null): FormulaRef[] {
    return buildConditionalFormatRangeHighlightRefs(ranges, REF_COLORS);
  }

  getFormulaHighlightRefs(input: string): FormulaRef[] {
    const settings = this.context.engine.getSettings();
    const document = this.context.engine.getState();
    return buildConditionalFormulaHighlightRefs(input, {
      document: {
        sheets: document.sheets,
        namedRanges: document.namedRanges,
        workbookName: this.context.engine.getWorkbookName(),
      },
      locale: this.context.engine.getLocale(),
      decimalSeparator: settings.decimalSeparator,
      worksheetId: this.context.getState().activeSheetId,
    });
  }

  isFormulaOperandInput(value: string): boolean {
    return isFormulaReferenceInput(value);
  }

  normalizeFormulaInputForUi(value: string): string | null {
    return normalizeConditionalFormulaInputValueForUi(value, {
      dialectOptions: this.getFormulaDialectFunctionOptions(),
      functionRegistry: this.context.engine.getFormulaFunctionRegistry(),
    });
  }

  isValidFormulaOperandInput(value: string): boolean {
    return this.isFormulaOperandInput(value)
      && this.normalizeFormulaInputForUi(value) !== null;
  }

  localizeFormulaForUi(formula: string): string {
    return localizeConditionalFormulaInputForUi(
      formula,
      this.getFormulaDialectFunctionOptions(),
    );
  }

  startFormulaReferenceEdit(input: FormulaReferenceEditInput): FormulaReferenceEditOutput {
    return startConditionalFormulaReferenceEditValue(input);
  }

  addRule(
    condition: ConditionalFormatCondition,
    format: Partial<CellFormat>,
    ranges: SelectionRange[] = this.context.getState().selection.ranges,
    stopIfTrue = false,
    scope?: ConditionalFormatPivotScope,
  ): boolean {
    const state = this.context.getState();
    if (state.editingCell) return false;
    if (!isValidConditionalFormatCondition(
      condition,
      this.context.engine.getFormulaFunctionRegistry(),
    )) {
      return false;
    }

    const normalizedFormat = normalizeConditionalFormatRuleFormat(condition, format);
    if (!normalizedFormat) return false;

    const normalizedRanges = normalizeConditionalFormatRanges(
      ranges,
      this.context.engine.getState().config,
    );
    if (normalizedRanges.length === 0 && !scope) return false;

    let added = false;
    this.context.withDocumentHistory(() => {
      added = this.context.engine.addConditionalFormatRule(state.activeSheetId, {
        ranges: normalizedRanges,
        ...(scope ? { scope } : {}),
        ...(stopIfTrue ? { stopIfTrue: true } : {}),
        condition,
        format: normalizedFormat,
      }) !== null;
    });
    return added;
  }

  addCellValueRule(
    condition: ConditionalFormatCondition,
    format: Partial<CellFormat>,
    ranges: SelectionRange[] = this.context.getState().selection.ranges,
    stopIfTrue = false,
    scope?: ConditionalFormatPivotScope,
  ): boolean {
    if (condition.type !== "cellValue") return false;
    return this.addRule(condition, format, ranges, stopIfTrue, scope);
  }

  addGreaterThanRule(
    value: number,
    format: Partial<CellFormat>,
    ranges: SelectionRange[] = this.context.getState().selection.ranges,
    stopIfTrue = false,
    scope?: ConditionalFormatPivotScope,
  ): boolean {
    return this.addCellValueRule(
      {
        type: "cellValue",
        operator: "greaterThan",
        value,
      },
      format,
      ranges,
      stopIfTrue,
      scope,
    );
  }

  updateRule(
    ruleId: string,
    condition: ConditionalFormatCondition,
    format: Partial<CellFormat>,
    ranges?: SelectionRange[],
    stopIfTrue?: boolean,
    scope?: ConditionalFormatPivotScope,
  ): boolean {
    const state = this.context.getState();
    if (state.editingCell) return false;
    if (!isValidConditionalFormatCondition(
      condition,
      this.context.engine.getFormulaFunctionRegistry(),
    )) {
      return false;
    }

    const normalizedFormat = normalizeConditionalFormatRuleFormat(condition, format);
    if (!normalizedFormat) return false;

    const sheet = this.context.engine.getSheet(state.activeSheetId);
    const existingRule = sheet?.conditionalFormats?.find((rule) => rule.id === ruleId);
    if (!existingRule) return false;

    const normalizedRanges = normalizeConditionalFormatRanges(
      ranges ?? existingRule.ranges.map((range) => ({
        start: { ...range.start },
        end: { ...range.end },
      })),
      this.context.engine.getState().config,
    );
    if (normalizedRanges.length === 0 && !scope) return false;

    const nextStopIfTrue = stopIfTrue ?? (existingRule.stopIfTrue === true);
    let updated = false;
    this.context.withDocumentHistory(() => {
      updated = this.context.engine.updateConditionalFormatRule(state.activeSheetId, ruleId, {
        ranges: normalizedRanges,
        ...(scope ? { scope } : {}),
        ...(nextStopIfTrue ? { stopIfTrue: true } : {}),
        condition,
        format: normalizedFormat,
      });
    });
    return updated;
  }

  updateCellValueRule(
    ruleId: string,
    condition: ConditionalFormatCondition,
    format: Partial<CellFormat>,
    ranges?: SelectionRange[],
    stopIfTrue?: boolean,
    scope?: ConditionalFormatPivotScope,
  ): boolean {
    if (condition.type !== "cellValue") return false;

    const state = this.context.getState();
    const sheet = this.context.engine.getSheet(state.activeSheetId);
    const existingRule = sheet?.conditionalFormats?.find((rule) => rule.id === ruleId);
    if (!existingRule || existingRule.condition.type !== "cellValue") return false;

    return this.updateRule(ruleId, condition, format, ranges, stopIfTrue, scope);
  }

  updateGreaterThanRule(
    ruleId: string,
    value: number,
    format: Partial<CellFormat>,
    ranges?: SelectionRange[],
    stopIfTrue?: boolean,
    scope?: ConditionalFormatPivotScope,
  ): boolean {
    return this.updateCellValueRule(
      ruleId,
      {
        type: "cellValue",
        operator: "greaterThan",
        value,
      },
      format,
      ranges,
      stopIfTrue,
      scope,
    );
  }

  duplicateRule(ruleId: string): boolean {
    const state = this.context.getState();
    if (state.editingCell) return false;

    const sheet = this.context.engine.getSheet(state.activeSheetId);
    if (!sheet?.conditionalFormats?.some((rule) => rule.id === ruleId)) return false;

    let duplicated = false;
    this.context.withDocumentHistory(() => {
      duplicated = this.context.engine.duplicateConditionalFormatRule(
        state.activeSheetId,
        ruleId,
      ) !== null;
    });
    return duplicated;
  }

  deleteRule(ruleId: string): boolean {
    const state = this.context.getState();
    if (state.editingCell) return false;

    const sheet = this.context.engine.getSheet(state.activeSheetId);
    if (!sheet?.conditionalFormats?.some((rule) => rule.id === ruleId)) return false;

    let deleted = false;
    this.context.withDocumentHistory(() => {
      deleted = this.context.engine.deleteConditionalFormatRule(state.activeSheetId, ruleId);
    });
    return deleted;
  }

  clearSelectedRules(): boolean {
    const state = this.context.getState();
    if (state.editingCell) return false;

    const normalizedRanges = normalizeConditionalFormatRanges(
      state.selection.ranges,
      this.context.engine.getState().config,
    );
    if (normalizedRanges.length === 0) return false;

    const sheet = this.context.engine.getSheet(state.activeSheetId);
    if (!conditionalFormatRulesIntersectRanges(
      sheet?.conditionalFormats ?? [],
      normalizedRanges,
    )) {
      return false;
    }

    let cleared = false;
    this.context.withDocumentHistory(() => {
      cleared = this.context.engine.clearConditionalFormatRulesInRanges(
        state.activeSheetId,
        normalizedRanges,
      );
    });
    return cleared;
  }

  clearAllRules(): boolean {
    const state = this.context.getState();
    if (state.editingCell) return false;

    const sheet = this.context.engine.getSheet(state.activeSheetId);
    if (!sheet?.conditionalFormats?.length) return false;

    let cleared = false;
    this.context.withDocumentHistory(() => {
      cleared = this.context.engine.clearConditionalFormatRules(state.activeSheetId);
    });
    return cleared;
  }

  moveRule(ruleId: string, direction: "up" | "down"): boolean {
    const state = this.context.getState();
    if (state.editingCell) return false;

    const sheet = this.context.engine.getSheet(state.activeSheetId);
    const rules = sheet?.conditionalFormats ?? [];
    const index = rules.findIndex((rule) => rule.id === ruleId);
    if (index < 0) return false;
    if (direction === "up" && index === 0) return false;
    if (direction === "down" && index === rules.length - 1) return false;

    let moved = false;
    this.context.withDocumentHistory(() => {
      moved = this.context.engine.moveConditionalFormatRule(
        state.activeSheetId,
        ruleId,
        direction,
      );
    });
    return moved;
  }

  executeRuleCommand(command: SpreadsheetConditionalFormatRuleCommand): boolean {
    switch (command.kind) {
      case "addConditionalFormatRule":
        return this.addRule(
          command.condition,
          command.format,
          command.ranges,
          command.stopIfTrue,
          command.scope,
        );
      case "addCellValueConditionalFormatRule":
        return this.addCellValueRule(
          command.condition,
          command.format,
          command.ranges,
          command.stopIfTrue,
          command.scope,
        );
      case "addGreaterThanConditionalFormatRule":
        return this.addGreaterThanRule(
          command.value,
          command.format,
          command.ranges,
          command.stopIfTrue,
          command.scope,
        );
      case "updateConditionalFormatRule":
        return this.updateRule(
          command.ruleId,
          command.condition,
          command.format,
          command.ranges,
          command.stopIfTrue,
          command.scope,
        );
      case "updateCellValueConditionalFormatRule":
        return this.updateCellValueRule(
          command.ruleId,
          command.condition,
          command.format,
          command.ranges,
          command.stopIfTrue,
          command.scope,
        );
      case "updateGreaterThanConditionalFormatRule":
        return this.updateGreaterThanRule(
          command.ruleId,
          command.value,
          command.format,
          command.ranges,
          command.stopIfTrue,
          command.scope,
        );
      case "duplicateConditionalFormatRule":
        return this.duplicateRule(command.ruleId);
      case "deleteConditionalFormatRule":
        return this.deleteRule(command.ruleId);
      case "clearSelectedConditionalFormatRules":
        return this.clearSelectedRules();
      case "clearAllConditionalFormatRules":
        return this.clearAllRules();
      case "moveConditionalFormatRule":
        return this.moveRule(command.ruleId, command.direction);
    }
  }

  dispatchRuleCommand(command: SpreadsheetConditionalFormatRuleCommand): boolean {
    const changed = this.executeRuleCommand(command);
    if (changed) {
      this.context.dismissClipboardOverlay();
    }
    return changed;
  }

  private getFormulaDialectFunctionOptions() {
    const settings = this.context.engine.getSettings();
    return {
      locale: this.context.engine.getLocale(),
      functionLanguage: settings.functionLanguage,
      decimalSeparator: settings.decimalSeparator,
      functionRegistry: this.context.engine.getFormulaFunctionRegistry(),
    };
  }

  private getPivotScopeOptionForActiveCell(): SpreadsheetConditionalFormatPivotScopeReadModel | null {
    const state = this.context.getState();
    const scope = this.context.engine.getConditionalFormatPivotScopeAtCell(
      state.activeSheetId,
      state.selection.activeCell.row,
      state.selection.activeCell.col,
    );
    return scope ? this.getPivotScopeReadModel(scope) : null;
  }
}

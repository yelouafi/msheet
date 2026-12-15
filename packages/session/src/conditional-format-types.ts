import type {DeepReadonly} from "@msheet/core/readonly";
import type {ConcreteCellFormat, ConditionalFormatCondition, ConditionalFormatPivotScope, ConditionalFormatRule, SelectionRange} from "@msheet/core/types";
import type {WorkbookSessionSnapshot} from "./workbook-session";

/** Shared semantic contracts for conditional-format commands and panel data. */
export type ConditionalFormatRuleCommand =
  | {
      kind: "addConditionalFormatRule";
      condition: ConditionalFormatCondition;
      format: Partial<ConcreteCellFormat>;
      ranges?: SelectionRange[];
      scope?: ConditionalFormatPivotScope;
      stopIfTrue?: boolean;
    }
  | {
      kind: "addCellValueConditionalFormatRule";
      condition: ConditionalFormatCondition;
      format: Partial<ConcreteCellFormat>;
      ranges?: SelectionRange[];
      scope?: ConditionalFormatPivotScope;
      stopIfTrue?: boolean;
    }
  | {
      kind: "addGreaterThanConditionalFormatRule";
      format: Partial<ConcreteCellFormat>;
      ranges?: SelectionRange[];
      scope?: ConditionalFormatPivotScope;
      stopIfTrue?: boolean;
      value: number;
    }
  | {
      kind: "updateConditionalFormatRule";
      condition: ConditionalFormatCondition;
      format: Partial<ConcreteCellFormat>;
      ranges?: SelectionRange[];
      ruleId: string;
      scope?: ConditionalFormatPivotScope;
      stopIfTrue?: boolean;
    }
  | {
      kind: "updateCellValueConditionalFormatRule";
      condition: ConditionalFormatCondition;
      format: Partial<ConcreteCellFormat>;
      ranges?: SelectionRange[];
      ruleId: string;
      scope?: ConditionalFormatPivotScope;
      stopIfTrue?: boolean;
    }
  | {
      kind: "updateGreaterThanConditionalFormatRule";
      format: Partial<ConcreteCellFormat>;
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

export type ConditionalFormatPanelFormatSettings = Pick<
  WorkbookSessionSnapshot["workbook"]["settings"],
  | "currencySymbol"
  | "dateOrderPreference"
  | "decimalSeparator"
  | "functionLanguage"
  | "locale"
  | "thousandsSeparator"
>;

export interface ConditionalFormatPanelReadModel {
  allRules: readonly DeepReadonly<ConditionalFormatRule>[];
  customColors: readonly string[];
  formatSettings: ConditionalFormatPanelFormatSettings;
  pivotScopeOption: ConditionalFormatPivotScopeReadModel | null;
  rangeSeparator: string;
}

export interface ConditionalFormatPivotScopeReadModel {
  measureCaption: string;
  pivotTableName: string;
  scope: ConditionalFormatPivotScope;
}

export interface ConditionalFormatRulesMenuAvailability {
  clearAll: boolean;
  clearSelected: boolean;
}


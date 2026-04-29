import type {
  ConditionalFormatEvaluationCache,
  ConditionalFormatEvaluationOptions,
} from "@msheet/engine/conditional-formatting";
import type { NamedRange, Worksheet } from "@msheet/engine/core/types";
import type { DateOrderPreference } from "@msheet/engine/temporal";
import { engine } from "./spreadsheet-store";

export interface ConditionalFormatEvaluationState {
  sheets: Record<string, Worksheet>;
  sheetOrder: string[];
  namedRanges: Record<string, NamedRange>;
  locale: string;
  dateOrderPreference: DateOrderPreference;
  decimalSeparator: string;
  thousandsSeparator: string;
}

export function buildConditionalFormatEvaluationOptions(
  state: ConditionalFormatEvaluationState,
  cache?: ConditionalFormatEvaluationCache,
): ConditionalFormatEvaluationOptions {
  return {
    sheets: state.sheets,
    sheetOrder: state.sheetOrder,
    namedRanges: state.namedRanges,
    locale: state.locale,
    dateOrderPreference: state.dateOrderPreference,
    decimalSeparator: state.decimalSeparator,
    thousandsSeparator: state.thousandsSeparator,
    functionRegistry: engine.getFormulaFunctionRegistry(),
    ...(cache ? { cache } : {}),
  };
}

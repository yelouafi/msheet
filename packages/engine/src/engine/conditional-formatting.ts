import type {
  CellCoord,
  CellFormat,
  ConditionalFormatRule,
  Worksheet,
} from "@msheet/core/types";
import {
  evaluateConditionalFormatRule as evaluateConditionalFormatRuleBase,
  getConditionalFormatPatch as getConditionalFormatPatchBase,
  getEffectiveCellData as getEffectiveCellDataBase,
  getEffectiveCellFormat as getEffectiveCellFormatBase,
  normalizeConditionalFormatFormulaInput as normalizeConditionalFormatFormulaInputBase,
  normalizeConditionalFormatRule as normalizeConditionalFormatRuleBase,
  normalizeConditionalFormatRules as normalizeConditionalFormatRulesBase,
  normalizeSheetConditionalFormats as normalizeSheetConditionalFormatsBase,
} from "@msheet/conditional-formatting";
import type {
  ConditionalFormatEvaluationOptions,
  ConditionalFormatRuleInput,
} from "@msheet/conditional-formatting";
import { getDefaultFormulaFunctionRegistry } from "@msheet/workbook/formula/function-registry";

export type {
  ConditionalFormatEvaluationCache,
  ConditionalFormatEvaluationOptions,
  ConditionalFormatPack,
  ConditionalFormatRuleInput,
  ConditionalFormatService,
} from "@msheet/conditional-formatting";

export {
  cloneConditionalFormatRule,
  cloneConditionalFormatRules,
  createConditionalFormatEvaluationCache,
  isCoordInConditionalFormatRule,
  STANDARD_CONDITIONAL_FORMAT_PACK,
  STANDARD_CONDITIONAL_FORMAT_SERVICE,
} from "@msheet/conditional-formatting";

function withDefaultFormulaFunctionRegistry(
  options: ConditionalFormatEvaluationOptions = {},
): ConditionalFormatEvaluationOptions {
  return options.functionRegistry
    ? options
    : {
        ...options,
        functionRegistry: getDefaultFormulaFunctionRegistry(),
      };
}

export function normalizeConditionalFormatFormulaInput(
  formula: string,
  options: Pick<ConditionalFormatEvaluationOptions, "functionRegistry"> = {},
): string | null {
  return normalizeConditionalFormatFormulaInputBase(
    formula,
    withDefaultFormulaFunctionRegistry(options),
  );
}

export function normalizeConditionalFormatRule(
  input: ConditionalFormatRuleInput,
  fallbackPriority = 0,
  options: Pick<ConditionalFormatEvaluationOptions, "functionRegistry"> = {},
): ConditionalFormatRule | null {
  return normalizeConditionalFormatRuleBase(
    input,
    fallbackPriority,
    withDefaultFormulaFunctionRegistry(options),
  );
}

export function normalizeConditionalFormatRules(
  rules: ConditionalFormatRule[] | undefined,
  options: Pick<ConditionalFormatEvaluationOptions, "functionRegistry"> = {},
): ConditionalFormatRule[] {
  return normalizeConditionalFormatRulesBase(
    rules,
    withDefaultFormulaFunctionRegistry(options),
  );
}

export function normalizeSheetConditionalFormats(
  sheet: Worksheet,
  options: Pick<ConditionalFormatEvaluationOptions, "functionRegistry"> = {},
): void {
  normalizeSheetConditionalFormatsBase(
    sheet,
    withDefaultFormulaFunctionRegistry(options),
  );
}

export function evaluateConditionalFormatRule(
  rule: ConditionalFormatRule,
  sheet: Worksheet,
  coord: CellCoord,
  options: ConditionalFormatEvaluationOptions = {},
): boolean {
  return evaluateConditionalFormatRuleBase(
    rule,
    sheet,
    coord,
    withDefaultFormulaFunctionRegistry(options),
  );
}

export function getConditionalFormatPatch(
  sheet: Worksheet | undefined,
  coord: CellCoord,
  options: ConditionalFormatEvaluationOptions = {},
): CellFormat | undefined {
  return getConditionalFormatPatchBase(
    sheet,
    coord,
    withDefaultFormulaFunctionRegistry(options),
  );
}

export function getEffectiveCellFormat(
  sheet: Worksheet | undefined,
  coord: CellCoord,
  baseFormat?: CellFormat,
  options: ConditionalFormatEvaluationOptions = {},
): CellFormat | undefined {
  return getEffectiveCellFormatBase(
    sheet,
    coord,
    baseFormat,
    withDefaultFormulaFunctionRegistry(options),
  );
}

export function getEffectiveCellData(
  sheet: Worksheet | undefined,
  coord: CellCoord,
  options: ConditionalFormatEvaluationOptions = {},
) {
  return getEffectiveCellDataBase(
    sheet,
    coord,
    withDefaultFormulaFunctionRegistry(options),
  );
}

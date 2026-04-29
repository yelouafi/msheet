import { resolveNumericSeparators } from "@msheet/core/numeric";

export interface FormulaDialectOptions {
  locale?: string;
  functionLanguage?: string;
  decimalSeparator?: string;
}

export interface FormulaDialect {
  decimalSeparator: "." | ",";
  argumentSeparator: "," | ";";
}

export function resolveFormulaDialect(
  options: FormulaDialectOptions = {},
): FormulaDialect {
  const resolvedDecimalSeparator = resolveNumericSeparators({
    locale: options.locale,
    decimalSeparator: options.decimalSeparator,
  }).decimalSeparator;

  if (resolvedDecimalSeparator === ",") {
    return {
      decimalSeparator: ",",
      argumentSeparator: ";",
    };
  }

  return {
    decimalSeparator: ".",
    argumentSeparator: ",",
  };
}

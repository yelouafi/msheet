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
  // Canonical formula readers provide a separator and need no host-locale
  // discovery. Keep explicit locale validation on the ordinary resolution path.
  const resolvedDecimalSeparator = options.locale === undefined && options.decimalSeparator
    ? options.decimalSeparator : resolveNumericSeparators({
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

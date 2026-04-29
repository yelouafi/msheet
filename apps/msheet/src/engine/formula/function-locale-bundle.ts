import type { SupportedFormulaLocale } from "./formula-locale";

export interface FormulaFunctionLocaleParameterMetadata {
  label: string;
  description?: string;
}

export type FormulaFunctionLocaleParameterEntry =
  | string
  | FormulaFunctionLocaleParameterMetadata;

export interface FormulaFunctionLocaleEntry {
  displayName?: string;
  parseNames?: readonly string[];
  parameters?: Readonly<Record<string, FormulaFunctionLocaleParameterEntry>>;
  description?: string;
}

export interface FormulaFunctionLocaleBundle {
  locale: SupportedFormulaLocale;
  functions: Readonly<Record<string, FormulaFunctionLocaleEntry>>;
}

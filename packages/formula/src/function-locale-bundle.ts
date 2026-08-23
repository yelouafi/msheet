import type { SupportedFormulaLocale } from "./formula-locale";

export interface FormulaFunctionLocaleParameterMetadata {
  readonly label: string;
  readonly description?: string;
}

export type FormulaFunctionLocaleParameterEntry =
  | string
  | FormulaFunctionLocaleParameterMetadata;

export interface FormulaFunctionLocaleEntry {
  readonly displayName?: string;
  readonly parseNames?: readonly string[];
  readonly parameters?: Readonly<Record<string, FormulaFunctionLocaleParameterEntry>>;
  readonly description?: string;
}

export interface FormulaFunctionLocaleBundle {
  readonly locale: SupportedFormulaLocale;
  readonly functions: Readonly<Record<string, FormulaFunctionLocaleEntry>>;
}

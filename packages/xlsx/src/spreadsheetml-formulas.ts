import {transformSpillReferences} from "./spreadsheetml-spill-references";
import {transformLocalParameters, transformFormulaFunctionNames} from "./spreadsheetml-local-parameters";

const MODERN_FORMULA_PREFIXES: Readonly<Record<string, string>> = {
  LET: "_xlfn.",
  LAMBDA: "_xlfn.",
  FILTER: "_xlfn._xlws.",
  RANDARRAY: "_xlfn.",
  SEQUENCE: "_xlfn.",
  SORT: "_xlfn._xlws.",
  SORTBY: "_xlfn.",
  UNIQUE: "_xlfn._xlws.",
};

export function normalizeSpreadsheetFormula(expression: string, options: {canonicalLocalCalls?:boolean} = {}): string {
  return transformFormulaFunctionNames(transformLocalParameters(transformSpillReferences(expression, false), false, options), (name) => {
    const normalized = name.toLowerCase();
    if (normalized.startsWith("_xlfn._xlws.")) return name.slice(12);
    if (normalized.startsWith("_xlfn.")) return name.slice(6);
    return name;
  });
}

export function serializeSpreadsheetFormula(expression: string, options: {isFunctionName?: (name:string)=>boolean} = {}): string {
  return transformFormulaFunctionNames(transformLocalParameters(transformSpillReferences(expression, true), true, options), (name) => {
    if (name.toLowerCase().startsWith("_xlfn.")) return name;
    const prefix = MODERN_FORMULA_PREFIXES[name.toUpperCase()];
    return prefix ? `${prefix}${name}` : name;
  });
}

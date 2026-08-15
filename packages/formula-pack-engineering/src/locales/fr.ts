import type {
  FormulaFunctionLocaleBundle,
  FormulaFunctionLocaleEntry,
} from "@msheet/formula/function-locale-bundle";
import { ENGINEERING_FORMULA_FUNCTION_SIGNATURES } from "../signatures";

const FR_DISPLAY_NAMES: Readonly<Record<string, string>> = {
  besseli: "BESSELI",
  besselj: "BESSELJ",
  besselk: "BESSELK",
  bessely: "BESSELY",
  complex: "COMPLEXE",
  convert: "CONVERT",
  imabs: "COMPLEXE.MODULE",
  imaginary: "COMPLEXE.IMAGINAIRE",
  imargument: "COMPLEXE.ARGUMENT",
  imconjugate: "COMPLEXE.CONJUGUE",
  imcos: "COMPLEXE.COS",
  imcosh: "COMPLEXE.COSH",
  imcot: "COMPLEXE.COT",
  imcoth: "COMPLEXE.COTH",
  imcsc: "COMPLEXE.CSC",
  imcsch: "COMPLEXE.CSCH",
  imdiv: "COMPLEXE.DIV",
  imexp: "COMPLEXE.EXP",
  imln: "COMPLEXE.LN",
  imlog10: "COMPLEXE.LOG10",
  imlog2: "COMPLEXE.LOG2",
  impower: "COMPLEXE.PUISSANCE",
  improduct: "COMPLEXE.PRODUIT",
  imreal: "COMPLEXE.REEL",
  imsec: "COMPLEXE.SEC",
  imsech: "COMPLEXE.SECH",
  imsin: "COMPLEXE.SIN",
  imsinh: "COMPLEXE.SINH",
  imsqrt: "COMPLEXE.RACINE",
  imsub: "COMPLEXE.DIFFERENCE",
  imsum: "COMPLEXE.SOMME",
  imtan: "COMPLEXE.TAN",
  imtanh: "COMPLEXE.TANH",
};

const FR_PARAMETER_LABELS: Readonly<Record<string, string>> = {
  from_unit: "de_unité",
  i_num: "partie_imaginaire",
  inumber: "nombre_complexe",
  inumber1: "nombre_complexe1",
  inumber2: "nombre_complexe2",
  n: "n",
  number: "nombre",
  real_num: "partie_réelle",
  suffix: "suffixe",
  to_unit: "à_unité",
  x: "x",
};

function localizeParameterId(parameterId: string): string {
  return FR_PARAMETER_LABELS[parameterId] ?? parameterId;
}

function buildEngineeringLocaleFunctions(): Readonly<Record<string, FormulaFunctionLocaleEntry>> {
  return Object.fromEntries(
    Object.entries(ENGINEERING_FORMULA_FUNCTION_SIGNATURES).map(([functionId, signature]) => {
      const displayName = FR_DISPLAY_NAMES[functionId];
      return [
        functionId,
        {
          ...(displayName ? { displayName } : {}),
          parameters: Object.fromEntries(
            signature.parameters.map((parameter) => [
              parameter.id,
              localizeParameterId(parameter.id),
            ]),
          ),
        },
      ];
    }),
  );
}

export const FR_ENGINEERING_FORMULA_FUNCTION_LOCALE_BUNDLE: FormulaFunctionLocaleBundle = {
  locale: "fr",
  functions: buildEngineeringLocaleFunctions(),
};

import type {
  FormulaFunctionLocaleBundle,
  FormulaFunctionLocaleEntry,
} from "@msheet/formula/function-locale-bundle";
import { MATH_FORMULA_FUNCTION_SIGNATURES } from "../signatures";

const FR_PARAMETER_LABELS: Readonly<Record<string, string>> = {
  number: "nombre",
  num_digits: "no_chiffres",
};

const FR_DISPLAY_NAMES: Readonly<Record<string, string>> = {
  ceiling: "PLAFOND",
  ceiling_math: "PLAFOND.MATH",
  ceiling_precise: "PLAFOND.PRECIS",
  degrees: "DEGRES",
  even: "PAIR",
  floor: "PLANCHER",
  floor_math: "PLANCHER.MATH",
  floor_precise: "PLANCHER.PRECIS",
  gammaln: "LOI.GAMMA.LN",
  gcd: "PGCD",
  int: "ENT",
  iso_ceiling: "ISO.PLAFOND",
  lcm: "PPCM",
  mround: "ARRONDI.AU.MULTIPLE",
  multinomial: "MULTINOMIALE",
  odd: "IMPAIR",
  power: "PUISSANCE",
  rand: "ALEA",
  randbetween: "ALEA.ENTRE.BORNES",
  round: "ARRONDI",
  rounddown: "ARRONDI.INF",
  roundup: "ARRONDI.SUP",
  seriessum: "SOMME.SERIES",
  sign: "SIGNE",
  sqrt: "RACINE",
  sumsq: "SOMME.CARRES",
  trunc: "TRONQUE",
};

function localizeParameterId(parameterId: string): string {
  const directLabel = FR_PARAMETER_LABELS[parameterId];
  if (directLabel) return directLabel;

  const match = parameterId.match(/^(.*?)(\d+)$/);
  if (!match) return parameterId;

  const [, baseId, suffix] = match;
  const baseLabel = FR_PARAMETER_LABELS[baseId ?? ""];
  return baseLabel ? `${baseLabel}${suffix}` : parameterId;
}

function buildMathLocaleFunctions(): Readonly<Record<string, FormulaFunctionLocaleEntry>> {
  return Object.fromEntries(
    Object.entries(MATH_FORMULA_FUNCTION_SIGNATURES).map(([functionId, signature]) => {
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

export const FR_MATH_FORMULA_FUNCTION_LOCALE_BUNDLE: FormulaFunctionLocaleBundle = {
  locale: "fr",
  functions: buildMathLocaleFunctions(),
};

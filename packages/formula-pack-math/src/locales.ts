import type { FormulaFunctionLocaleBundle } from "@msheet/formula/function-locale-bundle";

export const EN_MATH_FORMULA_FUNCTION_LOCALE_BUNDLE: FormulaFunctionLocaleBundle = {
  locale: "en",
  functions: {
    "ceiling_math": {
      parseNames: ["CEILING.MATHS"],
    },
  },
};

export const FR_MATH_FORMULA_FUNCTION_LOCALE_BUNDLE: FormulaFunctionLocaleBundle = {
  locale: "fr",
  functions: {
    "ceiling": { displayName: "PLAFOND" },
    "ceiling_math": { displayName: "PLAFOND.MATH" },
    "ceiling_precise": { displayName: "PLAFOND.PRECIS" },
    "degrees": { displayName: "DEGRES" },
    "even": { displayName: "PAIR" },
    "floor": { displayName: "PLANCHER" },
    "floor_math": { displayName: "PLANCHER.MATH" },
    "floor_precise": { displayName: "PLANCHER.PRECIS" },
    "gammaln": { displayName: "LOI.GAMMA.LN" },
    "gcd": { displayName: "PGCD" },
    "int": { displayName: "ENT" },
    "iso_ceiling": { displayName: "ISO.PLAFOND" },
    "lcm": { displayName: "PPCM" },
    "mround": { displayName: "ARRONDI.AU.MULTIPLE" },
    "multinomial": { displayName: "MULTINOMIALE" },
    "odd": { displayName: "IMPAIR" },
    "power": { displayName: "PUISSANCE" },
    "rand": { displayName: "ALEA" },
    "randbetween": { displayName: "ALEA.ENTRE.BORNES" },
    "round": { displayName: "ARRONDI" },
    "rounddown": { displayName: "ARRONDI.INF" },
    "roundup": { displayName: "ARRONDI.SUP" },
    "seriessum": { displayName: "SOMME.SERIES" },
    "sign": { displayName: "SIGNE" },
    "sqrt": { displayName: "RACINE" },
    "sumsq": { displayName: "SOMME.CARRES" },
    "trunc": { displayName: "TRONQUE" },
  },
};

export const MATH_FORMULA_FUNCTION_LOCALE_BUNDLES: readonly FormulaFunctionLocaleBundle[] = [
  EN_MATH_FORMULA_FUNCTION_LOCALE_BUNDLE,
  FR_MATH_FORMULA_FUNCTION_LOCALE_BUNDLE,
];

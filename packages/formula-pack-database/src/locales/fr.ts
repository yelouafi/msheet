import type { FormulaFunctionLocaleBundle } from "@msheet/formula/function-locale-bundle";

const DATABASE_PARAMETERS = {
  database: "base_de_donnees",
  field: "champ",
  criteria: "criteres",
};

export const FR_DATABASE_FORMULA_FUNCTION_LOCALE_BUNDLE: FormulaFunctionLocaleBundle = {
  locale: "fr",
  functions: {
    daverage: {
      displayName: "BDMOYENNE",
      parameters: DATABASE_PARAMETERS,
    },
    dcount: {
      displayName: "BDNB",
      parameters: DATABASE_PARAMETERS,
    },
    dcounta: {
      displayName: "BDNBVAL",
      parameters: DATABASE_PARAMETERS,
    },
    dget: {
      displayName: "BDLIRE",
      parameters: DATABASE_PARAMETERS,
    },
    dmax: {
      displayName: "BDMAX",
      parameters: DATABASE_PARAMETERS,
    },
    dmin: {
      displayName: "BDMIN",
      parameters: DATABASE_PARAMETERS,
    },
    dproduct: {
      displayName: "BDPRODUIT",
      parameters: DATABASE_PARAMETERS,
    },
    dstdev: {
      displayName: "BDECARTYPE",
      parameters: DATABASE_PARAMETERS,
    },
    dstdevp: {
      displayName: "BDECARTYPEP",
      parameters: DATABASE_PARAMETERS,
    },
    dsum: {
      displayName: "BDSOMME",
      parameters: DATABASE_PARAMETERS,
    },
    dvar: {
      displayName: "BDVAR",
      parameters: DATABASE_PARAMETERS,
    },
    dvarp: {
      displayName: "BDVARP",
      parameters: DATABASE_PARAMETERS,
    },
  },
};

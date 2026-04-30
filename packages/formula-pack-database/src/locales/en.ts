import type { FormulaFunctionLocaleBundle } from "@msheet/formula/function-locale-bundle";

const DATABASE_PARAMETERS = {
  database: "database",
  field: "field",
  criteria: "criteria",
};

export const EN_DATABASE_FORMULA_FUNCTION_LOCALE_BUNDLE: FormulaFunctionLocaleBundle = {
  locale: "en",
  functions: {
    daverage: { parameters: DATABASE_PARAMETERS },
    dcount: { parameters: DATABASE_PARAMETERS },
    dcounta: { parameters: DATABASE_PARAMETERS },
    dget: { parameters: DATABASE_PARAMETERS },
    dmax: { parameters: DATABASE_PARAMETERS },
    dmin: { parameters: DATABASE_PARAMETERS },
    dproduct: { parameters: DATABASE_PARAMETERS },
    dstdev: { parameters: DATABASE_PARAMETERS },
    dstdevp: { parameters: DATABASE_PARAMETERS },
    dsum: { parameters: DATABASE_PARAMETERS },
    dvar: { parameters: DATABASE_PARAMETERS },
    dvarp: { parameters: DATABASE_PARAMETERS },
  },
};

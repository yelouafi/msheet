import type { FormulaFunctionLocaleBundle } from "@msheet/formula/function-locale-bundle";

export const FR_CONVERSION_FORMULA_FUNCTION_LOCALE_BUNDLE: FormulaFunctionLocaleBundle = {
  locale: "fr",
  functions: {
    base: {
      parameters: {
        number: "nombre",
        radix: "base",
        min_length: "longueur_min",
      },
    },
    bin2dec: {
      parameters: {
        number: "nombre",
      },
    },
    bin2hex: {
      parameters: {
        number: "nombre",
        places: "places",
      },
    },
    bin2oct: {
      parameters: {
        number: "nombre",
        places: "places",
      },
    },
    datevalue: {
      displayName: "DATEVAL",
      parameters: {
        date_text: "texte_date",
      },
    },
    dec2bin: {
      parameters: {
        number: "nombre",
        places: "places",
      },
    },
    dec2hex: {
      parameters: {
        number: "nombre",
        places: "places",
      },
    },
    dec2oct: {
      parameters: {
        number: "nombre",
        places: "places",
      },
    },
    decimal: {
      parameters: {
        text: "texte",
        radix: "base",
      },
    },
    hex2bin: {
      parameters: {
        number: "nombre",
        places: "places",
      },
    },
    hex2dec: {
      parameters: {
        number: "nombre",
      },
    },
    hex2oct: {
      parameters: {
        number: "nombre",
        places: "places",
      },
    },
    numbervalue: {
      parameters: {
        text: "texte",
        decimal_separator: "separateur_decimal",
        group_separator: "separateur_groupe",
      },
    },
    oct2bin: {
      parameters: {
        number: "nombre",
        places: "places",
      },
    },
    oct2dec: {
      parameters: {
        number: "nombre",
      },
    },
    oct2hex: {
      parameters: {
        number: "nombre",
        places: "places",
      },
    },
    timevalue: {
      displayName: "TEMPSVAL",
      parameters: {
        time_text: "texte_heure",
      },
    },
    value: {
      displayName: "CNUM",
      parameters: {
        text: "texte",
      },
    },
  },
};

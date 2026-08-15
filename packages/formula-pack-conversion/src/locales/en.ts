import type { FormulaFunctionLocaleBundle } from "@msheet/formula/function-locale-bundle";

export const EN_CONVERSION_FORMULA_FUNCTION_LOCALE_BUNDLE: FormulaFunctionLocaleBundle = {
  locale: "en",
  functions: {
    base: {
      parameters: {
        number: "number",
        radix: "radix",
        min_length: "min_length",
      },
    },
    bin2dec: {
      parameters: {
        number: "number",
      },
    },
    bin2hex: {
      parameters: {
        number: "number",
        places: "places",
      },
    },
    bin2oct: {
      parameters: {
        number: "number",
        places: "places",
      },
    },
    datevalue: {
      parameters: {
        date_text: "date_text",
      },
    },
    dec2bin: {
      parameters: {
        number: "number",
        places: "places",
      },
    },
    dec2hex: {
      parameters: {
        number: "number",
        places: "places",
      },
    },
    dec2oct: {
      parameters: {
        number: "number",
        places: "places",
      },
    },
    decimal: {
      parameters: {
        text: "text",
        radix: "radix",
      },
    },
    hex2bin: {
      parameters: {
        number: "number",
        places: "places",
      },
    },
    hex2dec: {
      parameters: {
        number: "number",
      },
    },
    hex2oct: {
      parameters: {
        number: "number",
        places: "places",
      },
    },
    numbervalue: {
      parameters: {
        text: "text",
        decimal_separator: "decimal_separator",
        group_separator: "group_separator",
      },
    },
    oct2bin: {
      parameters: {
        number: "number",
        places: "places",
      },
    },
    oct2dec: {
      parameters: {
        number: "number",
      },
    },
    oct2hex: {
      parameters: {
        number: "number",
        places: "places",
      },
    },
    timevalue: {
      parameters: {
        time_text: "time_text",
      },
    },
    value: {
      parameters: {
        text: "text",
      },
    },
  },
};

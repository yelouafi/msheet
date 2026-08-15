import type { FormulaFunctionLocaleBundle } from "@msheet/formula/function-locale-bundle";

export const EN_TEXT_FORMULA_FUNCTION_LOCALE_BUNDLE: FormulaFunctionLocaleBundle = {
  locale: "en",
  functions: {
    arabic: {
      parameters: { text: "text" },
    },
    unichar: {
      parameters: { number: "number" },
    },
    unicode: {
      parameters: { text: "text" },
    },
    char: {
      parameters: { number: "number" },
    },
    code: {
      parameters: { text: "text" },
    },
    concatenate: {
      parseNames: ["CONCAT"],
      parameters: {
        text1: "text1",
        text2: "text2",
      },
    },
    textjoin: {
      parameters: {
        delimiter: "delimiter",
        ignore_empty: "ignore_empty",
        text1: "text1",
        text2: "text2",
      },
    },
    textbefore: {
      parameters: {
        text: "text",
        delimiter: "delimiter",
        instance_num: "instance_num",
        match_mode: "match_mode",
        match_end: "match_end",
        if_not_found: "if_not_found",
      },
    },
    textafter: {
      parameters: {
        text: "text",
        delimiter: "delimiter",
        instance_num: "instance_num",
        match_mode: "match_mode",
        match_end: "match_end",
        if_not_found: "if_not_found",
      },
    },
    left: {
      parameters: {
        text: "text",
        num_chars: "num_chars",
      },
    },
    right: {
      parameters: {
        text: "text",
        num_chars: "num_chars",
      },
    },
    mid: {
      parameters: {
        text: "text",
        start_num: "start_num",
        num_chars: "num_chars",
      },
    },
    len: {
      parameters: { text: "text" },
    },
    clean: {
      parameters: { text: "text" },
    },
    trim: {
      parameters: { text: "text" },
    },
    exact: {
      parameters: {
        text1: "text1",
        text2: "text2",
      },
    },
    substitute: {
      parameters: {
        text: "text",
        old_text: "old_text",
        new_text: "new_text",
        instance_num: "instance_num",
      },
    },
    replace: {
      parameters: {
        old_text: "old_text",
        start_num: "start_num",
        num_chars: "num_chars",
        new_text: "new_text",
      },
    },
    find: {
      parameters: {
        find_text: "find_text",
        within_text: "within_text",
        start_num: "start_num",
      },
    },
    search: {
      parameters: {
        find_text: "find_text",
        within_text: "within_text",
        start_num: "start_num",
      },
    },
    proper: {
      parameters: { text: "text" },
    },
    rept: {
      parameters: {
        text: "text",
        number_times: "number_times",
      },
    },
    upper: {
      parameters: { text: "text" },
    },
    lower: {
      parameters: { text: "text" },
    },
    roman: {
      parameters: {
        number: "number",
        form: "form",
      },
    },
    t: {
      parameters: { value: "value" },
    },
    textsplit: {
      parameters: {
        text: "text",
        col_delimiter: "col_delimiter",
        row_delimiter: "row_delimiter",
        ignore_empty: "ignore_empty",
        match_mode: "match_mode",
        pad_with: "pad_with",
      },
    },
    valuetotext: {
      parameters: {
        value: "value",
        format: "format",
      },
    },
    arraytotext: {
      parameters: {
        array: "array",
        format: "format",
      },
    },
    regexextract: {
      parameters: {
        text: "text",
        regular_expression: "regular_expression",
        return_mode: "return_mode",
        case_sensitivity: "case_sensitivity",
      },
    },
    regexreplace: {
      parameters: {
        text: "text",
        regular_expression: "regular_expression",
        replacement: "replacement",
        occurrence: "occurrence",
        case_sensitivity: "case_sensitivity",
      },
    },
    regextest: {
      parameters: {
        text: "text",
        regular_expression: "regular_expression",
        case_sensitivity: "case_sensitivity",
      },
    },
    regexmatch: {
      parameters: {
        text: "text",
        regular_expression: "regular_expression",
      },
    },
    bahttext: {
      parameters: { number: "number" },
    },
  },
};

import type { FormulaFunctionLocaleBundle } from "@msheet/formula/function-locale-bundle";

export const FR_TEXT_FORMULA_FUNCTION_LOCALE_BUNDLE: FormulaFunctionLocaleBundle = {
  locale: "fr",
  functions: {
    arabic: {
      displayName: "CHIFFRE.ARABE",
      parameters: { text: "texte" },
    },
    unichar: {
      parameters: { number: "nombre" },
    },
    unicode: {
      parameters: { text: "texte" },
    },
    char: {
      parameters: { number: "nombre" },
    },
    code: {
      parameters: { text: "texte" },
    },
    concatenate: {
      displayName: "CONCATENER",
      parameters: {
        text1: "texte1",
        text2: "texte2",
      },
    },
    textjoin: {
      displayName: "JOINDRE.TEXTE",
      parameters: {
        delimiter: "delimiteur",
        ignore_empty: "ignorer_vide",
        text1: "texte1",
        text2: "texte2",
      },
    },
    textbefore: {
      displayName: "TEXTEAVANT",
      parameters: {
        text: "texte",
        delimiter: "delimiteur",
        instance_num: "no_instance",
        match_mode: "mode_correspondance",
        match_end: "correspondance_fin",
        if_not_found: "si_non_trouve",
      },
    },
    textafter: {
      displayName: "TEXTEAPRES",
      parameters: {
        text: "texte",
        delimiter: "delimiteur",
        instance_num: "no_instance",
        match_mode: "mode_correspondance",
        match_end: "correspondance_fin",
        if_not_found: "si_non_trouve",
      },
    },
    left: {
      displayName: "GAUCHE",
      parameters: {
        text: "texte",
        num_chars: "no_car",
      },
    },
    right: {
      displayName: "DROITE",
      parameters: {
        text: "texte",
        num_chars: "no_car",
      },
    },
    mid: {
      displayName: "STXT",
      parameters: {
        text: "texte",
        start_num: "no_depart",
        num_chars: "no_car",
      },
    },
    len: {
      displayName: "NBCAR",
      parameters: { text: "texte" },
    },
    clean: {
      parameters: { text: "texte" },
    },
    trim: {
      displayName: "SUPPRESPACE",
      parameters: { text: "texte" },
    },
    exact: {
      parameters: {
        text1: "texte1",
        text2: "texte2",
      },
    },
    substitute: {
      displayName: "SUBSTITUE",
      parameters: {
        text: "texte",
        old_text: "ancien_texte",
        new_text: "nouveau_texte",
        instance_num: "no_instance",
      },
    },
    replace: {
      displayName: "REMPLACE",
      parameters: {
        old_text: "ancien_texte",
        start_num: "no_depart",
        num_chars: "no_car",
        new_text: "nouveau_texte",
      },
    },
    find: {
      displayName: "TROUVE",
      parameters: {
        find_text: "texte_cherche",
        within_text: "dans_texte",
        start_num: "no_depart",
      },
    },
    search: {
      displayName: "CHERCHE",
      parameters: {
        find_text: "texte_cherche",
        within_text: "dans_texte",
        start_num: "no_depart",
      },
    },
    proper: {
      displayName: "NOMPROPRE",
      parameters: { text: "texte" },
    },
    rept: {
      parameters: {
        text: "texte",
        number_times: "nombre_fois",
      },
    },
    upper: {
      displayName: "MAJUSCULE",
      parameters: { text: "texte" },
    },
    lower: {
      displayName: "MINUSCULE",
      parameters: { text: "texte" },
    },
    roman: {
      displayName: "ROMAIN",
      parameters: {
        number: "nombre",
        form: "forme",
      },
    },
    t: {
      parameters: { value: "valeur" },
    },
    textsplit: {
      parameters: {
        text: "texte",
        col_delimiter: "delimiteur_col",
        row_delimiter: "delimiteur_lig",
        ignore_empty: "ignorer_vide",
        match_mode: "mode_correspondance",
        pad_with: "remplir_avec",
      },
    },
    valuetotext: {
      parameters: {
        value: "valeur",
        format: "format",
      },
    },
    arraytotext: {
      parameters: {
        array: "matrice",
        format: "format",
      },
    },
    regexextract: {
      parameters: {
        text: "texte",
        regular_expression: "expression_reguliere",
        return_mode: "mode_retour",
        case_sensitivity: "sensibilite_casse",
      },
    },
    regexreplace: {
      parameters: {
        text: "texte",
        regular_expression: "expression_reguliere",
        replacement: "remplacement",
        occurrence: "occurrence",
        case_sensitivity: "sensibilite_casse",
      },
    },
    regextest: {
      parameters: {
        text: "texte",
        regular_expression: "expression_reguliere",
        case_sensitivity: "sensibilite_casse",
      },
    },
    regexmatch: {
      parameters: {
        text: "texte",
        regular_expression: "expression_reguliere",
      },
    },
    bahttext: {
      parameters: { number: "nombre" },
    },
  },
};

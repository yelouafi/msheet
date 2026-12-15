import type { FormulaFunctionLocaleBundle } from "@msheet/formula/function-locale-bundle";

export const FR_REFERENCE_FORMULA_FUNCTION_LOCALE_BUNDLE: FormulaFunctionLocaleBundle = {
  locale: "fr",
  functions: {
    areas: {
      displayName: "ZONES",
      parameters: {
        reference: "reference",
      },
    },
    hyperlink: {
      displayName: "LIEN_HYPERTEXTE",
      description: "Crée un lien vers une adresse Web ou un emplacement du classeur.",
      parameters: {link_location:"emplacement_lien",friendly_name:"nom_convivial"},
    },
    address: {
      displayName: "ADRESSE",
      parameters: {
        row_num: "no_lig",
        col_num: "no_col",
        abs_num: "no_abs",
        a1: "a1",
        sheet_text: "texte_feuille",
      },
    },
    choose: {
      displayName: "CHOISIR",
      parameters: {
        index_num: "no_index",
        value1: "valeur1",
        value2: "valeur2",
      },
    },
    column: {
      displayName: "COLONNE",
      parameters: {
        ref: "reference",
      },
    },
    columns: {
      displayName: "COLONNES",
      parameters: {
        array: "matrice",
      },
    },
    formulatext: {
      displayName: "FORMULETEXTE",
      parameters: {
        ref: "reference",
      },
    },
    getpivotdata: {
      displayName: "LIREDONNEESTABCROISDYNAMIQUE",
      parameters: {
        data_field: "champ_donnees",
        pivot_table: "tableau_croise_dyn",
        field: "champ",
        item: "element",
      },
    },
    index: {
      parameters: {
        array: "matrice",
        row_num: "no_lig",
        column_num: "no_col",
      },
    },
    indirect: {
      parameters: {
        ref_text: "texte_ref",
        a1: "a1",
      },
    },
    lookup: {
      displayName: "RECHERCHE",
      parameters: {
        lookup_value: "valeur_cherchee",
        lookup_array: "matrice_cherchee",
        return_array: "matrice_retour",
      },
    },
    offset: {
      displayName: "DECALER",
      parameters: {
        reference: "reference",
        rows: "lignes",
        cols: "colonnes",
        height: "hauteur",
        width: "largeur",
      },
    },
    row: {
      displayName: "LIGNE",
      parameters: {
        ref: "reference",
      },
    },
    rows: {
      displayName: "LIGNES",
      parameters: {
        array: "matrice",
      },
    },
  },
};

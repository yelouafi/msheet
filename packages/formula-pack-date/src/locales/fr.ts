import type { FormulaFunctionLocaleBundle } from "@msheet/formula/function-locale-bundle";

export const FR_DATE_FORMULA_FUNCTION_LOCALE_BUNDLE: FormulaFunctionLocaleBundle = {
  locale: "fr",
  functions: {
    date: {
      parameters: {
        year: "annee",
        month: "mois",
        day: "jour",
      },
    },
    day: {
      displayName: "JOUR",
      parameters: {
        serial_number: "no_serie",
      },
    },
    datedif: {
      parameters: {
        start_date: "date_debut",
        end_date: "date_fin",
        unit: "unite",
      },
    },
    days: {
      displayName: "JOURS",
      parameters: {
        end_date: "date_fin",
        start_date: "date_debut",
      },
    },
    days360: {
      displayName: "JOURS360",
      parameters: {
        start_date: "date_debut",
        end_date: "date_fin",
        method: "methode",
      },
    },
    edate: {
      displayName: "MOIS.DECALER",
      parameters: {
        start_date: "date_debut",
        months: "mois",
      },
    },
    eomonth: {
      displayName: "FIN.MOIS",
      parameters: {
        start_date: "date_debut",
        months: "mois",
      },
    },
    epochtodate: {
      parameters: {
        timestamp: "horodatage",
        unit: "unite",
      },
    },
    hour: {
      displayName: "HEURE",
      parameters: {
        serial_number: "no_serie",
      },
    },
    isoweeknum: {
      displayName: "NO.SEMAINE.ISO",
      parameters: {
        date: "date",
      },
    },
    minute: {
      parameters: {
        serial_number: "no_serie",
      },
    },
    month: {
      displayName: "MOIS",
      parameters: {
        serial_number: "no_serie",
      },
    },
    networkdays: {
      displayName: "NB.JOURS.OUVRES",
      parameters: {
        start_date: "date_debut",
        end_date: "date_fin",
        holidays: "jours_feries",
      },
    },
    networkdays_intl: {
      displayName: "NB.JOURS.OUVRES.INTL",
      parameters: {
        start_date: "date_debut",
        end_date: "date_fin",
        weekend: "weekend",
        holidays: "jours_feries",
      },
    },
    now: {
      displayName: "MAINTENANT",
      parameters: {},
    },
    second: {
      displayName: "SECONDE",
      parameters: {
        serial_number: "no_serie",
      },
    },
    time: {
      displayName: "TEMPS",
      parameters: {
        hour: "heure",
        minute: "minute",
        second: "seconde",
      },
    },
    today: {
      displayName: "AUJOURDHUI",
      parameters: {},
    },
    weekday: {
      displayName: "JOURSEM",
      parameters: {
        serial_number: "no_serie",
        return_type: "type_retour",
      },
    },
    weeknum: {
      displayName: "NO.SEMAINE",
      parameters: {
        serial_number: "no_serie",
        return_type: "type_retour",
      },
    },
    workday: {
      displayName: "SERIE.JOUR.OUVRE",
      parameters: {
        start_date: "date_debut",
        days: "jours",
        holidays: "jours_feries",
      },
    },
    workday_intl: {
      displayName: "SERIE.JOUR.OUVRE.INTL",
      parameters: {
        start_date: "date_debut",
        days: "jours",
        weekend: "weekend",
        holidays: "jours_feries",
      },
    },
    year: {
      displayName: "ANNEE",
      parameters: {
        serial_number: "no_serie",
      },
    },
    yearfrac: {
      displayName: "FRACTION.ANNEE",
      parameters: {
        start_date: "date_debut",
        end_date: "date_fin",
        basis: "base",
      },
    },
  },
};

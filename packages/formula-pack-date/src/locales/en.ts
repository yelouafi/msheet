import type { FormulaFunctionLocaleBundle } from "@msheet/formula/function-locale-bundle";

export const EN_DATE_FORMULA_FUNCTION_LOCALE_BUNDLE: FormulaFunctionLocaleBundle = {
  locale: "en",
  functions: {
    date: {
      parameters: {
        year: "year",
        month: "month",
        day: "day",
      },
    },
    day: {
      parameters: {
        serial_number: "serial_number",
      },
    },
    datedif: {
      parameters: {
        start_date: "start_date",
        end_date: "end_date",
        unit: "unit",
      },
    },
    days: {
      parameters: {
        end_date: "end_date",
        start_date: "start_date",
      },
    },
    days360: {
      parameters: {
        start_date: "start_date",
        end_date: "end_date",
        method: "method",
      },
    },
    edate: {
      parameters: {
        start_date: "start_date",
        months: "months",
      },
    },
    eomonth: {
      parameters: {
        start_date: "start_date",
        months: "months",
      },
    },
    epochtodate: {
      parameters: {
        timestamp: "timestamp",
        unit: "unit",
      },
    },
    hour: {
      parameters: {
        serial_number: "serial_number",
      },
    },
    isoweeknum: {
      parameters: {
        date: "date",
      },
    },
    minute: {
      parameters: {
        serial_number: "serial_number",
      },
    },
    month: {
      parameters: {
        serial_number: "serial_number",
      },
    },
    networkdays: {
      parameters: {
        start_date: "start_date",
        end_date: "end_date",
        holidays: "holidays",
      },
    },
    networkdays_intl: {
      parameters: {
        start_date: "start_date",
        end_date: "end_date",
        weekend: "weekend",
        holidays: "holidays",
      },
    },
    now: { parameters: {} },
    second: {
      parameters: {
        serial_number: "serial_number",
      },
    },
    time: {
      parameters: {
        hour: "hour",
        minute: "minute",
        second: "second",
      },
    },
    today: { parameters: {} },
    weekday: {
      parameters: {
        serial_number: "serial_number",
        return_type: "return_type",
      },
    },
    weeknum: {
      parameters: {
        serial_number: "serial_number",
        return_type: "return_type",
      },
    },
    workday: {
      parameters: {
        start_date: "start_date",
        days: "days",
        holidays: "holidays",
      },
    },
    workday_intl: {
      parameters: {
        start_date: "start_date",
        days: "days",
        weekend: "weekend",
        holidays: "holidays",
      },
    },
    year: {
      parameters: {
        serial_number: "serial_number",
      },
    },
    yearfrac: {
      parameters: {
        start_date: "start_date",
        end_date: "end_date",
        basis: "basis",
      },
    },
  },
};

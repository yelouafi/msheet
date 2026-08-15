import type { FormulaFunctionSignature } from "@msheet/formula/function-definition";
import {
  allowOmittedArguments,
  buildFunctionSignatures,
  opt,
  req,
  sig,
} from "@msheet/formula/function-signature-synthesis";
import { DATE_FUNCTIONS } from "./date";

const EXPLICIT_DATE_FORMULA_FUNCTION_SIGNATURES: Readonly<Record<string, FormulaFunctionSignature>> = {
  date: sig([req("year"), req("month"), req("day")]),
  day: sig([req("serial_number")]),
  datedif: sig([req("start_date"), req("end_date"), req("unit")]),
  days: sig([req("end_date"), req("start_date")]),
  days360: sig([req("start_date"), req("end_date"), opt("method")]),
  edate: sig([req("start_date"), req("months")]),
  eomonth: sig([req("start_date"), req("months")]),
  epochtodate: sig([req("timestamp"), opt("unit")]),
  hour: sig([req("serial_number")]),
  isoweeknum: sig([req("date")]),
  minute: sig([req("serial_number")]),
  month: sig([req("serial_number")]),
  networkdays: sig([req("start_date"), req("end_date"), opt("holidays")]),
  "networkdays_intl": allowOmittedArguments(sig([
    req("start_date"),
    req("end_date"),
    opt("weekend"),
    opt("holidays"),
  ])),
  now: sig([]),
  second: sig([req("serial_number")]),
  time: sig([req("hour"), req("minute"), req("second")]),
  today: sig([]),
  weekday: sig([req("serial_number"), opt("return_type")]),
  weeknum: sig([req("serial_number"), opt("return_type")]),
  workday: sig([req("start_date"), req("days"), opt("holidays")]),
  "workday_intl": allowOmittedArguments(sig([
    req("start_date"),
    req("days"),
    opt("weekend"),
    opt("holidays"),
  ])),
  year: sig([req("serial_number")]),
  yearfrac: sig([req("start_date"), req("end_date"), opt("basis")]),
};

export const DATE_FORMULA_FUNCTION_SIGNATURES = buildFunctionSignatures(
  DATE_FUNCTIONS,
  EXPLICIT_DATE_FORMULA_FUNCTION_SIGNATURES,
);

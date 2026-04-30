import { FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-date";
import type { FormulaFunctionDefinition } from "../function-definition";

export {
  differenceInUtcDays,
  getUsThirty360DayCount,
  getUtcDateFromSerial,
  getWholeDateSerialArg,
  getYearFraction,
} from "@msheet/formula-pack-date/date";

export const DATE_FUNCTIONS =
  (FORMULA_FUNCTION_PACK.functions ?? []) as readonly FormulaFunctionDefinition[];

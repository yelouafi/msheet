import type { FormulaFunctionPack } from "./function-pack";
import { BUILTIN_AGGREGATES_FUNCTION_PACK } from "./builtin-packs/aggregates";
import { BUILTIN_ARRAY_FUNCTION_PACK } from "./builtin-packs/array";
import { BUILTIN_ARRAY_REDUCERS_FUNCTION_PACK } from "./builtin-packs/array-reducers";
import { BUILTIN_CONVERSION_FUNCTION_PACK } from "./builtin-packs/conversion";
import { BUILTIN_DATABASE_FUNCTION_PACK } from "./builtin-packs/database";
import { BUILTIN_DATE_FUNCTION_PACK } from "./builtin-packs/date";
import { BUILTIN_ENGINEERING_FUNCTION_PACK } from "./builtin-packs/engineering";
import { BUILTIN_FINANCIAL_FUNCTION_PACK } from "./builtin-packs/financial";
import { BUILTIN_FORMATTING_FUNCTION_PACK } from "./builtin-packs/formatting";
import { BUILTIN_INFORMATION_FUNCTION_PACK } from "./builtin-packs/information";
import { BUILTIN_LOGICAL_FUNCTION_PACK } from "./builtin-packs/logical";
import { BUILTIN_LOOKUP_FUNCTION_PACK } from "./builtin-packs/lookup";
import { BUILTIN_MATH_FUNCTION_PACK } from "./builtin-packs/math";
import { BUILTIN_MATRIX_ALGEBRA_FUNCTION_PACK } from "./builtin-packs/matrix-algebra";
import { BUILTIN_REFERENCE_FUNCTION_PACK } from "./builtin-packs/reference";
import { BUILTIN_STATISTICS_FUNCTION_PACK } from "./builtin-packs/statistics";
import { BUILTIN_TEXT_FUNCTION_PACK } from "./builtin-packs/text";
import { mergeFormulaFunctionPacks } from "./builtin-packs/shared";

export const BUILTIN_FORMULA_FUNCTION_PACKS: readonly FormulaFunctionPack[] = [
  BUILTIN_AGGREGATES_FUNCTION_PACK,
  BUILTIN_CONVERSION_FUNCTION_PACK,
  BUILTIN_DATE_FUNCTION_PACK,
  BUILTIN_FORMATTING_FUNCTION_PACK,
  BUILTIN_INFORMATION_FUNCTION_PACK,
  BUILTIN_ARRAY_FUNCTION_PACK,
  BUILTIN_REFERENCE_FUNCTION_PACK,
  BUILTIN_LOOKUP_FUNCTION_PACK,
  BUILTIN_LOGICAL_FUNCTION_PACK,
  BUILTIN_TEXT_FUNCTION_PACK,
  BUILTIN_MATH_FUNCTION_PACK,
  BUILTIN_STATISTICS_FUNCTION_PACK,
  BUILTIN_FINANCIAL_FUNCTION_PACK,
  BUILTIN_ARRAY_REDUCERS_FUNCTION_PACK,
  BUILTIN_ENGINEERING_FUNCTION_PACK,
  BUILTIN_MATRIX_ALGEBRA_FUNCTION_PACK,
  BUILTIN_DATABASE_FUNCTION_PACK,
];

export const BUILTIN_FORMULA_FUNCTION_DEFINITIONS =
  BUILTIN_FORMULA_FUNCTION_PACKS.flatMap((pack) => pack.functions ?? []);

export const BUILTIN_FORMULA_FUNCTION_PACK = mergeFormulaFunctionPacks(
  "builtin",
  BUILTIN_FORMULA_FUNCTION_PACKS,
);

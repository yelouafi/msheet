import type { FormulaFunctionPack } from "@msheet/formula/function-pack";
import { mergeFormulaFunctionPacks } from "@msheet/formula/builtin-packs/shared";
import { FORMULA_FUNCTION_PACK as AGGREGATES_FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-aggregates";
import { FORMULA_FUNCTION_PACK as ARRAY_FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-array";
import { FORMULA_FUNCTION_PACK as ARRAY_REDUCERS_FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-array-reducers";
import { FORMULA_FUNCTION_PACK as CONVERSION_FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-conversion";
import { FORMULA_FUNCTION_PACK as DATABASE_FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-database";
import { FORMULA_FUNCTION_PACK as DATE_FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-date";
import { FORMULA_FUNCTION_PACK as ENGINEERING_FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-engineering";
import { FORMULA_FUNCTION_PACK as FORMATTING_FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-formatting";
import { FORMULA_FUNCTION_PACK as INFORMATION_FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-information";
import { FORMULA_FUNCTION_PACK as LOGICAL_FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-logical";
import { FORMULA_FUNCTION_PACK as LOOKUP_FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-lookup";
import { FORMULA_FUNCTION_PACK as MATH_FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-math";
import { FORMULA_FUNCTION_PACK as MATRIX_ALGEBRA_FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-matrix-algebra";
import { FORMULA_FUNCTION_PACK as REFERENCE_FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-reference";
import { FORMULA_FUNCTION_PACK as TEXT_FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-text";
import { BUILTIN_FINANCIAL_FUNCTION_PACK } from "@msheet/engine/formula/builtin-packs/financial";
import { BUILTIN_STATISTICS_FUNCTION_PACK } from "@msheet/engine/formula/builtin-packs/statistics";

export const FULL_PRESET_FORMULA_FUNCTION_PACKS: readonly FormulaFunctionPack[] = [
  AGGREGATES_FORMULA_FUNCTION_PACK,
  CONVERSION_FORMULA_FUNCTION_PACK,
  DATE_FORMULA_FUNCTION_PACK,
  FORMATTING_FORMULA_FUNCTION_PACK,
  INFORMATION_FORMULA_FUNCTION_PACK,
  ARRAY_FORMULA_FUNCTION_PACK,
  REFERENCE_FORMULA_FUNCTION_PACK,
  LOOKUP_FORMULA_FUNCTION_PACK,
  LOGICAL_FORMULA_FUNCTION_PACK,
  TEXT_FORMULA_FUNCTION_PACK,
  MATH_FORMULA_FUNCTION_PACK,
  BUILTIN_STATISTICS_FUNCTION_PACK,
  BUILTIN_FINANCIAL_FUNCTION_PACK,
  ARRAY_REDUCERS_FORMULA_FUNCTION_PACK,
  ENGINEERING_FORMULA_FUNCTION_PACK,
  MATRIX_ALGEBRA_FORMULA_FUNCTION_PACK,
  DATABASE_FORMULA_FUNCTION_PACK,
];

export const FULL_PRESET_FORMULA_FUNCTION_DEFINITIONS =
  FULL_PRESET_FORMULA_FUNCTION_PACKS.flatMap((pack) => pack.functions ?? []);

export const FULL_PRESET_FORMULA_FUNCTION_PACK = mergeFormulaFunctionPacks(
  "full-preset",
  FULL_PRESET_FORMULA_FUNCTION_PACKS,
);

export const FORMULA_FUNCTION_PACKS = FULL_PRESET_FORMULA_FUNCTION_PACKS;
export const FORMULA_FUNCTION_DEFINITIONS = FULL_PRESET_FORMULA_FUNCTION_DEFINITIONS;
export const FORMULA_FUNCTION_PACK = FULL_PRESET_FORMULA_FUNCTION_PACK;

import { isNumericValue } from "@msheet/core/numeric";
import type { EvalContext } from "./eval-context";
import type { FormulaResult } from "./reference-value";

export function isBlankValue(value: FormulaResult): boolean {
  return value === null || value === "";
}

export function toLookupNumber(value: FormulaResult, ctx: EvalContext): number | null {
  if (typeof value === "number") return value;
  if (isNumericValue(value)) return ctx.numeric.toApproxNumber(value);
  return null;
}

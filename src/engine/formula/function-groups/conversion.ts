import type { TemporalInputKind } from "../../temporal";
import type { FormulaFunctionDefinition } from "../function-definition";
import { SpreadsheetError, ErrorType, isError } from "../../core/errors";
import { coerceToText } from "../coercion";
import {
  isNumericValue,
  parseNumericInputWithSeparators,
} from "../../numeric";
import { parseTemporalInput } from "../../temporal";

function getTemporalValue(
  value: ReturnType<Parameters<FormulaFunctionDefinition["impl"]>[2]>,
  ctx: Parameters<FormulaFunctionDefinition["impl"]>[1],
): { serialNumber: number; kind: TemporalInputKind } | SpreadsheetError {
  if (typeof value === "number") {
    return { serialNumber: value, kind: "date-time" };
  }
  if (isNumericValue(value)) {
    return {
      serialNumber: ctx.numeric.toApproxNumber(value),
      kind: "date-time",
    };
  }
  if (typeof value !== "string") {
    return new SpreadsheetError(ErrorType.VALUE);
  }

  const temporal = parseTemporalInput(
    value,
    ctx.locale,
    ctx.dateOrderPreference ?? "browser",
  );
  return temporal ?? new SpreadsheetError(ErrorType.VALUE);
}

function getTimeFraction(serialNumber: number): number {
  const wholeDays = Math.floor(serialNumber);
  return serialNumber - wholeDays;
}

export const CONVERSION_FUNCTIONS: FormulaFunctionDefinition[] = [
  {
    id: "value",
    canonicalName: "VALUE",
    category: "conversion",
    localizedNames: {
      en: ["VALUE"],
      fr: ["CNUM"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      if (isError(value)) return value;
      if (typeof value === "number" || isNumericValue(value)) return value;

      const text = coerceToText(value, ctx.numeric);
      const numeric = parseNumericInputWithSeparators(text, {
        locale: ctx.locale,
        decimalSeparator: ctx.decimalSeparator,
        thousandsSeparator: ctx.thousandsSeparator,
      });
      if (numeric) return numeric;

      const temporal = parseTemporalInput(
        text,
        ctx.locale,
        ctx.dateOrderPreference ?? "browser",
      );
      if (temporal) return ctx.numeric.fromNumber(temporal.serialNumber);

      return new SpreadsheetError(ErrorType.VALUE);
    },
  },
  {
    id: "datevalue",
    canonicalName: "DATEVALUE",
    category: "conversion",
    localizedNames: {
      en: ["DATEVALUE"],
      fr: ["DATEVAL"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      if (isError(value)) return value;

      const temporal = getTemporalValue(value, ctx);
      if (isError(temporal)) return temporal;
      if (temporal.kind === "time") return new SpreadsheetError(ErrorType.VALUE);
      return ctx.numeric.fromNumber(Math.floor(temporal.serialNumber));
    },
  },
  {
    id: "timevalue",
    canonicalName: "TIMEVALUE",
    category: "conversion",
    localizedNames: {
      en: ["TIMEVALUE"],
      fr: ["TEMPSVAL"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      if (isError(value)) return value;

      const temporal = getTemporalValue(value, ctx);
      if (isError(temporal)) return temporal;
      return ctx.numeric.fromNumber(getTimeFraction(temporal.serialNumber));
    },
  },
];

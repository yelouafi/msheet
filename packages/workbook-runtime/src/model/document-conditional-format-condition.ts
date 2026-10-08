import type { ConditionalFormatCondition } from "@msheet/core/types";
import { normalizeDocumentColor } from "@msheet/core/document-colors";
import { ownData } from "../internal/owned-data";
import { readDocumentRecord as record } from "./document-record";

const fields = {
  cellValue: ["operator", "value", "value2"], text: ["operator", "value"], blank: ["operator"], error: ["operator"],
  duplicateValues: ["operator"], averageValues: ["operator"], date: ["operator", "value"], formula: ["formula"],
  rankedValues: ["direction", "mode", "value"], colorScale: ["minColor", "midColor", "maxColor", "min", "mid", "max"],
  dataBar: ["color", "negativeColor", "axisColor", "min", "max", "showValue"], iconSet: ["iconSet", "thresholds", "reverse", "showValue"],
} satisfies Record<ConditionalFormatCondition["type"], readonly string[]>;
function choice(input: unknown, values: readonly string[]): string {
  if (typeof input !== "string" || !values.includes(input)) throw new TypeError("Invalid conditional-format option.");
  return input;
}
function number(input: unknown): number {
  if (typeof input !== "number" || !Number.isFinite(input)) throw new TypeError("Invalid conditional-format number.");
  return input;
}
function formula(input: unknown): string {
  if (typeof input !== "string" || !input.startsWith("=") || input.length <= 1) throw new TypeError("Invalid conditional-format formula.");
  return input;
}
function formulaOperand(input: unknown) {
  const value = record(input, ["kind", "formula"]);
  if (value.kind !== "formula") throw new TypeError("Invalid conditional-format operand.");
  return {kind: "formula", formula: formula(value.formula)};
}
function operand(input: unknown, text = false) {
  return typeof input === (text ? "string" : "number") ? text ? input as string : number(input) : formulaOperand(input);
}
function color(input: unknown) {
  if (typeof input !== "string") throw new TypeError("Invalid conditional-format color.");
  const value = normalizeDocumentColor(input);
  if (!value) throw new TypeError("Invalid conditional-format color.");
  return value;
}
function stop(input: unknown, kind: "colorScale" | "dataBar" | "iconSet") {
  const value = record(input, kind === "iconSet" ? ["type", "value", "inclusive"] : ["type", "value"]);
  const type = choice(value.type, kind === "iconSet" ? ["number", "percent", "percentile", "formula"]
    : kind === "dataBar" ? ["min", "max", "number", "percent", "percentile", "formula"] : ["min", "mid", "max", "number", "percent", "percentile", "formula"]);
  if (type === "min" || type === "mid" || type === "max") { record(value, ["type"]); return {type}; }
  const decoded = type === "formula" ? formulaOperand(value.value) : kind === "iconSet" ? operand(value.value) : number(value.value);
  if ((type === "percent" || type === "percentile") && typeof decoded === "number" && (decoded < 0 || decoded > 100)) throw new TypeError("Invalid conditional-format percentage.");
  if (value.inclusive !== undefined && typeof value.inclusive !== "boolean") throw new TypeError("Invalid threshold inclusion.");
  return {type, value: decoded, ...(value.inclusive === undefined ? {} : {inclusive: value.inclusive})};
}

/** Persisted formulas are retained verbatim, including error references. No host
 * function registry or tolerant authoring normalizer rewrites saved semantics. */
export function decodeDocumentConditionalFormatCondition(input: unknown) {
  const value = record(input, ["type", ...new Set(Object.values(fields).flat())]);
  const type = choice(value.type, Object.keys(fields)) as ConditionalFormatCondition["type"];
  record(value, ["type", ...fields[type]]);
  const result: Record<string, unknown> = {type};
  switch (type) {
    case "formula": result.formula = formula(value.formula); break;
    case "cellValue": {
      result.operator = choice(value.operator, ["greaterThan", "greaterThanOrEqual", "lessThan", "lessThanOrEqual", "equalTo", "notEqualTo", "between", "notBetween"]);
      result.value = operand(value.value);
      const between = value.operator === "between" || value.operator === "notBetween";
      if (!between && Object.hasOwn(value, "value2")) throw new TypeError("Unexpected second conditional-format operand.");
      if (between) result.value2 = operand(value.value2);
      break;
    }
    case "text": result.operator = choice(value.operator, ["contains", "notContains", "beginsWith", "endsWith", "equalTo"]); result.value = operand(value.value, true); break;
    case "blank": result.operator = choice(value.operator, ["blank", "nonBlank"]); break;
    case "error": result.operator = choice(value.operator, ["error", "nonError"]); break;
    case "duplicateValues": result.operator = choice(value.operator, ["duplicate", "unique"]); break;
    case "averageValues": result.operator = choice(value.operator, ["aboveAverage", "belowAverage", "atOrAboveAverage", "atOrBelowAverage"]); break;
    case "date": {
      const relative = ["today", "yesterday", "tomorrow", "last7Days", "lastWeek", "thisWeek", "nextWeek", "lastMonth", "thisMonth", "nextMonth"];
      result.operator = choice(value.operator, [...relative, "dateIs", "dateBefore", "dateOnOrBefore", "dateAfter", "dateOnOrAfter"]);
      if (relative.includes(result.operator as string)) {
        if (Object.hasOwn(value, "value")) throw new TypeError("Relative dates cannot carry an operand.");
      } else result.value = operand(value.value);
      break;
    }
    case "rankedValues":
      result.direction = choice(value.direction, ["top", "bottom"]); result.mode = choice(value.mode, ["count", "percent"]); result.value = number(value.value);
      if (value.mode === "count" ? !Number.isSafeInteger(result.value) || (result.value as number) < 1 : (result.value as number) <= 0 || (result.value as number) > 100) throw new TypeError("Invalid conditional-format rank.");
      break;
    case "colorScale": case "dataBar": case "iconSet": {
      if (type === "colorScale") {
        result.minColor = color(value.minColor); result.maxColor = color(value.maxColor);
        if (value.midColor !== undefined) result.midColor = color(value.midColor);
        if (value.mid !== undefined) result.mid = stop(value.mid, type);
      } else if (type === "dataBar") {
        result.color = color(value.color);
        for (const key of ["negativeColor", "axisColor"]) if (value[key] !== undefined) result[key] = color(value[key]);
      } else {
        result.iconSet = choice(value.iconSet, ["3Arrows", "3ArrowsGray", "3TrafficLights1", "3TrafficLights2"]);
        if (!Array.isArray(value.thresholds) || value.thresholds.length !== 2) throw new TypeError("Expected two icon thresholds.");
        result.thresholds = [0, 1].map(index => {
          const field = Object.getOwnPropertyDescriptor(value.thresholds, String(index));
          if (!field || !("value" in field)) throw new TypeError("Invalid icon threshold entry.");
          return stop(field.value, type);
        });
      }
      if (type !== "iconSet") for (const key of ["min", "max"]) if (value[key] !== undefined) result[key] = stop(value[key], type);
      for (const key of ["showValue", "reverse"]) if (value[key] !== undefined) {
        if (typeof value[key] !== "boolean") throw new TypeError("Invalid conditional-format display flag.");
        result[key] = value[key];
      }
      break;
    }
  }
  return ownData(result as unknown as ConditionalFormatCondition);
}

import { isNumericValue, type NumericBackend } from "@msheet/core/numeric";
import {
  formatTemporalDisplay,
  resolveTemporalLocale,
  type DateOrderPreference,
} from "@msheet/core/temporal";
import type { CellValue } from "@msheet/core/types";
import { formatCellScalarValue } from "@msheet/formula/display-format";
import { getPivotGroupedMemberDisplayValue } from "./grouped-member-display";
import type { PivotSourceField } from "./types";

export interface PivotMemberDisplayOptions {
  dateOrderPreference?: DateOrderPreference;
  decimalSeparator?: string;
  locale?: string;
  thousandsSeparator?: string;
}

/** Formats a pivot member with the same semantic metadata as its source field. */
export function formatPivotMemberValue(
  value: CellValue,
  numericBackend: NumericBackend,
  field: PivotSourceField | undefined,
  options: PivotMemberDisplayOptions = {},
): string {
  const displayValue = getPivotGroupedMemberDisplayValue(field, value);
  if (displayValue === null) return "";
  if (typeof displayValue === "string") return displayValue;
  if (typeof displayValue === "boolean") {
    return formatCellScalarValue(
      displayValue,
      field?.displayFormat ? { displayFormat: field.displayFormat } : undefined,
      options.locale,
      options.decimalSeparator,
      options.thousandsSeparator,
      "cell",
      options.dateOrderPreference,
    );
  }
  if (isNumericValue(displayValue)) {
    const approximate = numericBackend.toApproxNumber(displayValue);
    if (field?.displayFormat) {
      return formatCellScalarValue(
        displayValue,
        { displayFormat: field.displayFormat },
        options.locale,
        options.decimalSeparator,
        options.thousandsSeparator,
        "cell",
        options.dateOrderPreference,
      );
    }
    if (
      field?.kind === "date"
      || field?.kind === "date-time"
      || field?.kind === "time"
    ) {
      // Member labels use display fields, preserving their canonical spelling.
      const preference = options.dateOrderPreference ?? "browser";
      return formatTemporalDisplay(
        approximate,
        field.kind,
        options.locale,
        preference === "browser" ? resolveTemporalLocale(options.locale).dateOrder : preference,
      );
    }
    return formatCellScalarValue(
      displayValue,
      undefined,
      options.locale,
      options.decimalSeparator,
      options.thousandsSeparator,
      "cell",
      options.dateOrderPreference,
    );
  }
  return displayValue.toString();
}

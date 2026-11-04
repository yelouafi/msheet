import {DISPLAY_FORMAT_DATE} from "@msheet/formula/display-format";
import type {XlsxCoreStyleRecord} from "@msheet/xlsx";

/** Locale short forms are an adapter policy; the format codec keeps invariant codes. */
export function importNumberFormat(code: string | undefined, builtInId: number | undefined): string | undefined {
  if (builtInId === 14) return DISPLAY_FORMAT_DATE;
  if (builtInId === 22) return "m/d/yyyy h:mm";
  return code;
}

export function exportNumberFormat(code: string | undefined): Pick<XlsxCoreStyleRecord, "numberFormat" | "numberFormatId"> {
  if (code === DISPLAY_FORMAT_DATE) return {numberFormat: "m/d/yy", numberFormatId: 14};
  if (code === "m/d/yyyy h:mm") return {numberFormat: "m/d/yy h:mm", numberFormatId: 22};
  return code ? {numberFormat: code} : {};
}

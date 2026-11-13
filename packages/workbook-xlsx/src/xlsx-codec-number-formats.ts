import {DISPLAY_FORMAT_DATE, DISPLAY_FORMAT_REGIONAL_DATE_TIME, isRegionalDateDisplayFormat} from "@msheet/formula/display-format";
import type {XlsxCoreStyleRecord} from "@msheet/xlsx";

/** Regional short dates use Excel's object-model codes, including custom-code entry. */
export function importNumberFormat(code: string | undefined, builtInId: number | undefined): string | undefined {
  if (builtInId === 14) return DISPLAY_FORMAT_DATE;
  if (builtInId === 22) return DISPLAY_FORMAT_REGIONAL_DATE_TIME;
  return isRegionalDateDisplayFormat(code) ? code!.toLowerCase() : code;
}

export function exportNumberFormat(code: string | undefined): Pick<XlsxCoreStyleRecord, "numberFormat" | "numberFormatId"> {
  if (isRegionalDateDisplayFormat(code)) {
    const numberFormat = code!.toLowerCase();
    return {numberFormat, numberFormatId: numberFormat === DISPLAY_FORMAT_DATE ? 14 : 22};
  }
  return code ? {numberFormat: code} : {};
}

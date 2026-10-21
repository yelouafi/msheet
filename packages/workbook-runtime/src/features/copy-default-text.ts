import {colorSpecsEqual, type ColorSpec} from "@msheet/core/colors";
import type {CellFormat} from "@msheet/core/types";
import type {Immutable} from "../internal/owned-data";
export function copyDefaultText(format: Immutable<CellFormat> | undefined, source: ColorSpec | undefined, destination: ColorSpec | undefined, hyperlink = false): Immutable<CellFormat> | undefined {
  if (hyperlink || format?.textColor !== undefined || colorSpecsEqual(source ?? "#000000", destination ?? "#000000")) return format;
  return {...format, textColor: source ?? "#000000"};
}

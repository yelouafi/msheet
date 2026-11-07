import type { CellFormat } from "@msheet/core/types";
import { mergeCellFormats } from "@msheet/core/cell-format";
import {normalizeColorSpec} from "@msheet/core/colors";
import type {ConcreteCellFormat} from "@msheet/core/types";
import { ownData } from "../internal/owned-data";
import { readDocumentRecord } from "./document-record";

export type EditableCellFormat = Omit<CellFormat, "dataBar" | "iconSet">;
export type CellFormattingPatch = {readonly [K in keyof EditableCellFormat]?: EditableCellFormat[K] | null};
const boolean = (value: unknown) => typeof value === "boolean";
const text = (value: unknown) => typeof value === "string";
const number = (value: unknown) => typeof value === "number" && Number.isFinite(value);
const choice = (...values: readonly unknown[]) => (value: unknown) => values.includes(value);
const validators: Record<keyof EditableCellFormat, (value: unknown) => boolean> = {
  bold: boolean, italic: boolean, underline: boolean, strikethrough: boolean, locked: boolean, hiddenFormula: boolean,
  fontFamily: text, fontSize: number, indent: number, displayFormat: text, displayFormatSource: choice("auto"),
  textColor: () => true,
  bgColor: () => true,
  align: choice("left", "center", "right", "centerAcrossSelection"), verticalAlign: choice("top", "middle", "bottom"), wrapStyle: choice("overflow", "wrap", "clip"),
};


/** Shared field contract for authored commands and document input. Document
 * values cannot contain command-only null deletion markers. */
export function prepareAuthoredFormatPatch(input: unknown, mode: "patch" | "document" = "patch"): Partial<EditableCellFormat> {
  const fields = readDocumentRecord(input, Object.keys(validators));
  const patch: Record<string, unknown> = Object.create(null);
  for (const [key, value] of Object.entries(fields)) {
    if ((value === null && mode === "document") || (value !== null && value !== undefined && !validators[key as keyof EditableCellFormat](value)))
      throw new TypeError(`Invalid cell format property: ${key}.`);
    patch[key] = value === null ? undefined : (key === "textColor" || key === "bgColor") && value !== undefined ? normalizeColorSpec(value) : value;
  }
  return ownData(patch) as Partial<EditableCellFormat>;
}

export function decodeDocumentCellFormat(input: unknown) {
  return ownData(mergeCellFormats(undefined, prepareAuthoredFormatPatch(input, "document")) ?? {});
}

/** Conditional rule styles deliberately remain concrete, including portable inputs. */
export function decodeConcreteRuleFormat(input: unknown): ConcreteCellFormat | undefined {
  const decoded = decodeDocumentCellFormat(input);
  const format = Object.keys(decoded).length ? decoded : undefined;
  if (format?.align === "centerAcrossSelection")
    throw new TypeError("Conditional-format rules cannot use centerAcrossSelection alignment.");
  if (format && [format.textColor, format.bgColor].some(color => color !== undefined && typeof color !== "string"))
    throw new TypeError("Conditional-format rule colors must be concrete RGB.");
  return format as ConcreteCellFormat | undefined;
}

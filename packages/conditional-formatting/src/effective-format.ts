import { cellKey } from "@msheet/core/cell-address";
import {
  mergeCellFormats,
  normalizeCellFormat,
} from "@msheet/core/cell-format";
import type {
  CellCoord,
  CellData,
  CellFormat,
  Worksheet,
} from "@msheet/core/types";
import { CONDITIONAL_FORMAT_KEYS } from "./constants";
import { getNormalizedConditionalFormatRules } from "./rule-normalization";
import { evaluateConditionalFormatRule } from "./rule-evaluation";
import type { ConditionalFormatEvaluationOptions } from "./types";
import {
  getColorScalePatch,
  getDataBarPatch,
  getIconSetPatch,
} from "./visual-formats";

export function getConditionalFormatPatch(
  sheet: Worksheet | undefined,
  coord: CellCoord,
  options: ConditionalFormatEvaluationOptions = {},
): CellFormat | undefined {
  if (!sheet?.conditionalFormats?.length) return undefined;

  const patch: Partial<CellFormat> = {};
  const assignedKeys = new Set<keyof CellFormat>();

  for (const rule of getNormalizedConditionalFormatRules(sheet.conditionalFormats)) {
    const rulePatch = rule.condition.type === "colorScale"
      ? getColorScalePatch(rule, sheet, coord, options)
      : rule.condition.type === "dataBar"
        ? getDataBarPatch(rule, sheet, coord, options)
        : rule.condition.type === "iconSet"
          ? getIconSetPatch(rule, sheet, coord, options)
        : evaluateConditionalFormatRule(rule, sheet, coord, options)
          ? rule.format
          : undefined;
    if (!rulePatch) continue;

    for (const key of CONDITIONAL_FORMAT_KEYS) {
      if (assignedKeys.has(key)) continue;
      const value = rulePatch[key];
      if (value === undefined) continue;
      (patch as Record<keyof CellFormat, CellFormat[keyof CellFormat] | undefined>)[key] = value;
      assignedKeys.add(key);
    }

    if (rule.stopIfTrue) break;
  }

  return normalizeCellFormat(patch);
}

export function getEffectiveCellFormat(
  sheet: Worksheet | undefined,
  coord: CellCoord,
  baseFormat?: CellFormat,
  options: ConditionalFormatEvaluationOptions = {},
): CellFormat | undefined {
  const patch = getConditionalFormatPatch(sheet, coord, options);
  return patch ? mergeCellFormats(baseFormat, patch) : baseFormat;
}

export function getEffectiveCellData(
  sheet: Worksheet | undefined,
  coord: CellCoord,
  options: ConditionalFormatEvaluationOptions = {},
): CellData | undefined {
  const cell = sheet?.cells[cellKey(coord.row, coord.col)];
  const patch = getConditionalFormatPatch(sheet, coord, options);

  if (!cell) {
    return patch ? { input: "", value: null, format: patch } : undefined;
  }

  if (!patch) return cell;

  return {
    ...cell,
    format: mergeCellFormats(cell.format, patch),
  };
}

import { readConditionalFormatCell, withConditionalFormatReadScope } from "./cell-reader";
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
import type { DeepReadonly } from "@msheet/core/readonly";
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
  sheet: DeepReadonly<Worksheet> | undefined,
  coord: CellCoord,
  options: ConditionalFormatEvaluationOptions = {},
): CellFormat | undefined {
  return withConditionalFormatReadScope(options, scoped => evaluateConditionalFormatPatch(sheet, coord, scoped));
}

function evaluateConditionalFormatPatch(
  sheet: DeepReadonly<Worksheet> | undefined,
  coord: CellCoord,
  options: ConditionalFormatEvaluationOptions = {},
): CellFormat | undefined {
  if (!sheet?.conditionalFormats?.length) return undefined;
  // Evaluation is input-only. Keep the compatibility cast isolated inside
  // this package while its internal rule evaluators retain mutable-era types.
  const evaluationSheet = sheet as Worksheet;

  const patch: Partial<CellFormat> = {};
  const assignedKeys = new Set<keyof CellFormat>();

  for (const rule of getNormalizedConditionalFormatRules(evaluationSheet.conditionalFormats)) {
    const rulePatch = rule.condition.type === "colorScale"
      ? getColorScalePatch(rule, evaluationSheet, coord, options)
      : rule.condition.type === "dataBar"
        ? getDataBarPatch(rule, evaluationSheet, coord, options)
        : rule.condition.type === "iconSet"
          ? getIconSetPatch(rule, evaluationSheet, coord, options)
        : evaluateConditionalFormatRule(rule, evaluationSheet, coord, options)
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
  sheet: DeepReadonly<Worksheet> | undefined,
  coord: CellCoord,
  baseFormat?: DeepReadonly<CellFormat>,
  options: ConditionalFormatEvaluationOptions = {},
): CellFormat | undefined {
  const patch = getConditionalFormatPatch(sheet, coord, options);
  return patch
    ? mergeCellFormats(baseFormat, patch)
    : baseFormat;
}

export function getEffectiveCellData(
  sheet: DeepReadonly<Worksheet> | undefined,
  coord: CellCoord,
  options: ConditionalFormatEvaluationOptions = {},
): DeepReadonly<CellData> | undefined {
  const cell = sheet ? readConditionalFormatCell(sheet, coord.row, coord.col, options) : undefined;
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

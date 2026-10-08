import {ownData} from "@msheet/core/owned-data";
import type {PivotAggregation} from "@msheet/core/pivot-definition";
import type {WorkbookPivotEditorData} from "@msheet/workbook-runtime";
export const WORKBOOK_PIVOT_AGGREGATIONS = ["sum", "count", "countNumbers", "average", "min", "max"] as const;
export interface WorkbookPivotMeasurePatch {
  readonly valueCalculation?: WorkbookPivotEditorData["report"]["definition"]["measures"][number]["valueCalculation"] | null;
  readonly caption?: string;
  readonly summarizeBy?: PivotAggregation;
  /** Null removes an explicit format, restoring the report's automatic format. */
  readonly displayFormat?: string | null;
}
export function prepareWorkbookPivotMeasure(data: WorkbookPivotEditorData, measureId: string, patch: WorkbookPivotMeasurePatch) {
  const rejected = (code = "invalidPivotMeasure") => ({status: "rejected" as const, code, message: "Expected supported value field settings."});
  const measure = data.report.definition.measures.find(item => item.id === measureId);
  if (!measure || !patch || typeof patch !== "object" || Array.isArray(patch)
    || Object.keys(patch).some(key => !["caption", "summarizeBy", "displayFormat", "valueCalculation"].includes(key))) return rejected();
  if (patch.caption !== undefined && (typeof patch.caption !== "string" || !patch.caption.trim() || patch.caption.length > 255)) return rejected("invalidPivotMeasureCaption");
  if (patch.summarizeBy !== undefined && !WORKBOOK_PIVOT_AGGREGATIONS.includes(patch.summarizeBy)
    || patch.displayFormat !== undefined && patch.displayFormat !== null && typeof patch.displayFormat !== "string") return rejected();
  const displayFormat = patch.displayFormat?.trim() || undefined;
  if (displayFormat && displayFormat.length > 255) return rejected("invalidPivotMeasureFormat");
  if (patch.caption !== undefined && data.report.definition.measures.some(item => item.id !== measureId
    && item.caption.trim().toLowerCase() === patch.caption!.trim().toLowerCase())) return rejected("duplicatePivotMeasureCaption");
  let caption = patch.caption?.trim() ?? measure.caption;
  const field = data.retained?.fields.find(field => field.id === measure.sourceFieldId)
    ?? data.retained?.sourceFields.find(field => field.id === measure.sourceFieldId);
  if (patch.caption === undefined && patch.summarizeBy !== undefined && patch.summarizeBy !== measure.summarizeBy && field) {
    const prefixes: Record<PivotAggregation, string> = {sum: "Sum", count: "Count", countNumbers: "Count Numbers", average: "Average", min: "Min", max: "Max"};
    const previous = `${prefixes[measure.summarizeBy]} of ${field.name}`, suffix = caption.slice(previous.length);
    const automatic = caption === previous || caption.startsWith(previous) && /^\d+$/.test(suffix)
      && Number.isSafeInteger(Number(suffix)) && Number(suffix) >= 2 && String(Number(suffix)) === suffix;
    if (automatic) {
      const base = `${prefixes[patch.summarizeBy]} of ${field.name}`;
      const used = new Set(data.report.definition.measures.filter(item => item.id !== measureId).map(item => item.caption.trim().toLowerCase()));
      caption = base; let index = 2; while (used.has(caption.toLowerCase())) caption = `${base}${index++}`;
    }
  }
  const next = {...measure,
    ...(patch.valueCalculation === undefined ? {} : {valueCalculation: patch.valueCalculation ?? {kind: "normal" as const}}),
    caption,
    ...(patch.summarizeBy === undefined ? {} : {summarizeBy: patch.summarizeBy}),
    ...(patch.displayFormat === undefined ? {} : {displayFormat}),
  };
  if (next.displayFormat === undefined) delete next.displayFormat;
  return {status: "prepared" as const, definition: ownData({...data.report.definition,
    measures: data.report.definition.measures.map(item => item.id === measureId ? next : item)})};
}

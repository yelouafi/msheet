import {ownData} from "@msheet/core/owned-data";
import type {ChartDefinition} from "@msheet/workbook-runtime";
import type {WorkbookSessionSnapshot} from "./workbook-session";
type Chart = NonNullable<ChartDefinition["chart"]>;
type Fields = Pick<Chart, "title" | "showTitle" | "showLegend" | "showGridlines" | "showCategoryAxis" | "showValueAxis" | "dataLabels"
  | "legend" | "style" | "dataLabelOptions" | "dataOptions">;
export type WorkbookChartPresentationPatch = {[Key in keyof Fields]?: Fields[Key] | null} & {
  readonly axes?: {[Key in keyof NonNullable<Chart["axes"]>]?: NonNullable<Chart["axes"]>[Key] | null} | null;
};
export interface WorkbookChartPresentationCommand {
  readonly kind: "session.patchChartPresentation";
  readonly objectId: string;
  readonly sheetId: string;
  readonly expectedRevision: number;
  readonly patch: WorkbookChartPresentationPatch;
}
const fields = new Set(["title", "showTitle", "showLegend", "showGridlines", "showCategoryAxis", "showValueAxis", "dataLabels", "legend", "style", "dataLabelOptions", "dataOptions", "axes"]);
const groups = new Set(["legend", "style", "dataLabelOptions", "dataOptions", "axes"]);
/** Presentation patches preserve source membership, authored series and object placement. */
export function prepareWorkbookChartPresentation(workbook: WorkbookSessionSnapshot["workbook"], command: WorkbookChartPresentationCommand) {
  const rejected = (message: string) => ({status: "rejected" as const, code: "invalidChartPatch", message});
  const object = workbook.object(command.objectId);
  if (object?.kind !== "chart" || object.sheetId !== command.sheetId || !workbook.sheets.some(sheet => sheet.id === object.sheetId && sheet.visibility === "visible"))
    return rejected("The chart is no longer available on this worksheet.");
  if (!command.patch || typeof command.patch !== "object" || Array.isArray(command.patch)) return rejected("Expected a chart presentation patch.");
  let chart = {...object.chart};
  for (const [key, value] of Object.entries(command.patch)) {
    if (!fields.has(key)) return rejected(`Unsupported chart presentation field: ${key}.`);
    if (value === null || value === undefined) {chart = Object.fromEntries(Object.entries(chart).filter(([name]) => name !== key)); continue;}
    if (groups.has(key)) {
      if (typeof value !== "object" || Array.isArray(value)) return rejected(`Expected chart ${key} options.`);
      if (key === "axes") {
        let axes = {...chart.axes};
        for (const [axis, patch] of Object.entries(value)) {
          if (!["primaryCategory", "primaryValue", "secondaryCategory", "secondaryValue"].includes(axis)) return rejected("Unknown chart axis.");
          if (patch === null || patch === undefined) axes = Object.fromEntries(Object.entries(axes).filter(([name]) => name !== axis));
          else {
            if (typeof patch !== "object" || Array.isArray(patch)) return rejected("Expected chart axis options.");
            const previous = Object.entries(axes).find(([name]) => name === axis)?.[1];
            axes = {...axes, [axis]: {...previous, ...patch}};
          }
        }
        chart = {...chart, axes};
      } else {
        const previous = Object.entries(chart).find(([name]) => name === key)?.[1];
        chart = {...chart, [key]: {...(previous && typeof previous === "object" ? previous : {}), ...value}};
      }
    } else chart = {...chart, [key]: value};
  }
  return ownData({status: "prepared" as const, command: {kind: "chart.update" as const, objectId: object.id,
    definition: {sheetId: object.sheetId, name: object.name, zIndex: object.zIndex, anchor: object.anchor, chart}}});
}

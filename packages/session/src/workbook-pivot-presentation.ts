import {ownData} from "@msheet/core/owned-data";
import type {PivotGrandTotalMode, PivotReportLayout, PivotStyleOptions} from "@msheet/core/pivot-definition";
import {DEFAULT_PIVOT_STYLE_OPTIONS} from "@msheet/pivot";
import type {WorkbookPivotEditorData} from "@msheet/workbook-runtime";
export interface WorkbookPivotPresentationPatch {
  readonly grandTotalMode?: PivotGrandTotalMode;
  readonly reportLayout?: PivotReportLayout;
  readonly repeatItemLabels?: boolean;
  readonly style?: Partial<PivotStyleOptions> | null;
}
const keys = ["grandTotalMode", "reportLayout", "repeatItemLabels", "style"];
const styleKeys = ["styleId", "showRowHeaders", "showColumnHeaders", "bandedRows", "bandedColumns"];
/** Whitelisted presentation fields cannot overwrite source or field placement. */
export function prepareWorkbookPivotPresentation(data: WorkbookPivotEditorData, patch: WorkbookPivotPresentationPatch) {
  const rejected = () => ({status: "rejected" as const, code: "invalidPivotPresentation", message: "Expected supported PivotTable presentation settings."});
  if (!patch || typeof patch !== "object" || Array.isArray(patch) || Object.keys(patch).some(key => !keys.includes(key))) return rejected();
  if (patch.style !== undefined && patch.style !== null && (typeof patch.style !== "object" || Array.isArray(patch.style)
    || Object.keys(patch.style).some(key => !styleKeys.includes(key)))) return rejected();
  if (patch.grandTotalMode !== undefined && !["rowsAndColumns", "rowsOnly", "columnsOnly", "off"].includes(patch.grandTotalMode)
    || patch.reportLayout !== undefined && !["tabular", "outline", "compact"].includes(patch.reportLayout)
    || patch.repeatItemLabels !== undefined && typeof patch.repeatItemLabels !== "boolean") return rejected();
  if (patch.style) for (const [key, value] of Object.entries(patch.style)) {
    if (value === undefined) continue;
    if (key === "styleId" ? !["none", "lightGreen", "mediumGreen"].includes(value as string) : typeof value !== "boolean") return rejected();
  }
  const stylePatch = Object.fromEntries(Object.entries(patch.style ?? {}).filter(([, value]) => value !== undefined));
  const current = data.report.definition;
  const definition = {...current,
    ...(patch.grandTotalMode === undefined ? {} : {grandTotalMode: patch.grandTotalMode}),
    ...(patch.reportLayout === undefined ? {} : {reportLayout: patch.reportLayout}),
    ...(patch.repeatItemLabels === undefined ? {} : {repeatItemLabels: patch.repeatItemLabels}),
    ...(patch.style === undefined ? {} : {style: patch.style === null ? {...DEFAULT_PIVOT_STYLE_OPTIONS} : {...current.style, ...stylePatch}}),
  };
  return {status: "prepared" as const, definition: ownData(definition)};
}

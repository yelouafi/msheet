import type {ChartSeriesStyle} from "./spreadsheet-ui-session";
import type {ChartEditorActions} from "./use-chart-editor-model";
import type {WorkbookChartPanelReadModel, WorkbookChartReferenceDraft, WorkbookChartReferenceHighlightSource} from "./spreadsheet-ui-session";

export const chartEditorCommandNames = [
  "addSeries", "dispatchCommand", "rememberCustomColor", "setCategoryColor", "setCategorySource",
  "setLegendVisible", "setSeriesColor", "setSeriesAxisGroup", "setSeriesStyle", "setSeriesName",
  "setSeriesRange", "setSeriesType", "setSourceOrientation", "setSourceRange", "setTitle", "setType",
  "moveSeries", "removeSeries", "updateAxis", "updateDataLabels", "updateDataOptions",
  "updateDisplayOptions", "updateLegend", "updateSource", "updateStyle",
] as const satisfies readonly (keyof ChartEditorActions)[];
type CommandName = typeof chartEditorCommandNames[number];
export type ChartEditorPanelCommands = {patchSeriesStyle?: (id: string, position: number, patch: ChartSeriesStyle) => boolean | Promise<boolean>} & Omit<ChartEditorActions, CommandName> & {
  [K in CommandName]: (...args: Parameters<ChartEditorActions[K]>) => boolean | Promise<boolean>;
};
export type ChartEditorPanelModel = {viewModel: WorkbookChartPanelReadModel | null; actions: ChartEditorPanelCommands;
  referenceCommands?: {submit(draft: WorkbookChartReferenceDraft): boolean | Promise<boolean>;
    highlight?(source: WorkbookChartReferenceHighlightSource | null): void;
  };
};

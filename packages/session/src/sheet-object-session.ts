import type { ChartPointRenderData } from "@msheet/charts";
import { legacyChartPointData } from "./legacy-chart-point-data";
import type {
  CellCoord,
  ChartAxesSpec,
  ChartAxisGroup,
  ChartAxisSpec,
  ChartDataSource,
  ChartDataLabelsSpec,
  ChartDataOptions,
  ChartLegendSpec,
  ChartRangeReference,
  ChartSeriesSpec,
  ChartSeriesStyle,
  ChartSheetObjectSpec,
  ChartSourceOrientation,
  ChartStyleSpec,
  ChartType,
  ResolvedChartData,
  ResolvedChartDataMapping,
  SelectionRange,
  SelectionState,
  SheetObject,
  SheetObjectAnchor,
  PivotTimelineLevel,
} from "@msheet/core/types";
import { isNumericValue, type NumericBackend } from "@msheet/core/numeric";
import { getSerialDateParts } from "@msheet/core/temporal";
import { normalizeChartSpec } from "@msheet/core/charts";
import { getVisibleNamedRanges } from "@msheet/core/named-ranges";
import {
  DEFAULT_CHART_SERIES_COLORS,
  SUPPORTED_CHART_RENDER_TYPES,
  getChartSeriesCapabilities,
  getChartCategoryColor,
  getChartSeriesColor,
  normalizeChartSeriesCombination,
} from "@msheet/charts";
import { normalizeBounds } from "@msheet/core/bounds";
import { getSelectionBounds } from "@msheet/core/selection";
import type { FormulaRef } from "@msheet/formula-language";
import {createPivotCellValueKey} from "@msheet/pivot";
import type {
  ResolvedBubbleRoleDefinition,
  ResolvedBubbleSeriesDefinition,
} from "@msheet/charts";
import type {
  PivotRefreshError,
  PivotSlicerMutationResult,
  PivotSlicerMutationTask,
} from "@msheet/workbook";
import type {
  PivotSourceFieldKind,
  PivotSourceMember,
} from "@msheet/pivot";
import type { SheetObjectAnchorInput } from "@msheet/core/sheet-objects";
import { DISPLAY_FORMAT_PLAIN_TEXT } from "@msheet/formula/display-format";
import { formatCellValue } from "./cell-display";
import {
  cellsForCellRange,
  formatCellRange,
  parseCellRangeText,
} from "./conditional-format-ranges";
import type { SpreadsheetChartSourceHighlightRange } from "./reference-highlight-session";
import type { SessionKernel } from "./session-kernel";
import { ChartEditorCommandSession } from "./chart-editor-command-session";
import { getPivotTableResultReferenceForBounds } from "./pivot-table-result-reference";
import type {
  SpreadsheetChartAxisKey,
  SpreadsheetChartDisplayOptionsPatch,
  SpreadsheetChartSeriesNameInput,
  SpreadsheetChartSeriesRangeTarget,
} from "./chart-editor-command-types";
import {
  createPivotFilterMembersFromMembers,
} from "./pivot-table-filter-read-model";
import type { PivotTableCommandQueue } from "./pivot-table-command-queue";
export type {
  SpreadsheetChartAxisKey,
  SpreadsheetChartDisplayOptionsPatch,
  SpreadsheetChartSeriesNameInput,
  SpreadsheetChartSeriesRangeTarget,
} from "./chart-editor-command-types";

export interface SheetObjectSessionState {
  activeSheetId: string;
  selection: SelectionState;
  selectedSheetObjectId: string | null;
}

export interface SheetObjectSessionStatePatch {
  activeSheetId?: string;
  editingCell?: CellCoord | null;
  editingSheetId?: string | null;
  editValue?: string;
  editCursorPos?: number;
  editorSelectionStart?: number;
  editorSelectionEnd?: number;
  formulaAutocompleteIndex?: number;
  formulaRefAnchor?: CellCoord | null;
  formulaRefCurrent?: CellCoord | null;
  formulaRefInsertPos?: number;
  formulaRefLength?: number;
  formulaRefSheetId?: string | null;
  formulaSignatureOptionIndex?: number;
  selection?: SelectionState;
  selectedSheetObjectId?: string | null;
}

export interface SheetObjectSessionContext
  extends SessionKernel<SheetObjectSessionState, SheetObjectSessionStatePatch> {
  buildSelectionState(anchor: CellCoord, extent: CellCoord, sheetId: string): SelectionState;
  notify(): void;
  pivotCommandQueue: PivotTableCommandQueue;
  resetEditingState(sheetId: string): SheetObjectSessionStatePatch;
  withDocumentHistoryResultAsync<T>(
    action: () => Promise<T>,
    shouldRecord?: (result: T) => boolean,
  ): Promise<T>;
}

export interface SpreadsheetSheetObjectReadModel {
  activeSheetId: string;
  chartDataByObjectId: Record<string, ChartPointRenderData | null>;
  objects: readonly SheetObject[];
  selectedObjectId: string | null;
}

export interface SpreadsheetPivotSlicerInsertFieldReadModel {
  command: Extract<
    SpreadsheetSheetObjectCommand,
    { kind: "createPivotSlicer" }
  >;
  id: string;
  kind: PivotSourceFieldKind;
  name: string;
}

export interface SpreadsheetPivotSlicerInsertReadModel {
  fields: readonly SpreadsheetPivotSlicerInsertFieldReadModel[];
  pivotTableId: string;
  pivotTableName: string;
}

export interface SpreadsheetPivotTimelineInsertFieldReadModel {
  command: Extract<
    SpreadsheetSheetObjectCommand,
    { kind: "createPivotTimeline" }
  >;
  id: string;
  kind: "date" | "date-time";
  name: string;
}

export interface SpreadsheetPivotTimelineInsertReadModel {
  fields: readonly SpreadsheetPivotTimelineInsertFieldReadModel[];
  pivotTableId: string;
  pivotTableName: string;
}

export interface SpreadsheetPivotChartInsertReadModel {
  command: Extract<
    SpreadsheetSheetObjectCommand,
    { kind: "createPivotChart" }
  >;
  pivotTableId: string;
  pivotTableName: string;
}

export type SpreadsheetPivotChartFieldArea =
  | "filters"
  | "axis"
  | "legend"
  | "values";

export interface SpreadsheetPivotChartFieldButtonReadModel {
  area: SpreadsheetPivotChartFieldArea;
  command: Extract<
    SpreadsheetSheetObjectCommand,
    { kind: "activatePivotTable" }
  >;
  id: string;
  isFiltered: boolean;
  label: string;
}

export interface SpreadsheetPivotChartReadModel {
  fields: readonly SpreadsheetPivotChartFieldButtonReadModel[];
  objectId: string;
  pivotTableId: string;
  pivotTableName: string;
  sourceId: string;
}

export interface SpreadsheetPivotSlicerMemberReadModel {
  count: number;
  isBlank: boolean;
  isSelected: boolean;
  key: string;
  label: string;
  toggleCommand?: Extract<
    SpreadsheetSheetObjectCommand,
    { kind: "setPivotSlicerSelection" }
  >;
}

export interface SpreadsheetPivotSlicerConnectionReadModel {
  pivotTableId: string;
  pivotTableName: string;
}

export interface SpreadsheetPivotSlicerConnectionOptionReadModel
  extends SpreadsheetPivotSlicerConnectionReadModel {
  isCompatible: boolean;
  isConnected: boolean;
  toggleCommand?: Extract<
    SpreadsheetSheetObjectCommand,
    { kind: "setPivotSlicerConnections" }
  >;
}

export interface SpreadsheetPivotTimelineBucketReadModel {
  count: number;
  extendCommand: Extract<
    SpreadsheetSheetObjectCommand,
    { kind: "setPivotTimelineRange" }
  >;
  isSelected: boolean;
  key: string;
  label: string;
  selectCommand: Extract<
    SpreadsheetSheetObjectCommand,
    { kind: "setPivotTimelineRange" }
  >;
}

export interface SpreadsheetPivotTimelineLevelOptionReadModel {
  command: Extract<
    SpreadsheetSheetObjectCommand,
    { kind: "setPivotTimelineLevel" }
  >;
  isActive: boolean;
  level: PivotTimelineLevel;
}

export interface SpreadsheetPivotTimelineReadModel {
  buckets: readonly SpreadsheetPivotTimelineBucketReadModel[];
  level: PivotTimelineLevel;
  levelOptions: readonly SpreadsheetPivotTimelineLevelOptionReadModel[];
  selectedEndBucketKey: string | null;
  selectedStartBucketKey: string | null;
}

export interface SpreadsheetPivotSlicerReadModel {
  applyCommand: Extract<
    SpreadsheetSheetObjectCommand,
    { kind: "setPivotSlicerSelection" }
  >;
  clearCommand: Extract<
    SpreadsheetSheetObjectCommand,
    { kind: "clearPivotSlicerSelection" }
  >;
  connectionOptions: readonly SpreadsheetPivotSlicerConnectionOptionReadModel[];
  connections: readonly SpreadsheetPivotSlicerConnectionReadModel[];
  fieldId: string;
  fieldName: string;
  isActive: boolean;
  isBusy: boolean;
  lastError?: PivotRefreshError;
  members: readonly SpreadsheetPivotSlicerMemberReadModel[];
  name: string;
  objectId: string;
  presentation: "list" | "timeline";
  selectedMemberKeys: readonly string[];
  sourceId: string;
  timeline?: SpreadsheetPivotTimelineReadModel;
}

export type SpreadsheetSheetObjectCommandResult =
  | {
      ok: true;
      changed: boolean;
    }
  | {
      ok: false;
      code: "invalidCommand" | "mutationFailed";
      error?: PivotRefreshError;
    };

interface PivotSlicerMutationState {
  lastError?: PivotRefreshError;
  request?: PivotSlicerMutationRequest;
}

interface PivotSlicerMutationRequest {
  affectedPivotTableIds: readonly string[];
  canceled: boolean;
  createTask(): PivotSlicerMutationTask;
  objectId: string;
  task?: PivotSlicerMutationTask;
}

export interface SpreadsheetChartEditorSeriesReadModel {
  allowedAxisGroups: readonly ChartAxisGroup[];
  axisGroup: ChartAxisGroup;
  bubbleSizeRangeText: string;
  bubbleSizeSheetId: string;
  chartTypeOverride: ChartType | null;
  compatibleChartTypes: readonly ChartType[];
  color: string;
  index: number;
  name: string;
  nameMode: "cell" | "text";
  nameOverride?: string;
  nameRangeText: string;
  nameSheetId: string;
  nameSourceOverridden: boolean;
  semanticKey?: string;
  sourceIndex: number | null;
  style?: ChartSeriesStyle;
  valuesRangeText: string;
  valuesSheetId: string;
  valuesSourceOverridden: boolean;
  xValuesRangeText: string;
  xValuesSheetId: string;
}

export interface SpreadsheetChartEditorCategoryReadModel {
  color: string;
  index: number;
  name: string;
}

export interface SpreadsheetChartEditorTableColumnOption {
  id: string;
  name: string;
}

export interface SpreadsheetChartEditorTableSourceOption {
  columns: readonly SpreadsheetChartEditorTableColumnOption[];
  id: string;
  name: string;
  sheetId: string;
  sheetName: string;
  showTotals: boolean;
}

export interface SpreadsheetChartEditorNamedRangeSourceOption {
  name: string;
  sheetId: string;
  sheetName: string;
}

export interface SpreadsheetChartEditorPivotTableSourceOption {
  id: string;
  name: string;
  sheetId: string;
  sheetName: string;
}

export interface SpreadsheetChartEditorReadModel {
  activeSheetId: string;
  axes: ChartAxesSpec;
  categoryCount: number;
  // Per-category entries with effective slice colors; only populated for
  // circular (pie/doughnut) charts, where colors apply per category.
  categoryItems: readonly SpreadsheetChartEditorCategoryReadModel[];
  categoryRange: SelectionRange | null;
  categoryRangeText: string;
  chartType: ChartType;
  chartTypes: readonly ChartType[];
  customColors: string[];
  dataLabels: boolean;
  dataLabelOptions: ChartDataLabelsSpec;
  dataMapping: ResolvedChartDataMapping | null;
  dataOptions: ChartDataOptions;
  legend: ChartLegendSpec;
  isPivotChart: boolean;
  namedRangeSourceOptions: readonly SpreadsheetChartEditorNamedRangeSourceOption[];
  objectId: string;
  series: readonly SpreadsheetChartEditorSeriesReadModel[];
  seriesColorPalette: readonly string[];
  seriesCount: number;
  showCategoryAxis: boolean;
  showGridlines: boolean;
  showLegend: boolean;
  showTitle: boolean;
  showValueAxis: boolean;
  sourceIncludeTotals: boolean;
  sourceKind: ChartDataSource["kind"] | null;
  sourceNamedRangeName: string | null;
  sourceRange: SelectionRange | null;
  sourceRangeText: string;
  sourceOrientation: ChartSourceOrientation | null;
  sourcePivotTableId: string | null;
  sourceSheetId: string | null;
  sourceTableColumnIds: readonly string[];
  sourceTableId: string | null;
  style: ChartStyleSpec;
  tableSourceOptions: readonly SpreadsheetChartEditorTableSourceOption[];
  pivotTableSourceOptions: readonly SpreadsheetChartEditorPivotTableSourceOption[];
  title: string;
}

export type SpreadsheetSheetObjectCommand =
  | {
      anchor?: SheetObjectAnchorInput;
      kind: "createPivotChart";
      pivotTableId: string;
      preferredCell?: CellCoord;
    }
  | {
      kind: "activatePivotTable";
      pivotTableId: string;
    }
  | {
      anchor?: SheetObjectAnchorInput;
      fieldId: string;
      kind: "createPivotSlicer";
      pivotTableId: string;
      preferredCell?: CellCoord;
    }
  | {
      anchor?: SheetObjectAnchorInput;
      fieldId: string;
      kind: "createPivotTimeline";
      pivotTableId: string;
      preferredCell?: CellCoord;
    }
  | {
      kind: "setPivotSlicerSelection";
      objectId: string;
      selectedMemberKeys: readonly string[];
    }
  | {
      kind: "clearPivotSlicerSelection";
      objectId: string;
    }
  | {
      kind: "setPivotSlicerConnections";
      objectId: string;
      pivotTableIds: readonly string[];
    }
  | {
      kind: "setPivotTimelineLevel";
      level: PivotTimelineLevel;
      objectId: string;
    }
  | {
      endBucketKey: string;
      kind: "setPivotTimelineRange";
      objectId: string;
      startBucketKey: string;
    }
  | {
      anchor?: SheetObjectAnchorInput;
      kind: "createChartSheetObject";
    }
  | {
      anchor?: SheetObjectAnchorInput;
      kind: "createChartFromSelection";
    }
  | {
      kind: "updateChartSpec";
      objectId: string;
      spec: ChartSheetObjectSpec;
    }
  | {
      kind: "updateChartSource";
      objectId: string;
      source?: ChartDataSource;
    }
  | {
      kind: "setChartTitle";
      objectId: string;
      title: string;
    }
  | {
      kind: "setChartType";
      objectId: string;
      chartType: ChartType;
    }
  | {
      axis: SpreadsheetChartAxisKey;
      kind: "updateChartAxis";
      objectId: string;
      patch: Partial<ChartAxisSpec> | null;
    }
  | {
      kind: "updateChartDataLabels";
      objectId: string;
      patch: Partial<ChartDataLabelsSpec>;
    }
  | {
      kind: "updateChartDataOptions";
      objectId: string;
      patch: Partial<ChartDataOptions>;
    }
  | {
      kind: "updateChartDisplayOptions";
      objectId: string;
      patch: SpreadsheetChartDisplayOptionsPatch;
    }
  | {
      kind: "updateChartLegend";
      objectId: string;
      patch: Partial<ChartLegendSpec>;
    }
  | {
      kind: "updateChartStyle";
      objectId: string;
      patch: Partial<ChartStyleSpec>;
    }
  | {
      axisGroup: ChartAxisGroup;
      kind: "setChartSeriesAxisGroup";
      objectId: string;
      seriesIndex: number;
    }
  | {
      chartType?: ChartType;
      kind: "setChartSeriesType";
      objectId: string;
      seriesIndex: number;
    }
  | {
      color?: string;
      kind: "addChartSeries";
      name?: string;
      objectId: string;
      valuesSource: ChartRangeReference;
    }
  | {
      kind: "moveChartSeries";
      objectId: string;
      seriesIndex: number;
      targetIndex: number;
    }
  | {
      kind: "removeChartSeries";
      objectId: string;
      seriesIndex: number;
    }
  | {
      kind: "setChartCategorySource";
      objectId: string;
      source?: ChartRangeReference;
    }
  | {
      input: SpreadsheetChartSeriesNameInput;
      kind: "setChartSeriesName";
      objectId: string;
      seriesIndex: number;
    }
  | {
      kind: "setChartSeriesRange";
      objectId: string;
      seriesIndex: number;
      source?: ChartRangeReference;
      target: SpreadsheetChartSeriesRangeTarget;
    }
  | {
      color?: string;
      kind: "setChartSeriesColor";
      objectId: string;
      seriesIndex: number;
    }
  | {
      kind: "setChartSeriesStyle";
      objectId: string;
      seriesIndex: number;
      style?: ChartSeriesStyle;
    }
  | {
      categoryIndex: number;
      color?: string;
      kind: "setChartCategoryColor";
      objectId: string;
    }
  | {
      categoryRange?: SelectionRange;
      kind: "setChartDataConfiguration";
      objectId: string;
      series: ChartSeriesSpec[];
    }
  | {
      kind: "setChartLegendVisible";
      objectId: string;
      visible: boolean;
    }
  | {
      kind: "setChartSourceOrientation";
      objectId: string;
      orientation: ChartSourceOrientation;
    }
  | {
      kind: "setChartSourceRange";
      objectId: string;
      range: SelectionRange;
      sheetId?: string;
    }
  | {
      kind: "selectSheetObject";
      objectId: string | null;
    }
  | {
      anchor: SheetObjectAnchor | SheetObjectAnchorInput;
      kind: "updateSheetObjectAnchor";
      objectId: string;
    }
  | {
      deltaX: number;
      deltaY: number;
      kind: "moveSheetObject";
      objectId: string;
    }
  | {
      height: number;
      kind: "resizeSheetObject";
      objectId: string;
      width: number;
    }
  | {
      kind: "duplicateSheetObject";
      objectId: string;
    }
  | {
      kind: "deleteSheetObject";
      objectId: string;
    };

export interface SpreadsheetSheetObjectSessionApi {
  activatePivotTable(pivotTableId: string): boolean;
  clearPivotSlicerSelection(objectId: string): SheetObject | null;
  createChartFromSelection(anchor?: SheetObjectAnchorInput): SheetObject | null;
  createPivotChart(
    pivotTableId: string,
    anchor?: SheetObjectAnchorInput,
  ): SheetObject | null;
  createChartObject(anchor?: SheetObjectAnchorInput): SheetObject | null;
  createPivotSlicer(
    pivotTableId: string,
    fieldId: string,
    anchor?: SheetObjectAnchorInput,
  ): SheetObject | null;
  createPivotTimeline(
    pivotTableId: string,
    fieldId: string,
    anchor?: SheetObjectAnchorInput,
  ): SheetObject | null;
  deleteObject(objectId: string): boolean;
  dispatchCommand(command: unknown): boolean;
  dispatchCommandAsync(command: unknown): Promise<SpreadsheetSheetObjectCommandResult>;
  duplicateObject(objectId: string): SheetObject | null;
  formatChartValue(value: number, displayFormat: string): string;
  formatChartSourceRange(range: Pick<SelectionRange, "start" | "end">): string;
  getChartSourceHighlightRefs(
    ranges: readonly SpreadsheetChartSourceHighlightRange[],
  ): FormulaRef[];
  getChartEditorReadModel(): SpreadsheetChartEditorReadModel | null;
  getChartValueDisplayFormat(objectId: string): string | null;
  getPivotSlicerInsertReadModel(): SpreadsheetPivotSlicerInsertReadModel | null;
  getPivotSlicerReadModel(objectId?: string): SpreadsheetPivotSlicerReadModel | null;
  getPivotChartInsertReadModel(): SpreadsheetPivotChartInsertReadModel | null;
  getPivotChartReadModel(objectId?: string): SpreadsheetPivotChartReadModel | null;
  getPivotTimelineInsertReadModel(): SpreadsheetPivotTimelineInsertReadModel | null;
  getReadModel(): SpreadsheetSheetObjectReadModel;
  parseChartSourceRangeText(text: string): SelectionRange | null;
  setChartType(objectId: string, chartType: ChartType): SheetObject | null;
  updateChartAxis(
    objectId: string,
    axis: SpreadsheetChartAxisKey,
    patch: Partial<ChartAxisSpec> | null,
  ): SheetObject | null;
  updateChartDataLabels(
    objectId: string,
    patch: Partial<ChartDataLabelsSpec>,
  ): SheetObject | null;
  updateChartDataOptions(
    objectId: string,
    patch: Partial<ChartDataOptions>,
  ): SheetObject | null;
  updateChartDisplayOptions(
    objectId: string,
    patch: SpreadsheetChartDisplayOptionsPatch,
  ): SheetObject | null;
  updateChartLegend(
    objectId: string,
    patch: Partial<ChartLegendSpec>,
  ): SheetObject | null;
  updateChartStyle(
    objectId: string,
    patch: Partial<ChartStyleSpec>,
  ): SheetObject | null;
  setChartSeriesAxisGroup(
    objectId: string,
    seriesIndex: number,
    axisGroup: ChartAxisGroup,
  ): SheetObject | null;
  setChartSeriesType(
    objectId: string,
    seriesIndex: number,
    chartType: ChartType | undefined,
  ): SheetObject | null;
  addChartSeries(
    objectId: string,
    valuesSource: ChartRangeReference,
    options?: { color?: string; name?: string },
  ): SheetObject | null;
  moveChartSeries(
    objectId: string,
    seriesIndex: number,
    targetIndex: number,
  ): SheetObject | null;
  removeChartSeries(objectId: string, seriesIndex: number): SheetObject | null;
  setChartCategorySource(
    objectId: string,
    source: ChartRangeReference | undefined,
  ): SheetObject | null;
  setChartSeriesName(
    objectId: string,
    seriesIndex: number,
    input: SpreadsheetChartSeriesNameInput,
  ): SheetObject | null;
  setChartSeriesRange(
    objectId: string,
    seriesIndex: number,
    target: SpreadsheetChartSeriesRangeTarget,
    source: ChartRangeReference | undefined,
  ): SheetObject | null;
  setChartDataConfiguration(
    objectId: string,
    series: readonly ChartSeriesSpec[],
    categoryRange: SelectionRange | undefined,
  ): SheetObject | null;
  setChartSeriesColor(objectId: string, seriesIndex: number, color: string | undefined): SheetObject | null;
  setChartSeriesStyle(objectId: string, seriesIndex: number, style: ChartSeriesStyle | undefined): SheetObject | null;
  setChartCategoryColor(objectId: string, categoryIndex: number, color: string | undefined): SheetObject | null;
  setChartLegendVisible(objectId: string, visible: boolean): SheetObject | null;
  setChartSourceRange(
    objectId: string,
    range: SelectionRange,
    sheetId?: string,
  ): SheetObject | null;
  setChartSourceOrientation(objectId: string, orientation: ChartSourceOrientation): SheetObject | null;
  setChartTitle(objectId: string, title: string): SheetObject | null;
  moveObject(objectId: string, deltaX: number, deltaY: number): SheetObject | null;
  resizeObject(objectId: string, width: number, height: number): SheetObject | null;
  selectObject(objectId: string | null): boolean;
  setPivotSlicerSelection(
    objectId: string,
    selectedMemberKeys: readonly string[],
  ): SheetObject | null;
  setPivotSlicerConnections(
    objectId: string,
    pivotTableIds: readonly string[],
  ): SheetObject | null;
  setPivotTimelineLevel(objectId: string, level: PivotTimelineLevel): SheetObject | null;
  setPivotTimelineRange(
    objectId: string,
    startBucketKey: string,
    endBucketKey: string,
  ): SheetObject | null;
  updateChartSource(objectId: string, source: ChartDataSource | undefined): SheetObject | null;
  updateChartSpec(objectId: string, spec: ChartSheetObjectSpec): SheetObject | null;
  updateObjectAnchor(
    objectId: string,
    anchor: SheetObjectAnchor | SheetObjectAnchorInput,
  ): SheetObject | null;
}

export class SheetObjectSessionFacet implements SpreadsheetSheetObjectSessionApi {
  private readonly chartCommands: ChartEditorCommandSession;
  private readonly slicerMutationStateByObjectId = new Map<
    string,
    PivotSlicerMutationState
  >();

  constructor(private readonly context: SheetObjectSessionContext) {
    this.chartCommands = new ChartEditorCommandSession(context);
  }

  getReadModel(): SpreadsheetSheetObjectReadModel {
    const state = this.context.getState();
    const objects = this.context.engine.getSheetObjects(state.activeSheetId);
    const chartDataByObjectId: Record<string, ChartPointRenderData | null> = {};
    for (const object of objects) {
      if (object.kind !== "chart") {
        chartDataByObjectId[object.id] = null;
        continue;
      }

      chartDataByObjectId[object.id] = legacyChartPointData(this.context.engine.getResolvedChartData(object.id), object.chart?.type);
    }

    return {
      activeSheetId: state.activeSheetId,
      chartDataByObjectId,
      objects,
      selectedObjectId: state.selectedSheetObjectId,
    };
  }

  getPivotChartInsertReadModel(): SpreadsheetPivotChartInsertReadModel | null {
    const state = this.context.getState();
    const generatedCell = this.context.engine.getPivotGeneratedCell(
      state.activeSheetId,
      state.selection.activeCell.row,
      state.selection.activeCell.col,
    );
    if (!generatedCell) return null;
    const pivotTable = this.context.engine.getPivotTable(
      generatedCell.pivotTableId,
    );
    const resultState = this.context.engine.getPivotTableResultState(
      generatedCell.pivotTableId,
    );
    if (
      !pivotTable
      || !resultState?.region
      || !resultState?.layout?.cells.some((cell) => Boolean(cell.coordinates))
    ) {
      return null;
    }
    return {
      command: {
        kind: "createPivotChart",
        pivotTableId: pivotTable.id,
        preferredCell: {
          row: resultState.region.anchor.row,
          col: resultState.region.range.end.col + 1,
        },
      },
      pivotTableId: pivotTable.id,
      pivotTableName: pivotTable.name,
    };
  }

  getPivotSlicerInsertReadModel(): SpreadsheetPivotSlicerInsertReadModel | null {
    const state = this.context.getState();
    const generatedCell = this.context.engine.getPivotGeneratedCell(
      state.activeSheetId,
      state.selection.activeCell.row,
      state.selection.activeCell.col,
    );
    if (!generatedCell) return null;
    const pivotTable = this.context.engine.getPivotTable(
      generatedCell.pivotTableId,
    );
    const resultState = this.context.engine.getPivotTableResultState(
      generatedCell.pivotTableId,
    );
    if (!pivotTable || !resultState?.sourceFields) return null;

    return {
      fields: resultState.sourceFields
        .filter((field) => (
          !field.dateGrouping
          && !field.numericGrouping
          && !field.manualGrouping
        ))
        .map((field) => ({
          command: {
            kind: "createPivotSlicer" as const,
            pivotTableId: pivotTable.id,
            fieldId: field.id,
            preferredCell: {
              row: resultState.region!.anchor.row,
              col: resultState.region!.range.end.col + 1,
            },
          },
          id: field.id,
          kind: field.kind,
          name: field.name,
        })),
      pivotTableId: pivotTable.id,
      pivotTableName: pivotTable.name,
    };
  }

  getPivotTimelineInsertReadModel(): SpreadsheetPivotTimelineInsertReadModel | null {
    const state = this.context.getState();
    const generatedCell = this.context.engine.getPivotGeneratedCell(
      state.activeSheetId,
      state.selection.activeCell.row,
      state.selection.activeCell.col,
    );
    if (!generatedCell) return null;
    const pivotTable = this.context.engine.getPivotTable(
      generatedCell.pivotTableId,
    );
    const resultState = this.context.engine.getPivotTableResultState(
      generatedCell.pivotTableId,
    );
    if (!pivotTable || !resultState?.sourceFields) return null;

    return {
      fields: resultState.sourceFields.flatMap(
        (field): SpreadsheetPivotTimelineInsertFieldReadModel[] => (
          (field.kind === "date" || field.kind === "date-time")
          && !field.dateGrouping
          && !field.numericGrouping
          && !field.manualGrouping
            ? [{
                command: {
                  kind: "createPivotTimeline" as const,
                  pivotTableId: pivotTable.id,
                  fieldId: field.id,
                  preferredCell: {
                    row: resultState.region!.anchor.row,
                    col: resultState.region!.range.end.col + 1,
                  },
                },
                id: field.id,
                kind: field.kind,
                name: field.name,
              }]
            : []
        ),
      ),
      pivotTableId: pivotTable.id,
      pivotTableName: pivotTable.name,
    };
  }

  getPivotChartReadModel(objectId?: string): SpreadsheetPivotChartReadModel | null {
    const state = this.context.getState();
    const targetObjectId = objectId ?? state.selectedSheetObjectId;
    if (!targetObjectId) return null;
    const object = this.context.engine.getSheetObject(targetObjectId);
    if (
      !object
      || object.kind !== "chart"
      || object.sheetId !== state.activeSheetId
      || !object.chart?.pivotChart
      || object.chart.source?.kind !== "pivotTableResult"
    ) {
      return null;
    }
    const pivotTable = this.context.engine.getPivotTable(
      object.chart.source.pivotTableId,
    );
    const resultState = this.context.engine.getPivotTableResultState(
      object.chart.source.pivotTableId,
    );
    if (!pivotTable || !resultState?.sourceFields) return null;
    const fieldById = new Map(
      resultState.sourceFields.map((field) => [field.id, field] as const),
    );
    const filteredFieldIds = new Set(
      pivotTable.definition.filters.map((filter) => filter.fieldId),
    );
    const command = {
      kind: "activatePivotTable" as const,
      pivotTableId: pivotTable.id,
    };
    const fieldButton = (
      area: SpreadsheetPivotChartFieldArea,
      fieldId: string,
      id: string,
    ): SpreadsheetPivotChartFieldButtonReadModel => ({
      area,
      command,
      id,
      isFiltered: filteredFieldIds.has(fieldId),
      label: fieldById.get(fieldId)?.name ?? fieldId,
    });
    const reportFilterFieldIds = pivotTable.definition.filters.flatMap(
      (filter) => filter.kind === "items" ? [filter.fieldId] : [],
    );
    return {
      fields: [
        ...reportFilterFieldIds.map((fieldId, index) => fieldButton(
          "filters",
          fieldId,
          `filter:${index}:${fieldId}`,
        )),
        ...pivotTable.definition.rowFieldIds.map((fieldId, index) => fieldButton(
          "axis",
          fieldId,
          `axis:${index}:${fieldId}`,
        )),
        ...pivotTable.definition.columnFieldIds.map((fieldId, index) => fieldButton(
          "legend",
          fieldId,
          `legend:${index}:${fieldId}`,
        )),
        ...pivotTable.definition.measures.map((measure, index) => ({
          area: "values" as const,
          command,
          id: `values:${index}:${measure.id}`,
          isFiltered: false,
          label: measure.caption,
        })),
      ],
      objectId: object.id,
      pivotTableId: pivotTable.id,
      pivotTableName: pivotTable.name,
      sourceId: pivotTable.sourceId,
    };
  }

  getPivotSlicerReadModel(objectId?: string): SpreadsheetPivotSlicerReadModel | null {
    const state = this.context.getState();
    const targetObjectId = objectId ?? state.selectedSheetObjectId;
    if (!targetObjectId) return null;
    const object = this.context.engine.getSheetObject(
      targetObjectId,
    );
    if (
      !object
      || object.kind !== "slicer"
      || object.sheetId !== state.activeSheetId
    ) {
      return null;
    }
    const primaryPivotTableId = object.slicer.pivotTableIds[0];
    if (!primaryPivotTableId) return null;
    const resultState = this.context.engine.getPivotTableResultState(
      primaryPivotTableId,
    );
    if (!resultState?.sourceFields || !resultState.sourceMembers) return null;
    const field = resultState.sourceFields.find(
      (candidate) => candidate.id === object.slicer.fieldId,
    );
    if (!field) return null;
    const settings = this.context.engine.getSettings();
    const members = createPivotFilterMembersFromMembers(
      object.slicer.fieldId,
      resultState.sourceFields,
      resultState.sourceMembers,
      this.context.engine.getNumericBackend(),
      {
        dateOrderPreference: settings.dateOrderPreference,
        decimalSeparator: settings.decimalSeparator,
        locale: this.context.engine.getLocale(),
        thousandsSeparator: settings.thousandsSeparator,
      },
    );
    const selectedMemberKeys = object.slicer.selectedMemberKeys
      ? [...object.slicer.selectedMemberKeys]
      : members.map((member) => member.key);
    const selectedKeySet = new Set(selectedMemberKeys);
    const presentation = object.slicer.presentation === "timeline"
      ? "timeline" as const
      : "list" as const;
    const timeline = presentation === "timeline"
      ? createPivotTimelineReadModel({
          level: object.slicer.timelineLevel ?? "month",
          locale: this.context.engine.getLocale(),
          numericBackend: this.context.engine.getNumericBackend(),
          objectId: object.id,
          selectedMemberKeys,
          sourceMembers: resultState.sourceMembers,
          fieldId: object.slicer.fieldId,
        })
      : null;
    if (presentation === "timeline" && !timeline) return null;
    const connections = object.slicer.pivotTableIds.flatMap(
      (pivotTableId): SpreadsheetPivotSlicerConnectionReadModel[] => {
        const pivotTable = this.context.engine.getPivotTable(pivotTableId);
        return pivotTable
          ? [{
              pivotTableId: pivotTable.id,
              pivotTableName: pivotTable.name,
            }]
          : [];
      },
    );
    const mutationState = this.slicerMutationStateByObjectId.get(object.id);
    const isBusy = Boolean(mutationState?.request)
      || object.slicer.pivotTableIds.some((pivotTableId) => (
        this.context.pivotCommandQueue.isPending(pivotTableId)
      ));
    const lastError = mutationState?.lastError;
    const connectedIds = new Set(object.slicer.pivotTableIds);
    const connectionOptions = Object.values(
      this.context.engine.getPivotTables(),
    )
      .map((pivotTable): SpreadsheetPivotSlicerConnectionOptionReadModel => {
        const candidateState = this.context.engine.getPivotTableResultState(
          pivotTable.id,
        );
        const isCompatible = pivotTable.sourceId === object.slicer.sourceId
          && Boolean(candidateState?.sourceFields?.some((candidate) => (
            candidate.id === object.slicer.fieldId
            && !candidate.dateGrouping
            && !candidate.numericGrouping
            && !candidate.manualGrouping
            && (
              presentation !== "timeline"
              || candidate.kind === "date"
              || candidate.kind === "date-time"
            )
          )));
        const isConnected = connectedIds.has(pivotTable.id);
        const canToggle = isCompatible
          && (!isConnected || object.slicer.pivotTableIds.length > 1);
        const pivotTableIds = isConnected
          ? object.slicer.pivotTableIds.filter((id) => id !== pivotTable.id)
          : [...object.slicer.pivotTableIds, pivotTable.id];
        return {
          isCompatible,
          isConnected,
          pivotTableId: pivotTable.id,
          pivotTableName: pivotTable.name,
          ...(canToggle
            ? {
                toggleCommand: {
                  kind: "setPivotSlicerConnections" as const,
                  objectId: object.id,
                  pivotTableIds: [...pivotTableIds].sort((left, right) => (
                    left.localeCompare(right)
                  )),
                },
              }
            : {}),
        };
      })
      .sort((left, right) => (
        left.pivotTableName.localeCompare(right.pivotTableName)
        || left.pivotTableId.localeCompare(right.pivotTableId)
      ));

    return {
      applyCommand: {
        kind: "setPivotSlicerSelection",
        objectId: object.id,
        selectedMemberKeys,
      },
      clearCommand: {
        kind: "clearPivotSlicerSelection",
        objectId: object.id,
      },
      connectionOptions,
      connections,
      fieldId: object.slicer.fieldId,
      fieldName: field.name,
      isActive: Boolean(object.slicer.selectedMemberKeys),
      isBusy,
      ...(lastError ? { lastError } : {}),
      members: members.map((member) => {
        const isSelected = selectedKeySet.has(member.key);
        const nextSelectedMemberKeys = members
          .filter((candidate) => (
            candidate.key === member.key ? !isSelected : selectedKeySet.has(candidate.key)
          ))
          .map((candidate) => candidate.key);
        return {
          count: member.count,
          isBlank: member.isBlank,
          isSelected,
          key: member.key,
          label: member.label,
          ...(nextSelectedMemberKeys.length > 0
            ? {
                toggleCommand: {
                  kind: "setPivotSlicerSelection" as const,
                  objectId: object.id,
                  selectedMemberKeys: nextSelectedMemberKeys,
                },
              }
            : {}),
        };
      }),
      name: object.name,
      objectId: object.id,
      presentation,
      selectedMemberKeys,
      sourceId: object.slicer.sourceId,
      ...(timeline ? { timeline } : {}),
    };
  }

  getChartEditorReadModel(): SpreadsheetChartEditorReadModel | null {
    const state = this.context.getState();
    if (!state.selectedSheetObjectId) return null;

    const object = this.context.engine.getSheetObject(state.selectedSheetObjectId);
    if (!object || object.kind !== "chart" || object.sheetId !== state.activeSheetId) return null;

    const chartSpec = normalizeChartSpec(object.chart);
    const chartData = this.context.engine.getResolvedChartData(object.id);
    const source = chartSpec.source?.kind === "range"
      ? chartSpec.source
      : null;
    const sourceRange = source
      ? normalizeSelectionRange(source.range)
      : null;
    const sourceSheetId = this.getChartSourceSheetId(chartSpec.source, object.sheetId);
    const categoryRange = chartSpec.categorySource
      ? normalizeSelectionRange(chartSpec.categorySource.range)
      : null;
    const chartType = chartSpec.type ?? "column";
    const bubbleDefinition = chartType === "bubble"
      ? this.context.engine.getResolvedBubbleChartDefinition(object.id)
      : null;
    const editorSeries = bubbleDefinition
      ? bubbleDefinition.series.map((definition) => ({
          definition,
          resolved: createResolvedBubbleEditorSeries(definition),
        }))
      : (chartData?.series ?? []).map((resolved) => ({
          definition: undefined,
          resolved,
        }));
    const tableSourceOptions = Object.values(this.context.engine.getTables())
      .flatMap((table): SpreadsheetChartEditorTableSourceOption[] => {
        const sheet = this.context.engine.getSheet(table.sheetId);
        if (!sheet) return [];
        return [{
          columns: [...table.columns]
            .sort((left, right) => left.index - right.index)
            .map((column) => ({ id: column.id, name: column.name })),
          id: table.id,
          name: table.name,
          sheetId: table.sheetId,
          sheetName: sheet.name,
          showTotals: table.showTotals ?? false,
        }];
      })
      .sort((left, right) => left.name.localeCompare(right.name));
    const namedRangeSourceOptions = getVisibleNamedRanges(
      this.context.engine.getNamedRanges(),
      object.sheetId,
    )
      .flatMap((namedRange): SpreadsheetChartEditorNamedRangeSourceOption[] => {
        if (namedRange.referenceError || namedRange.refersTo) return [];
        const sheet = this.context.engine.getSheet(namedRange.sheetId);
        if (!sheet) return [];
        return [{
          name: namedRange.name,
          sheetId: namedRange.sheetId,
          sheetName: sheet.name,
        }];
      })
      .sort((left, right) => left.name.localeCompare(right.name));
    const pivotTableSourceOptions = Object.values(
      this.context.engine.getPivotTables(),
    )
      .flatMap((pivotTable): SpreadsheetChartEditorPivotTableSourceOption[] => {
        const sheet = this.context.engine.getSheet(pivotTable.sheetId);
        const region = this.context.engine
          .getPivotTableResultState(pivotTable.id)?.region;
        if (!sheet || !region) return [];
        return [{
          id: pivotTable.id,
          name: pivotTable.name,
          sheetId: sheet.id,
          sheetName: sheet.name,
        }];
      })
      .sort((left, right) => left.name.localeCompare(right.name));
    const tableSource = chartSpec.source?.kind === "table" ? chartSpec.source : null;
    const tableSourceOption = tableSource
      ? tableSourceOptions.find((option) => option.id === tableSource.tableId)
      : undefined;
    return {
      activeSheetId: state.activeSheetId,
      axes: chartSpec.axes ?? {},
      categoryCount: bubbleDefinition?.categories.labels.length
        ?? chartData?.categories.length
        ?? 0,
      categoryItems: chartType === "pie" || chartType === "doughnut"
          ? (chartData?.categories ?? []).map((name, visibleIndex) => {
            const index = chartData?.categoryIndexes?.[visibleIndex] ?? visibleIndex;
            return {
              color: getChartCategoryColor(
                chartSpec.categoryStyles,
                index,
                chartSpec.style?.palette,
              ),
              index,
              name,
            };
          })
        : [],
      categoryRange,
      categoryRangeText: categoryRange ? this.formatChartSourceRange(categoryRange) : "",
      chartType,
      chartTypes: SUPPORTED_CHART_RENDER_TYPES,
      customColors: this.context.engine.getCustomColors(),
      dataLabels: chartSpec.dataLabels ?? false,
      dataLabelOptions: chartSpec.dataLabelOptions ?? {},
      dataMapping: chartData?.mapping ?? null,
      dataOptions: chartSpec.dataOptions ?? {},
      isPivotChart: chartSpec.pivotChart ?? false,
      legend: chartSpec.legend ?? {},
      namedRangeSourceOptions,
      objectId: object.id,
      series: editorSeries.map(({ definition, resolved: resolvedSeries }, index) => {
        const semanticPresentationIndex = resolvedSeries.semanticKey
          ? chartSpec.series?.findIndex((candidate) => (
              candidate.semanticKey === resolvedSeries.semanticKey
            )) ?? -1
          : -1;
        const presentationIndex = definition?.specIndex
          ?? (semanticPresentationIndex >= 0 ? semanticPresentationIndex : undefined)
          ?? resolvedSeries.presentationIndex
          ?? resolvedSeries.sourceIndex
          ?? index;
        const spec = chartSpec.series?.[presentationIndex];
        const sourceIndex = definition?.sourceIndex
          ?? resolvedSeries.sourceIndex
          ?? null;
        const nameOverride = spec?.name;
        const durableNameSource = definition
          ? getBubbleDefinitionNameSource(definition)
          : undefined;
        const inferredNameCell = !definition && !nameOverride
          ? resolvedSeries.label?.cell
          : undefined;
        const nameSource = spec?.nameSource
          ?? durableNameSource
          ?? (inferredNameCell
            ? {
                cell: inferredNameCell,
                sheetId: sourceSheetId,
              }
            : undefined);
        const valueCells = resolvedSeries.valueCells ?? [];
        const valuesReference = getBubbleRoleReference(definition?.roles.y);
        const valuesRange = valuesReference?.range
          ?? spec?.valuesSource?.range
          ?? (valueCells.length > 0
            ? normalizeSelectionRange({
                start: valueCells[0]!,
                end: valueCells[valueCells.length - 1]!,
              })
            : null);
        const bubbleSizeReference = getBubbleRoleReference(definition?.roles.size);
        const xValuesReference = getBubbleRoleReference(definition?.roles.x);
        const bubbleSizeRange = bubbleSizeReference?.range
          ?? spec?.bubbleSizeSource?.range;
        const xValuesRange = xValuesReference?.range
          ?? spec?.xValuesSource?.range;
        const combination = normalizeChartSeriesCombination(chartType, {
          ...definition?.presentation,
          ...spec,
          ...(resolvedSeries.chartType
            ? { chartType: resolvedSeries.chartType }
            : {}),
          sourceIndex: spec?.sourceIndex ?? sourceIndex ?? index,
        });
        const capabilities = getChartSeriesCapabilities(
          chartType,
          combination.chartType,
        );
        return {
          allowedAxisGroups: capabilities.allowedAxisGroups,
          axisGroup: combination.axisGroup ?? "primary",
          bubbleSizeRangeText: bubbleSizeRange
            ? this.formatChartSourceRange(bubbleSizeRange)
            : "",
          bubbleSizeSheetId: bubbleSizeReference?.sheetId
            ?? spec?.bubbleSizeSource?.sheetId
            ?? sourceSheetId,
          chartTypeOverride: combination.chartType ?? null,
          compatibleChartTypes: capabilities.compatibleChartTypes,
          color: getChartSeriesColor(chartSpec, resolvedSeries, index),
          index,
          name: definition?.name ?? resolvedSeries.name,
          nameMode: nameSource ? "cell" : "text",
          ...(nameOverride ? { nameOverride } : {}),
          nameRangeText: nameSource
            ? this.formatChartSourceRange({ start: nameSource.cell, end: nameSource.cell })
            : "",
          nameSheetId: nameSource?.sheetId ?? sourceSheetId,
          nameSourceOverridden: Boolean(spec?.nameSource),
          ...(resolvedSeries.semanticKey
            ? { semanticKey: resolvedSeries.semanticKey }
            : {}),
          sourceIndex,
          ...(definition?.presentation.style
            ? { style: definition.presentation.style }
            : spec?.style
              ? { style: spec.style }
              : chartSpec.seriesStyles?.[presentationIndex]
                ? { style: chartSpec.seriesStyles[presentationIndex] }
                : {}),
          valuesRangeText: valuesRange ? this.formatChartSourceRange(valuesRange) : "",
          valuesSheetId: valuesReference?.sheetId
            ?? spec?.valuesSource?.sheetId
            ?? sourceSheetId,
          valuesSourceOverridden: Boolean(spec?.valuesSource),
          xValuesRangeText: xValuesRange
            ? this.formatChartSourceRange(xValuesRange)
            : "",
          xValuesSheetId: xValuesReference?.sheetId
            ?? spec?.xValuesSource?.sheetId
            ?? sourceSheetId,
        };
      }),
      seriesColorPalette: DEFAULT_CHART_SERIES_COLORS,
      seriesCount: editorSeries.length,
      showCategoryAxis: chartSpec.showCategoryAxis ?? true,
      showGridlines: chartSpec.showGridlines ?? true,
      showLegend: chartSpec.showLegend ?? true,
      showTitle: chartSpec.showTitle ?? true,
      showValueAxis: chartSpec.showValueAxis ?? true,
      sourceIncludeTotals: tableSource?.includeTotals ?? false,
      sourceKind: chartSpec.source?.kind ?? null,
      sourceNamedRangeName: chartSpec.source?.kind === "namedRange"
        ? chartSpec.source.name
        : null,
      sourceRange,
      sourceRangeText: sourceRange ? this.formatChartSourceRange(sourceRange) : "",
      sourceOrientation: chartSpec.source?.orientation ?? null,
      sourcePivotTableId: chartSpec.source?.kind === "pivotTableResult"
        ? chartSpec.source.pivotTableId
        : null,
      sourceSheetId: chartSpec.source ? sourceSheetId : null,
      sourceTableColumnIds: tableSource
        ? tableSource.columnIds ?? tableSourceOption?.columns.map((column) => column.id) ?? []
        : [],
      sourceTableId: tableSource?.tableId ?? null,
      style: chartSpec.style ?? {},
      tableSourceOptions,
      pivotTableSourceOptions,
      title: chartSpec.title ?? object.name,
    };
  }

  formatChartSourceRange(range: Pick<SelectionRange, "start" | "end">): string {
    return formatCellRange(range);
  }

  getChartValueDisplayFormat(objectId: string): string | null {
    const object = this.context.engine.getSheetObject(objectId);
    if (!object || object.kind !== "chart") return null;
    return this.getChartValueDisplayFormatForData(
      object,
      this.context.engine.getResolvedChartData(objectId),
    );
  }

  /**
   * Charts inherit their number formatting from the first value cell that
   * carries a display format, mirroring how spreadsheet apps format axes.
   */
  private getChartValueDisplayFormatForData(
    object: { chart?: ChartSheetObjectSpec; sheetId: string },
    data: ResolvedChartData | null,
  ): string | null {
    if (!data) return null;
    const sourceSheetId = this.getChartSourceSheetId(object.chart?.source, object.sheetId);
    for (const [index, series] of data.series.entries()) {
      const sheetId = object.chart?.series?.[index]?.valuesSource?.sheetId ?? sourceSheetId;
      for (const cell of series.valueCells ?? []) {
        const displayFormat = this.context.engine
          .getCellData(sheetId, cell.row, cell.col)?.format?.displayFormat;
        if (displayFormat && displayFormat !== DISPLAY_FORMAT_PLAIN_TEXT) {
          return displayFormat;
        }
      }
    }
    return null;
  }

  private getChartSourceSheetId(
    source: ChartDataSource | undefined,
    fallbackSheetId: string,
  ): string {
    switch (source?.kind) {
      case "range":
        return source.sheetId;
      case "table":
        return this.context.engine.getTable(source.tableId)?.sheetId ?? fallbackSheetId;
      case "namedRange":
        return this.context.engine.getNamedRange(source.name, fallbackSheetId)?.sheetId
          ?? fallbackSheetId;
      case "pivotTableResult":
        return this.context.engine.getPivotTable(source.pivotTableId)?.sheetId
          ?? fallbackSheetId;
      default:
        return fallbackSheetId;
    }
  }

  formatChartValue(value: number, displayFormat: string): string {
    const settings = this.context.engine.getSettings();
    return formatCellValue(
      {
        format: { displayFormat },
        input: "",
        value: { kind: "number", value },
      },
      settings.locale,
      settings.dateOrderPreference,
      settings.decimalSeparator,
      settings.thousandsSeparator,
      settings.functionLanguage,
    );
  }

  parseChartSourceRangeText(text: string): SelectionRange | null {
    const range = parseCellRangeText(text, this.context.engine.getState().config);
    return range ? normalizeSelectionRange(range) : null;
  }

  getChartSourceHighlightRefs(
    ranges: readonly SpreadsheetChartSourceHighlightRange[],
  ): FormulaRef[] {
    return ranges.flatMap((entry) => {
      const sheet = this.context.engine.getSheet(entry.sheetId);
      if (!sheet) return [];

      const normalizedRange = normalizeSelectionRange(entry.range);
      return [{
        cells: cellsForCellRange(normalizedRange),
        color: entry.color ?? "#1a73e8",
        end: 0,
        label: this.formatChartSourceRange(normalizedRange),
        sheet: sheet.name,
        start: 0,
      }];
    });
  }

  createChartObject(anchor?: SheetObjectAnchorInput): SheetObject | null {
    const state = this.context.getState();
    const safeAnchor = anchor ?? {
      cell: { ...state.selection.activeCell },
      offsetX: 12,
      offsetY: 12,
    };
    const object = this.context.withDocumentHistoryResult(
      () => this.context.engine.createChartSheetObject(state.activeSheetId, {
        anchor: safeAnchor,
      }),
      (result) => result !== null,
    );
    if (!object) return null;

    this.context.setState({
      ...this.context.resetEditingState(object.sheetId),
      selectedSheetObjectId: object.id,
    });
    return object;
  }

  createPivotChart(
    pivotTableId: string,
    anchor?: SheetObjectAnchorInput,
  ): SheetObject | null {
    const state = this.context.getState();
    const resultState = this.context.engine.getPivotTableResultState(
      pivotTableId,
    );
    if (!resultState?.region) return null;
    const gridCols = this.context.engine.getState().config.cols;
    const safeAnchor = anchor ?? {
      cell: {
        row: resultState.region.anchor.row,
        col: Math.min(
          Math.max(0, gridCols - 1),
          resultState.region.range.end.col + 1,
        ),
      },
    };
    const object = this.context.withDocumentHistoryResult(
      () => this.context.engine.createPivotChartSheetObject(
        state.activeSheetId,
        {
          anchor: safeAnchor,
          pivotTableId,
        },
      ),
      (result) => result !== null,
    );
    if (!object) return null;
    this.context.setState({
      ...this.context.resetEditingState(object.sheetId),
      selectedSheetObjectId: object.id,
    });
    return object;
  }

  createPivotTimeline(
    pivotTableId: string,
    fieldId: string,
    anchor?: SheetObjectAnchorInput,
  ): SheetObject | null {
    const state = this.context.getState();
    const pivotTable = this.context.engine.getPivotTable(pivotTableId);
    const resultState = this.context.engine.getPivotTableResultState(
      pivotTableId,
    );
    if (!pivotTable || !resultState?.region) return null;
    const gridCols = this.context.engine.getState().config.cols;
    const safeAnchor = anchor ?? {
      cell: {
        row: resultState.region.anchor.row,
        col: Math.min(
          Math.max(0, gridCols - 1),
          resultState.region.range.end.col + 1,
        ),
      },
    };
    const object = this.context.withDocumentHistoryResult(
      () => this.context.engine.createPivotTimelineSheetObject(
        state.activeSheetId,
        {
          anchor: safeAnchor,
          fieldId,
          pivotTableId,
        },
      ),
      (result) => result !== null,
    );
    if (!object) return null;
    this.context.setState({
      ...this.context.resetEditingState(object.sheetId),
      selectedSheetObjectId: object.id,
    });
    return object;
  }

  createPivotSlicer(
    pivotTableId: string,
    fieldId: string,
    anchor?: SheetObjectAnchorInput,
  ): SheetObject | null {
    const state = this.context.getState();
    const pivotTable = this.context.engine.getPivotTable(pivotTableId);
    const resultState = this.context.engine.getPivotTableResultState(
      pivotTableId,
    );
    if (!pivotTable || !resultState?.region) return null;
    const gridCols = this.context.engine.getState().config.cols;
    const safeAnchor = anchor ?? {
      cell: {
        row: resultState.region.anchor.row,
        col: Math.min(
          Math.max(0, gridCols - 1),
          resultState.region.range.end.col + 1,
        ),
      },
    };
    const object = this.context.withDocumentHistoryResult(
      () => this.context.engine.createPivotSlicerSheetObject(
        state.activeSheetId,
        {
          anchor: safeAnchor,
          fieldId,
          pivotTableId,
        },
      ),
      (result) => result !== null,
    );
    if (!object) return null;
    this.context.setState({
      ...this.context.resetEditingState(object.sheetId),
      selectedSheetObjectId: object.id,
    });
    return object;
  }

  setPivotSlicerSelection(
    objectId: string,
    selectedMemberKeys: readonly string[],
  ): SheetObject | null {
    const before = this.context.engine.getSheetObject(objectId);
    if (!before || before.kind !== "slicer") return null;
    let changed = false;
    const object = this.context.withDocumentHistoryResult(
      () => {
        const result = this.context.engine.setPivotSlicerSelection(
          objectId,
          selectedMemberKeys,
        );
        changed = Boolean(
          result
          && result.kind === "slicer"
          && !stringArraysEqual(
            before.slicer.selectedMemberKeys,
            result.slicer.selectedMemberKeys,
          ),
        );
        return result;
      },
      () => changed,
    );
    if (object) {
      this.context.setState({
        activeSheetId: object.sheetId,
        selectedSheetObjectId: object.id,
      });
    }
    return object;
  }

  clearPivotSlicerSelection(objectId: string): SheetObject | null {
    const before = this.context.engine.getSheetObject(objectId);
    if (!before || before.kind !== "slicer") return null;
    let changed = false;
    const object = this.context.withDocumentHistoryResult(
      () => {
        const result = this.context.engine.setPivotSlicerSelection(
          objectId,
          null,
        );
        changed = Boolean(before.slicer.selectedMemberKeys && result);
        return result;
      },
      () => changed,
    );
    if (object) {
      this.context.setState({
        activeSheetId: object.sheetId,
        selectedSheetObjectId: object.id,
      });
    }
    return object;
  }

  setPivotTimelineLevel(
    objectId: string,
    level: PivotTimelineLevel,
  ): SheetObject | null {
    const before = this.context.engine.getSheetObject(objectId);
    if (
      !before
      || before.kind !== "slicer"
      || before.slicer.presentation !== "timeline"
    ) {
      return null;
    }
    const object = this.context.withDocumentHistoryResult(
      () => this.context.engine.setPivotTimelineLevel(objectId, level),
      (result) => Boolean(
        result
        && result.kind === "slicer"
        && before.slicer.timelineLevel !== result.slicer.timelineLevel
      ),
    );
    if (object) {
      this.context.setState({
        activeSheetId: object.sheetId,
        selectedSheetObjectId: object.id,
      });
    }
    return object;
  }

  setPivotTimelineRange(
    objectId: string,
    startBucketKey: string,
    endBucketKey: string,
  ): SheetObject | null {
    const memberKeys = this.getPivotTimelineRangeMemberKeys(
      objectId,
      startBucketKey,
      endBucketKey,
    );
    return memberKeys
      ? this.setPivotSlicerSelection(objectId, memberKeys)
      : null;
  }

  private getPivotTimelineRangeMemberKeys(
    objectId: string,
    startBucketKey: string,
    endBucketKey: string,
  ): string[] | null {
    const readModel = this.getPivotSlicerReadModel(objectId);
    const timeline = readModel?.timeline;
    if (!readModel || readModel.presentation !== "timeline" || !timeline) {
      return null;
    }
    const startIndex = timeline.buckets.findIndex(
      (bucket) => bucket.key === startBucketKey,
    );
    const endIndex = timeline.buckets.findIndex(
      (bucket) => bucket.key === endBucketKey,
    );
    if (startIndex < 0 || endIndex < 0) return null;
    const first = Math.min(startIndex, endIndex);
    const last = Math.max(startIndex, endIndex);
    const selectedBucketKeys = new Set(
      timeline.buckets.slice(first, last + 1).map((bucket) => bucket.key),
    );
    const numericBackend = this.context.engine.getNumericBackend();
    const locale = this.context.engine.getLocale();
    const memberKeys = new Set(
      this.context.engine.getPivotTableResultState(
        readModel.connections[0]?.pivotTableId ?? "",
      )?.sourceMembers
        ?.flatMap((member): string[] => {
          if (
            member.fieldId !== readModel.fieldId
            || !isNumericValue(member.value)
          ) {
            return [];
          }
          const bucket = getPivotTimelineBucket(
            timeline.level,
            getSerialDateParts(numericBackend.toApproxNumber(member.value)),
            locale,
          );
          return selectedBucketKeys.has(bucket.key)
            ? [createPivotCellValueKey(member.value, numericBackend)]
            : [];
        }) ?? [],
    );
    return memberKeys.size > 0 ? [...memberKeys] : null;
  }

  setPivotSlicerConnections(
    objectId: string,
    pivotTableIds: readonly string[],
  ): SheetObject | null {
    const before = this.context.engine.getSheetObject(objectId);
    if (!before || before.kind !== "slicer") return null;
    let changed = false;
    const object = this.context.withDocumentHistoryResult(
      () => {
        const result = this.context.engine.setPivotSlicerConnections(
          objectId,
          pivotTableIds,
        );
        changed = Boolean(
          result
          && result.kind === "slicer"
          && !setsHaveSameStrings(
            before.slicer.pivotTableIds,
            result.slicer.pivotTableIds,
          ),
        );
        return result;
      },
      () => changed,
    );
    if (object) {
      this.context.setState({
        activeSheetId: object.sheetId,
        selectedSheetObjectId: object.id,
      });
    }
    return object;
  }

  createChartFromSelection(anchor?: SheetObjectAnchorInput): SheetObject | null {
    const state = this.context.getState();
    if (state.selection.ranges.length !== 1) return null;

    let bounds = getSelectionBounds(state.selection);
    if (boundsAreSingleCell(bounds)) {
      // A single-cell selection charts the contiguous data region around it.
      bounds = this.context.engine.getCurrentRegion(state.activeSheetId, bounds.topLeft)
        ?? bounds;
    }
    const gridCols = this.context.engine.getState().config.cols;
    const safeAnchor = anchor ?? {
      cell: {
        row: bounds.topLeft.row,
        col: Math.min(Math.max(0, gridCols - 1), bounds.bottomRight.col + 1),
      },
      offsetX: 16,
      offsetY: 12,
    };
    const pivotTableResult = boundsAreSingleCell(bounds)
      ? null
      : getPivotTableResultReferenceForBounds(
          this.context.engine,
          state.activeSheetId,
          bounds,
        );
    const object = this.context.withDocumentHistoryResult(
      () => this.context.engine.createChartSheetObject(state.activeSheetId, {
        anchor: safeAnchor,
        // Without a usable region the chart starts sourceless; the editor
        // panel prompts for the data range.
        chart: boundsAreSingleCell(bounds)
          ? { type: "column" }
          : {
              source: pivotTableResult
                ? {
                    ...pivotTableResult,
                    orientation: getDefaultChartOrientation(bounds),
                  }
                : {
                    kind: "range",
                    sheetId: state.activeSheetId,
                    range: {
                      start: { ...bounds.topLeft },
                      end: { ...bounds.bottomRight },
                    },
                    orientation: getDefaultChartOrientation(bounds),
                  },
              type: "column",
            },
      }),
      (result) => result !== null,
    );
    if (!object) return null;

    this.context.setState({
      ...this.context.resetEditingState(object.sheetId),
      selectedSheetObjectId: object.id,
    });
    return object;
  }

  activatePivotTable(pivotTableId: string): boolean {
    const pivotTable = this.context.engine.getPivotTable(pivotTableId);
    const region = this.context.engine.getPivotTableResultState(
      pivotTableId,
    )?.region;
    if (!pivotTable || !region) return false;
    this.context.setState({
      ...this.context.resetEditingState(pivotTable.sheetId),
      selectedSheetObjectId: null,
      selection: this.context.buildSelectionState(
        region.anchor,
        region.anchor,
        pivotTable.sheetId,
      ),
    });
    return true;
  }

  selectObject(objectId: string | null): boolean {
    if (objectId === null) {
      if (this.context.getState().selectedSheetObjectId === null) return false;
      this.context.setState({ selectedSheetObjectId: null });
      return true;
    }

    const object = this.context.engine.getSheetObject(objectId);
    if (!object) return false;

    this.context.setState({
      ...this.context.resetEditingState(object.sheetId),
      selectedSheetObjectId: object.id,
    });
    return true;
  }

  updateObjectAnchor(
    objectId: string,
    anchor: SheetObjectAnchor | SheetObjectAnchorInput,
  ): SheetObject | null {
    const object = this.context.withDocumentHistoryResult(
      () => this.context.engine.updateSheetObjectAnchor(objectId, anchor),
      (result) => result !== null,
    );
    if (!object) return null;
    this.context.setState({
      activeSheetId: object.sheetId,
      selectedSheetObjectId: object.id,
    });
    return object;
  }

  moveObject(objectId: string, deltaX: number, deltaY: number): SheetObject | null {
    const object = this.context.engine.getSheetObject(objectId);
    if (!object) return null;
    return this.updateObjectAnchor(objectId, {
      ...object.anchor,
      offsetX: object.anchor.offsetX + deltaX,
      offsetY: object.anchor.offsetY + deltaY,
    });
  }

  resizeObject(objectId: string, width: number, height: number): SheetObject | null {
    const object = this.context.engine.getSheetObject(objectId);
    if (!object) return null;
    return this.updateObjectAnchor(objectId, {
      ...object.anchor,
      width,
      height,
    });
  }

  updateChartSpec(objectId: string, spec: ChartSheetObjectSpec): SheetObject | null {
    return this.chartCommands.updateChartSpec(objectId, spec);
  }

  updateChartSource(
    objectId: string,
    source: ChartDataSource | undefined,
  ): SheetObject | null {
    return this.chartCommands.updateChartSource(objectId, source);
  }

  setChartTitle(objectId: string, title: string): SheetObject | null {
    return this.chartCommands.setChartTitle(objectId, title);
  }

  setChartType(objectId: string, chartType: ChartType): SheetObject | null {
    return this.chartCommands.setChartType(objectId, chartType);
  }

  updateChartAxis(
    objectId: string,
    axis: SpreadsheetChartAxisKey,
    patch: Partial<ChartAxisSpec> | null,
  ): SheetObject | null {
    return this.chartCommands.updateChartAxis(objectId, axis, patch);
  }

  updateChartDataLabels(
    objectId: string,
    patch: Partial<ChartDataLabelsSpec>,
  ): SheetObject | null {
    return this.chartCommands.updateChartDataLabels(objectId, patch);
  }

  updateChartDataOptions(
    objectId: string,
    patch: Partial<ChartDataOptions>,
  ): SheetObject | null {
    return this.chartCommands.updateChartDataOptions(objectId, patch);
  }

  updateChartDisplayOptions(
    objectId: string,
    patch: SpreadsheetChartDisplayOptionsPatch,
  ): SheetObject | null {
    return this.chartCommands.updateChartDisplayOptions(objectId, patch);
  }

  updateChartLegend(
    objectId: string,
    patch: Partial<ChartLegendSpec>,
  ): SheetObject | null {
    return this.chartCommands.updateChartLegend(objectId, patch);
  }

  updateChartStyle(
    objectId: string,
    patch: Partial<ChartStyleSpec>,
  ): SheetObject | null {
    return this.chartCommands.updateChartStyle(objectId, patch);
  }

  setChartSeriesAxisGroup(
    objectId: string,
    seriesIndex: number,
    axisGroup: ChartAxisGroup,
  ): SheetObject | null {
    return this.chartCommands.setChartSeriesAxisGroup(
      objectId,
      seriesIndex,
      axisGroup,
    );
  }

  setChartSeriesType(
    objectId: string,
    seriesIndex: number,
    chartType: ChartType | undefined,
  ): SheetObject | null {
    return this.chartCommands.setChartSeriesType(
      objectId,
      seriesIndex,
      chartType,
    );
  }

  addChartSeries(
    objectId: string,
    valuesSource: ChartRangeReference,
    options: { color?: string; name?: string } = {},
  ): SheetObject | null {
    return this.chartCommands.addChartSeries(objectId, valuesSource, options);
  }

  moveChartSeries(
    objectId: string,
    seriesIndex: number,
    targetIndex: number,
  ): SheetObject | null {
    return this.chartCommands.moveChartSeries(
      objectId,
      seriesIndex,
      targetIndex,
    );
  }

  removeChartSeries(objectId: string, seriesIndex: number): SheetObject | null {
    return this.chartCommands.removeChartSeries(objectId, seriesIndex);
  }

  setChartCategorySource(
    objectId: string,
    source: ChartRangeReference | undefined,
  ): SheetObject | null {
    return this.chartCommands.setChartCategorySource(objectId, source);
  }

  setChartSeriesName(
    objectId: string,
    seriesIndex: number,
    input: SpreadsheetChartSeriesNameInput,
  ): SheetObject | null {
    return this.chartCommands.setChartSeriesName(objectId, seriesIndex, input);
  }

  setChartSeriesRange(
    objectId: string,
    seriesIndex: number,
    target: SpreadsheetChartSeriesRangeTarget,
    source: ChartRangeReference | undefined,
  ): SheetObject | null {
    return this.chartCommands.setChartSeriesRange(
      objectId,
      seriesIndex,
      target,
      source,
    );
  }

  setChartSeriesColor(
    objectId: string,
    seriesIndex: number,
    color: string | undefined,
  ): SheetObject | null {
    return this.chartCommands.setChartSeriesColor(objectId, seriesIndex, color);
  }

  setChartSeriesStyle(
    objectId: string,
    seriesIndex: number,
    style: ChartSeriesStyle | undefined,
  ): SheetObject | null {
    return this.chartCommands.setChartSeriesStyle(objectId, seriesIndex, style);
  }

  setChartCategoryColor(
    objectId: string,
    categoryIndex: number,
    color: string | undefined,
  ): SheetObject | null {
    return this.chartCommands.setChartCategoryColor(
      objectId,
      categoryIndex,
      color,
    );
  }

  setChartDataConfiguration(
    objectId: string,
    series: readonly ChartSeriesSpec[],
    categoryRange: SelectionRange | undefined,
  ): SheetObject | null {
    return this.chartCommands.setChartDataConfiguration(
      objectId,
      series,
      categoryRange,
    );
  }

  setChartLegendVisible(
    objectId: string,
    visible: boolean,
  ): SheetObject | null {
    return this.chartCommands.setChartLegendVisible(objectId, visible);
  }

  setChartSourceOrientation(
    objectId: string,
    orientation: ChartSourceOrientation,
  ): SheetObject | null {
    return this.chartCommands.setChartSourceOrientation(objectId, orientation);
  }

  setChartSourceRange(
    objectId: string,
    range: SelectionRange,
    sheetId?: string,
  ): SheetObject | null {
    return this.chartCommands.setChartSourceRange(objectId, range, sheetId);
  }

  duplicateObject(objectId: string): SheetObject | null {
    const object = this.context.withDocumentHistoryResult(
      () => this.context.engine.duplicateSheetObject(objectId),
      (result) => result !== null,
    );
    if (!object) return null;
    this.context.setState({
      ...this.context.resetEditingState(object.sheetId),
      selectedSheetObjectId: object.id,
    });
    return object;
  }

  deleteObject(objectId: string): boolean {
    const removed = this.context.withDocumentHistoryResult(
      () => this.context.engine.removeSheetObject(objectId),
      (result) => result,
    );
    if (!removed) return false;
    const request = this.slicerMutationStateByObjectId.get(objectId)?.request;
    if (request) this.cancelPivotSlicerMutationRequest(request);
    this.slicerMutationStateByObjectId.delete(objectId);
    if (this.context.getState().selectedSheetObjectId === objectId) {
      this.context.setState({ selectedSheetObjectId: null });
    }
    return true;
  }

  dispatchCommand(command: unknown): boolean {
    if (!isSheetObjectCommand(command)) return false;

    switch (command.kind) {
      case "createPivotChart":
        return this.createPivotChart(
          command.pivotTableId,
          command.anchor,
        ) !== null;
      case "activatePivotTable":
        return this.activatePivotTable(command.pivotTableId);
      case "createPivotSlicer":
        return this.createPivotSlicer(
          command.pivotTableId,
          command.fieldId,
          command.anchor,
        ) !== null;
      case "createPivotTimeline":
        return this.createPivotTimeline(
          command.pivotTableId,
          command.fieldId,
          command.anchor,
        ) !== null;
      case "setPivotSlicerSelection":
        return this.setPivotSlicerSelection(
          command.objectId,
          command.selectedMemberKeys,
        ) !== null;
      case "clearPivotSlicerSelection":
        return this.clearPivotSlicerSelection(command.objectId) !== null;
      case "setPivotSlicerConnections":
        return this.setPivotSlicerConnections(
          command.objectId,
          command.pivotTableIds,
        ) !== null;
      case "setPivotTimelineLevel":
        return this.setPivotTimelineLevel(
          command.objectId,
          command.level,
        ) !== null;
      case "setPivotTimelineRange":
        return this.setPivotTimelineRange(
          command.objectId,
          command.startBucketKey,
          command.endBucketKey,
        ) !== null;
      case "createChartSheetObject":
        return this.createChartObject(command.anchor) !== null;
      case "createChartFromSelection":
        return this.createChartFromSelection(command.anchor) !== null;
      case "updateChartSpec":
        return this.updateChartSpec(command.objectId, command.spec) !== null;
      case "updateChartSource":
        return this.updateChartSource(command.objectId, command.source) !== null;
      case "setChartTitle":
        return this.setChartTitle(command.objectId, command.title) !== null;
      case "setChartType":
        return this.setChartType(command.objectId, command.chartType) !== null;
      case "updateChartAxis":
        return this.updateChartAxis(command.objectId, command.axis, command.patch) !== null;
      case "updateChartDataLabels":
        return this.updateChartDataLabels(command.objectId, command.patch) !== null;
      case "updateChartDataOptions":
        return this.updateChartDataOptions(command.objectId, command.patch) !== null;
      case "updateChartDisplayOptions":
        return this.updateChartDisplayOptions(command.objectId, command.patch) !== null;
      case "updateChartLegend":
        return this.updateChartLegend(command.objectId, command.patch) !== null;
      case "updateChartStyle":
        return this.updateChartStyle(command.objectId, command.patch) !== null;
      case "setChartSeriesAxisGroup":
        return this.setChartSeriesAxisGroup(
          command.objectId,
          command.seriesIndex,
          command.axisGroup,
        ) !== null;
      case "setChartSeriesType":
        return this.setChartSeriesType(
          command.objectId,
          command.seriesIndex,
          command.chartType,
        ) !== null;
      case "addChartSeries":
        return this.addChartSeries(command.objectId, command.valuesSource, {
          color: command.color,
          name: command.name,
        }) !== null;
      case "moveChartSeries":
        return this.moveChartSeries(
          command.objectId,
          command.seriesIndex,
          command.targetIndex,
        ) !== null;
      case "removeChartSeries":
        return this.removeChartSeries(command.objectId, command.seriesIndex) !== null;
      case "setChartCategorySource":
        return this.setChartCategorySource(command.objectId, command.source) !== null;
      case "setChartSeriesName":
        return this.setChartSeriesName(
          command.objectId,
          command.seriesIndex,
          command.input,
        ) !== null;
      case "setChartSeriesRange":
        return this.setChartSeriesRange(
          command.objectId,
          command.seriesIndex,
          command.target,
          command.source,
        ) !== null;
      case "setChartSeriesColor":
        return this.setChartSeriesColor(command.objectId, command.seriesIndex, command.color) !== null;
      case "setChartSeriesStyle":
        return this.setChartSeriesStyle(command.objectId, command.seriesIndex, command.style) !== null;
      case "setChartCategoryColor":
        return this.setChartCategoryColor(command.objectId, command.categoryIndex, command.color) !== null;
      case "setChartDataConfiguration":
        return this.setChartDataConfiguration(
          command.objectId,
          command.series,
          command.categoryRange,
        ) !== null;
      case "setChartLegendVisible":
        return this.setChartLegendVisible(command.objectId, command.visible) !== null;
      case "setChartSourceOrientation":
        return this.setChartSourceOrientation(command.objectId, command.orientation) !== null;
      case "setChartSourceRange":
        return this.setChartSourceRange(command.objectId, command.range, command.sheetId) !== null;
      case "selectSheetObject":
        return this.selectObject(command.objectId);
      case "updateSheetObjectAnchor":
        return this.updateObjectAnchor(command.objectId, command.anchor) !== null;
      case "moveSheetObject":
        return this.moveObject(command.objectId, command.deltaX, command.deltaY) !== null;
      case "resizeSheetObject":
        return this.resizeObject(command.objectId, command.width, command.height) !== null;
      case "duplicateSheetObject":
        return this.duplicateObject(command.objectId) !== null;
      case "deleteSheetObject":
        return this.deleteObject(command.objectId);
    }
  }

  async dispatchCommandAsync(
    command: unknown,
  ): Promise<SpreadsheetSheetObjectCommandResult> {
    if (!isSheetObjectCommand(command)) {
      return { ok: false, code: "invalidCommand" };
    }
    switch (command.kind) {
      case "setPivotSlicerSelection":
        return this.setPivotSlicerSelectionAsync(
          command.objectId,
          command.selectedMemberKeys,
        );
      case "clearPivotSlicerSelection":
        return this.setPivotSlicerSelectionAsync(command.objectId, null);
      case "setPivotSlicerConnections":
        return this.setPivotSlicerConnectionsAsync(
          command.objectId,
          command.pivotTableIds,
        );
      case "setPivotTimelineRange": {
        const memberKeys = this.getPivotTimelineRangeMemberKeys(
          command.objectId,
          command.startBucketKey,
          command.endBucketKey,
        );
        return memberKeys
          ? this.setPivotSlicerSelectionAsync(command.objectId, memberKeys)
          : { ok: false, code: "invalidCommand" };
      }
      default:
        return {
          ok: true,
          changed: this.dispatchCommand(command),
        };
    }
  }

  private setPivotSlicerSelectionAsync(
    objectId: string,
    selectedMemberKeys: readonly string[] | null,
  ): Promise<SpreadsheetSheetObjectCommandResult> {
    const object = this.context.engine.getSheetObject(objectId);
    const affectedPivotTableIds = object?.kind === "slicer"
      ? object.slicer.pivotTableIds
      : [];
    return this.runPivotSlicerMutation(
      objectId,
      affectedPivotTableIds,
      () => this.context.engine.setPivotSlicerSelectionAsync(
        objectId,
        selectedMemberKeys,
      ),
    );
  }

  private setPivotSlicerConnectionsAsync(
    objectId: string,
    pivotTableIds: readonly string[],
  ): Promise<SpreadsheetSheetObjectCommandResult> {
    const object = this.context.engine.getSheetObject(objectId);
    const affectedPivotTableIds = object?.kind === "slicer"
      ? [...new Set([...object.slicer.pivotTableIds, ...pivotTableIds])]
      : [...new Set(pivotTableIds)];
    return this.runPivotSlicerMutation(
      objectId,
      affectedPivotTableIds,
      () => this.context.engine.setPivotSlicerConnectionsAsync(
        objectId,
        pivotTableIds,
      ),
    );
  }

  private async runPivotSlicerMutation(
    objectId: string,
    affectedPivotTableIds: readonly string[],
    createTask: () => PivotSlicerMutationTask,
  ): Promise<SpreadsheetSheetObjectCommandResult> {
    const currentRequest = this.slicerMutationStateByObjectId.get(objectId)?.request;
    if (currentRequest) this.cancelPivotSlicerMutationRequest(currentRequest);
    const request: PivotSlicerMutationRequest = {
      affectedPivotTableIds: [...new Set(affectedPivotTableIds)].sort(
        (left, right) => left.localeCompare(right),
      ),
      canceled: false,
      createTask,
      objectId,
    };
    this.slicerMutationStateByObjectId.set(objectId, { request });
    this.context.notify();
    try {
      return await this.context.withDocumentHistoryResultAsync(
        async (): Promise<SpreadsheetSheetObjectCommandResult> => {
          const result = await this.context.pivotCommandQueue.enqueueAll(
            request.affectedPivotTableIds,
            () => this.executePivotSlicerMutationRequest(request),
          );
          if (this.slicerMutationStateByObjectId.get(objectId)?.request === request) {
            if (
              !result.ok
              && result.error
              && result.error.code !== "computationCanceled"
            ) {
              this.slicerMutationStateByObjectId.set(objectId, {
                lastError: result.error,
              });
            } else {
              this.slicerMutationStateByObjectId.delete(objectId);
            }
          }
          this.context.notify();
          if (!result.ok) {
            if (result.error?.code === "computationCanceled") {
              return { ok: true, changed: false };
            }
            return {
              ok: false,
              code: "mutationFailed",
              ...(result.error ? { error: result.error } : {}),
            };
          }
          this.context.setState({
            activeSheetId: result.object.sheetId,
            selectedSheetObjectId: result.object.id,
          });
          return { ok: true, changed: result.changed };
        },
        (result) => result.ok && result.changed,
      );
    } catch (error) {
      if (this.slicerMutationStateByObjectId.get(objectId)?.request === request) {
        this.slicerMutationStateByObjectId.delete(objectId);
      }
      this.context.notify();
      throw error;
    }
  }

  private async executePivotSlicerMutationRequest(
    request: PivotSlicerMutationRequest,
  ): Promise<PivotSlicerMutationResult> {
    if (request.canceled) {
      return this.createCanceledPivotSlicerMutationResult(request);
    }
    const task = request.createTask();
    request.task = task;
    return task.result;
  }

  private cancelPivotSlicerMutationRequest(
    request: PivotSlicerMutationRequest,
  ): void {
    if (request.canceled) return;
    request.canceled = true;
    request.task?.cancel();
  }

  private createCanceledPivotSlicerMutationResult(
    request: PivotSlicerMutationRequest,
  ): PivotSlicerMutationResult {
    return {
      ok: false,
      code: "pivotRefreshFailed",
      error: {
        code: "computationCanceled",
        message: "Pivot slicer mutation was canceled.",
        ...(request.affectedPivotTableIds[0]
          ? { pivotTableId: request.affectedPivotTableIds[0] }
          : {}),
      },
    };
  }
}

function isSheetObjectCommand(command: unknown): command is SpreadsheetSheetObjectCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) return false;
  const kind = command.kind;
  return (
    kind === "createPivotChart"
    || kind === "activatePivotTable"
    || kind === "createPivotSlicer"
    || kind === "createPivotTimeline"
    || kind === "setPivotSlicerSelection"
    || kind === "clearPivotSlicerSelection"
    || kind === "setPivotSlicerConnections"
    || kind === "setPivotTimelineLevel"
    || kind === "setPivotTimelineRange"
    || kind === "createChartSheetObject"
    || kind === "createChartFromSelection"
    || kind === "updateChartSpec"
    || kind === "updateChartSource"
    || kind === "setChartTitle"
    || kind === "setChartType"
    || kind === "updateChartAxis"
    || kind === "updateChartDataLabels"
    || kind === "updateChartDataOptions"
    || kind === "updateChartDisplayOptions"
    || kind === "updateChartLegend"
    || kind === "updateChartStyle"
    || kind === "setChartSeriesAxisGroup"
    || kind === "setChartSeriesType"
    || kind === "addChartSeries"
    || kind === "moveChartSeries"
    || kind === "removeChartSeries"
    || kind === "setChartCategorySource"
    || kind === "setChartSeriesName"
    || kind === "setChartSeriesRange"
    || kind === "setChartSeriesColor"
    || kind === "setChartSeriesStyle"
    || kind === "setChartCategoryColor"
    || kind === "setChartDataConfiguration"
    || kind === "setChartLegendVisible"
    || kind === "setChartSourceOrientation"
    || kind === "setChartSourceRange"
    || kind === "selectSheetObject"
    || kind === "updateSheetObjectAnchor"
    || kind === "moveSheetObject"
    || kind === "resizeSheetObject"
    || kind === "duplicateSheetObject"
    || kind === "deleteSheetObject"
  );
}

function normalizeSelectionRange(range: Pick<SelectionRange, "start" | "end">): SelectionRange {
  const bounds = normalizeBounds(range);
  return {
    start: { ...bounds.topLeft },
    end: { ...bounds.bottomRight },
  };
}

const PIVOT_TIMELINE_LEVELS: readonly PivotTimelineLevel[] = [
  "year",
  "quarter",
  "month",
  "day",
];

function createPivotTimelineReadModel({
  fieldId,
  level,
  locale,
  numericBackend,
  objectId,
  selectedMemberKeys,
  sourceMembers,
}: {
  fieldId: string;
  level: PivotTimelineLevel;
  locale?: string;
  numericBackend: NumericBackend;
  objectId: string;
  selectedMemberKeys: readonly string[];
  sourceMembers: readonly PivotSourceMember[];
}): SpreadsheetPivotTimelineReadModel | null {
  const bucketByKey = new Map<string, {
    count: number;
    key: string;
    label: string;
    memberKeys: string[];
    sortValue: number;
  }>();
  for (const member of sourceMembers) {
    if (member.fieldId !== fieldId || !isNumericValue(member.value)) continue;
    const serial = numericBackend.toApproxNumber(member.value);
    const parts = getSerialDateParts(serial);
    const bucket = getPivotTimelineBucket(level, parts, locale);
    const existing = bucketByKey.get(bucket.key);
    const memberKey = createPivotCellValueKey(member.value, numericBackend);
    if (existing) {
      existing.count += member.count;
      existing.memberKeys.push(memberKey);
    } else {
      bucketByKey.set(bucket.key, {
        ...bucket,
        count: member.count,
        memberKeys: [memberKey],
      });
    }
  }
  const buckets = [...bucketByKey.values()].sort((left, right) => (
    left.sortValue - right.sortValue || left.key.localeCompare(right.key)
  ));
  if (buckets.length === 0) return null;

  const selectedKeySet = new Set(selectedMemberKeys);
  const selectedBucketIndexes = buckets.flatMap((bucket, index) => (
    bucket.memberKeys.some((key) => selectedKeySet.has(key)) ? [index] : []
  ));
  const firstSelectedIndex = selectedBucketIndexes[0] ?? null;
  const lastSelectedIndex = selectedBucketIndexes.length > 0
    ? selectedBucketIndexes[selectedBucketIndexes.length - 1]!
    : null;
  const selectedStartBucketKey = firstSelectedIndex === null
    ? null
    : buckets[firstSelectedIndex]!.key;
  const selectedEndBucketKey = lastSelectedIndex === null
    ? null
    : buckets[lastSelectedIndex]!.key;

  return {
    buckets: buckets.map((bucket) => ({
      count: bucket.count,
      extendCommand: {
        endBucketKey: bucket.key,
        kind: "setPivotTimelineRange" as const,
        objectId,
        startBucketKey: selectedStartBucketKey ?? bucket.key,
      },
      isSelected: bucket.memberKeys.some((key) => selectedKeySet.has(key)),
      key: bucket.key,
      label: bucket.label,
      selectCommand: {
        endBucketKey: bucket.key,
        kind: "setPivotTimelineRange" as const,
        objectId,
        startBucketKey: bucket.key,
      },
    })),
    level,
    levelOptions: PIVOT_TIMELINE_LEVELS.map((candidate) => ({
      command: {
        kind: "setPivotTimelineLevel" as const,
        level: candidate,
        objectId,
      },
      isActive: candidate === level,
      level: candidate,
    })),
    selectedEndBucketKey,
    selectedStartBucketKey,
  };
}

function getPivotTimelineBucket(
  level: PivotTimelineLevel,
  parts: ReturnType<typeof getSerialDateParts>,
  locale?: string,
): { key: string; label: string; sortValue: number } {
  const month = String(parts.month).padStart(2, "0");
  const day = String(parts.day).padStart(2, "0");
  const date = new Date(Date.UTC(parts.year, parts.month - 1, parts.day));
  switch (level) {
    case "year":
      return {
        key: `year:${parts.year}`,
        label: String(parts.year),
        sortValue: Date.UTC(parts.year, 0, 1),
      };
    case "quarter": {
      const quarter = Math.floor((parts.month - 1) / 3) + 1;
      return {
        key: `quarter:${parts.year}:Q${quarter}`,
        label: `Q${quarter} ${parts.year}`,
        sortValue: Date.UTC(parts.year, (quarter - 1) * 3, 1),
      };
    }
    case "month":
      return {
        key: `month:${parts.year}-${month}`,
        label: new Intl.DateTimeFormat(locale, {
          month: "short",
          timeZone: "UTC",
          year: "numeric",
        }).format(date),
        sortValue: Date.UTC(parts.year, parts.month - 1, 1),
      };
    case "day":
      return {
        key: `day:${parts.year}-${month}-${day}`,
        label: new Intl.DateTimeFormat(locale, {
          day: "numeric",
          month: "short",
          timeZone: "UTC",
          year: "numeric",
        }).format(date),
        sortValue: Date.UTC(parts.year, parts.month - 1, parts.day),
      };
  }
}

function stringArraysEqual(
  left: readonly string[] | undefined,
  right: readonly string[] | undefined,
): boolean {
  if (!left || !right) return left === right;
  return left.length === right.length
    && left.every((value, index) => value === right[index]);
}

function setsHaveSameStrings(
  left: readonly string[],
  right: readonly string[],
): boolean {
  return left.length === right.length
    && left.every((value) => right.includes(value));
}

function boundsAreSingleCell(bounds: { topLeft: CellCoord; bottomRight: CellCoord }): boolean {
  return bounds.topLeft.row === bounds.bottomRight.row
    && bounds.topLeft.col === bounds.bottomRight.col;
}

function createResolvedBubbleEditorSeries(
  definition: ResolvedBubbleSeriesDefinition,
): ResolvedChartData["series"][number] {
  return {
    ...(definition.presentation.axisGroup
      ? { axisGroup: definition.presentation.axisGroup }
      : {}),
    ...(definition.roles.size
      ? {
          bubbleSizeCells: definition.roles.size.cells,
          bubbleSizes: definition.roles.size.values,
        }
      : {}),
    ...(definition.presentation.chartType
      ? { chartType: definition.presentation.chartType }
      : {}),
    ...(definition.presentation.color
      ? { color: definition.presentation.color }
      : {}),
    ...(definition.label ? { label: definition.label } : {}),
    presentationIndex: definition.specIndex,
    ...(definition.sourceIndex !== undefined
      ? { sourceIndex: definition.sourceIndex }
      : {}),
    name: definition.name,
    valueCells: definition.roles.y?.cells ?? [],
    values: definition.roles.y?.values ?? [],
    ...(definition.roles.x
      ? {
          xValueCells: definition.roles.x.cells,
          xValues: definition.roles.x.values,
        }
      : {}),
  };
}

function getBubbleDefinitionNameSource(
  definition: ResolvedBubbleSeriesDefinition,
): NonNullable<ChartSeriesSpec["nameSource"]> | undefined {
  if (definition.nameOrigin.kind === "cell") {
    return {
      cell: { ...definition.nameOrigin.reference.cell },
      sheetId: definition.nameOrigin.reference.sheetId,
    };
  }
  if (definition.nameOrigin.kind !== "sourceLabel") {
    return undefined;
  }
  return definition.nameOrigin.reference
    ? {
        cell: { ...definition.nameOrigin.reference.cell },
        sheetId: definition.nameOrigin.reference.sheetId,
      }
    : undefined;
}

function getBubbleRoleReference(
  role: ResolvedBubbleRoleDefinition | undefined,
): ChartRangeReference | undefined {
  return role?.origin.kind === "range"
    ? role.origin.reference
    : role?.reference;
}

/**
 * Ranges taller than wide read categories down the rows (series in columns);
 * wider ranges read categories across the columns.
 */
function getDefaultChartOrientation(
  bounds: { topLeft: CellCoord; bottomRight: CellCoord },
): ChartSourceOrientation {
  const rowCount = bounds.bottomRight.row - bounds.topLeft.row + 1;
  const colCount = bounds.bottomRight.col - bounds.topLeft.col + 1;
  return rowCount >= colCount ? "columns" : "rows";
}

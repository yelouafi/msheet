import type { ChartPointRenderData } from "@msheet/charts";
import { legacyChartPointData } from "./legacy-chart-point-data";
import type { CellCoord, SelectionState, SheetObject, PivotTimelineLevel } from "@msheet/core/types";
import { isNumericValue, type NumericBackend } from "@msheet/core/numeric";
import { getSerialDateParts } from "@msheet/core/temporal";
import {createPivotCellValueKey} from "@msheet/pivot";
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
import type { SessionKernel } from "./session-kernel";
import {
  createPivotFilterMembersFromMembers,
} from "./pivot-table-filter-read-model";
import type { PivotTableCommandQueue } from "./pivot-table-command-queue";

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

export type SpreadsheetSheetObjectCommand =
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
      kind: "selectSheetObject";
      objectId: string | null;
    };

export interface SpreadsheetSheetObjectSessionApi {
  clearPivotSlicerSelection(objectId: string): SheetObject | null;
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
  dispatchCommand(command: unknown): boolean;
  dispatchCommandAsync(command: unknown): Promise<SpreadsheetSheetObjectCommandResult>;
  getPivotSlicerInsertReadModel(): SpreadsheetPivotSlicerInsertReadModel | null;
  getPivotSlicerReadModel(objectId?: string): SpreadsheetPivotSlicerReadModel | null;
  getPivotTimelineInsertReadModel(): SpreadsheetPivotTimelineInsertReadModel | null;
  getReadModel(): SpreadsheetSheetObjectReadModel;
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
}

export class SheetObjectSessionFacet implements SpreadsheetSheetObjectSessionApi {
  private readonly slicerMutationStateByObjectId = new Map<
    string,
    PivotSlicerMutationState
  >();

  constructor(private readonly context: SheetObjectSessionContext) {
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

  dispatchCommand(command: unknown): boolean {
    if (!isSheetObjectCommand(command)) return false;

    switch (command.kind) {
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
      case "selectSheetObject":
        return this.selectObject(command.objectId);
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
    kind === "createPivotSlicer"
    || kind === "createPivotTimeline"
    || kind === "setPivotSlicerSelection"
    || kind === "clearPivotSlicerSelection"
    || kind === "setPivotSlicerConnections"
    || kind === "setPivotTimelineLevel"
    || kind === "setPivotTimelineRange"
    || kind === "selectSheetObject"
  );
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

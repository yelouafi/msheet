import type { DeepReadonly } from "@msheet/core/readonly";
import { normalizeBounds } from "@msheet/core/bounds";
import { coordToLabel } from "@msheet/core/cell-address";
import type { CellData, SelectionRange } from "@msheet/core/types";
import type {
  SpreadsheetEngine,
  DataValidationWarning,
  WorkbookFillDirection,
  WorkbookFillResult,
  WorkbookFillSeriesType,
} from "@msheet/workbook";

export interface SpreadsheetFillSelectionCommand {
  kind: "fillSelection";
  direction: WorkbookFillDirection;
}

export interface SpreadsheetFillSeriesCommand {
  kind: "fillSeries";
  direction: WorkbookFillDirection;
  seriesType: WorkbookFillSeriesType;
  step: number;
  stopValue?: number | string;
}

export type SpreadsheetFillCommand =
  | SpreadsheetFillSelectionCommand
  | SpreadsheetFillSeriesCommand;

export interface SpreadsheetFillDirectionReadModel {
  command: SpreadsheetFillSelectionCommand;
  direction: WorkbookFillDirection;
  enabled: boolean;
}

export interface SpreadsheetFillReadModel {
  directions: readonly SpreadsheetFillDirectionReadModel[];
  fillSeriesEnabled: boolean;
}

export interface SpreadsheetFillSeriesDialogReadModel {
  defaultDirection: WorkbookFillDirection;
  defaultSeriesType: WorkbookFillSeriesType;
  directionOptions: readonly {
    direction: WorkbookFillDirection;
    enabled: boolean;
  }[];
  enabled: boolean;
  range: SelectionRange;
  rangeLabel: string;
  step: number;
}

export interface SpreadsheetFillSessionApi {
  createSeriesCommand(input: Omit<SpreadsheetFillSeriesCommand, "kind">): SpreadsheetFillSeriesCommand;
  dispatch(command: unknown): boolean;
  execute(command: SpreadsheetFillCommand): boolean;
  getReadModel(): SpreadsheetFillReadModel;
  getSeriesDialogReadModel(): SpreadsheetFillSeriesDialogReadModel;
}

interface FillSessionState {
  activeSheetId: string;
  editingCell: { row: number; col: number } | null;
  selection: {
    ranges: SelectionRange[];
  };
}

export interface FillSessionContext {
  dismissClipboardOverlay(): void;
  engine: SpreadsheetEngine;
  getState(): FillSessionState;
  setDataValidationFeedback(warning: DataValidationWarning | null): void;
  withDocumentHistoryResult<T>(
    action: () => T,
    shouldRecord?: (result: T) => boolean,
  ): T;
}

const FILL_DIRECTIONS = [
  "down",
  "up",
  "left",
  "right",
] as const satisfies readonly WorkbookFillDirection[];

const FILL_SERIES_TYPES = [
  "number",
  "date",
  "weekday",
  "month",
  "text-number",
] as const satisfies readonly WorkbookFillSeriesType[];

function getSelectedRange(state: FillSessionState): SelectionRange {
  return state.selection.ranges[0] ?? {
    start: { row: 0, col: 0 },
    end: { row: 0, col: 0 },
  };
}

function rangeSupportsDirection(
  range: SelectionRange,
  direction: WorkbookFillDirection,
): boolean {
  const bounds = normalizeBounds(range);
  return direction === "down" || direction === "up"
    ? bounds.bottomRight.row > bounds.topLeft.row
    : bounds.bottomRight.col > bounds.topLeft.col;
}

function getDefaultDirection(range: SelectionRange): WorkbookFillDirection {
  return rangeSupportsDirection(range, "down") ? "down" : "right";
}

function getSourceCell(
  engine: SpreadsheetEngine,
  sheetId: string,
  range: SelectionRange,
  direction: WorkbookFillDirection,
): DeepReadonly<CellData> | undefined {
  const bounds = normalizeBounds(range);
  const row = direction === "up" ? bounds.bottomRight.row : bounds.topLeft.row;
  const col = direction === "left" ? bounds.bottomRight.col : bounds.topLeft.col;
  return engine.getCellData(sheetId, row, col);
}

function inferSeriesType(
  cell: DeepReadonly<CellData> | undefined,
): WorkbookFillSeriesType {
  if (cell?.source?.kind === "temporal" && cell.source.temporalKind !== "time") {
    return "date";
  }
  if (cell && /\d+\D*$/.test(cell.input) && typeof cell.value === "string") {
    return "text-number";
  }
  return "number";
}

function formatRangeLabel(range: SelectionRange): string {
  const bounds = normalizeBounds(range);
  const start = coordToLabel(bounds.topLeft);
  const end = coordToLabel(bounds.bottomRight);
  return start === end ? start : `${start}:${end}`;
}

function isSuccessfulFill(result: WorkbookFillResult): boolean {
  return result.ok && result.changed;
}

export class FillSessionFacet implements SpreadsheetFillSessionApi {
  constructor(private readonly context: FillSessionContext) {}

  createSeriesCommand(
    input: Omit<SpreadsheetFillSeriesCommand, "kind">,
  ): SpreadsheetFillSeriesCommand {
    return { kind: "fillSeries", ...input };
  }

  dispatch(command: unknown): boolean {
    return isSpreadsheetFillCommand(command) ? this.execute(command) : false;
  }

  execute(command: SpreadsheetFillCommand): boolean {
    const state = this.context.getState();
    const range = getSelectedRange(state);
    if (
      state.editingCell
      || state.selection.ranges.length !== 1
      || !rangeSupportsDirection(range, command.direction)
      || this.context.engine.hasMergeInRange(state.activeSheetId, normalizeBounds(range))
      || (command.kind === "fillSeries"
        && (
          !Number.isFinite(command.step)
          || command.step === 0
          || ((command.seriesType === "date"
            || command.seriesType === "weekday"
            || command.seriesType === "month")
            && !Number.isSafeInteger(command.step))
        ))
    ) {
      return false;
    }

    const result = this.context.withDocumentHistoryResult(
      () => this.context.engine.fillRange(
        state.activeSheetId,
        range,
        command.kind === "fillSelection"
          ? { kind: "copy", direction: command.direction }
          : {
              kind: "series",
              direction: command.direction,
              seriesType: command.seriesType,
              step: command.step,
              ...(command.stopValue !== undefined ? { stopValue: command.stopValue } : {}),
            },
      ),
      isSuccessfulFill,
    );
    if (!result.ok || !result.changed) {
      this.context.setDataValidationFeedback(null);
      return false;
    }
    this.context.setDataValidationFeedback(result.warning ?? result.warnings?.[0] ?? null);
    this.context.dismissClipboardOverlay();
    return true;
  }

  getReadModel(): SpreadsheetFillReadModel {
    const state = this.context.getState();
    const range = getSelectedRange(state);
    const baseEnabled = !state.editingCell
      && state.selection.ranges.length === 1
      && !this.context.engine.hasMergeInRange(state.activeSheetId, normalizeBounds(range));
    const directions = FILL_DIRECTIONS.map((direction) => ({
      command: { kind: "fillSelection" as const, direction },
      direction,
      enabled: baseEnabled && rangeSupportsDirection(range, direction),
    }));
    return {
      directions,
      fillSeriesEnabled: directions.some((option) => option.enabled),
    };
  }

  getSeriesDialogReadModel(): SpreadsheetFillSeriesDialogReadModel {
    const state = this.context.getState();
    const range = getSelectedRange(state);
    const defaultDirection = getDefaultDirection(range);
    const readModel = this.getReadModel();
    return {
      defaultDirection,
      defaultSeriesType: inferSeriesType(getSourceCell(
        this.context.engine,
        state.activeSheetId,
        range,
        defaultDirection,
      )),
      directionOptions: readModel.directions.map(({ direction, enabled }) => ({
        direction,
        enabled,
      })),
      enabled: readModel.fillSeriesEnabled,
      range,
      rangeLabel: formatRangeLabel(range),
      step: 1,
    };
  }
}

function isSpreadsheetFillCommand(command: unknown): command is SpreadsheetFillCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) return false;
  if (!("direction" in command) || typeof command.direction !== "string") return false;
  if (!FILL_DIRECTIONS.includes(command.direction as WorkbookFillDirection)) return false;
  if (command.kind === "fillSelection") return true;
  if (command.kind !== "fillSeries") return false;
  return "seriesType" in command
    && typeof command.seriesType === "string"
    && FILL_SERIES_TYPES.includes(command.seriesType as WorkbookFillSeriesType)
    && "step" in command
    && typeof command.step === "number";
}

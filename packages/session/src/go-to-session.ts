import {
  isSingleCellBounds,
  normalizeBounds,
  type RectBounds,
} from "@msheet/core/bounds";
import { coordToLabel } from "@msheet/core/cell-address";
import { getVisibleNamedRanges } from "@msheet/core/named-ranges";
import { coalesceSelectionRanges, getSelectionBounds } from "@msheet/core/selection";
import type {
  CellCoord,
  SelectionRange,
  SelectionState,
} from "@msheet/core/types";
import type {
  SpreadsheetGoToErrorCode,
  SpreadsheetGoToResult,
  SpreadsheetGoToTarget,
  SpreadsheetSpecialCellKind,
  SpreadsheetSpecialCellOptions,
} from "@msheet/workbook";
import type { SessionKernel } from "./session-kernel";
import { getPivotTableResultReferenceForBounds } from "./pivot-table-result-reference";

export type SpreadsheetGoToSpecialKind =
  | "currentRegion"
  | "lastCell"
  | "visibleCellsOnly"
  | SpreadsheetSpecialCellKind;

export type SpreadsheetGoToSpecialOptions = SpreadsheetSpecialCellOptions;

export type SpreadsheetGoToCommand =
  | {
      kind: "goTo";
      target: string;
    }
  | {
      kind: "goToSpecial";
      options?: SpreadsheetGoToSpecialOptions;
      specialKind: SpreadsheetGoToSpecialKind;
    };

export interface SpreadsheetGoToDialogViewModel {
  namedRangeNames: string[];
  recentTargets: string[];
}

export type SpreadsheetNameBoxCommand = {
  kind: "commitNameBoxValue";
  value: string;
};

export type SpreadsheetNameBoxCommitMode =
  | "defineNamedRange"
  | "goTo"
  | "noop";

export type SpreadsheetNameBoxCommitResult =
  | {
      ok: true;
      mode: SpreadsheetNameBoxCommitMode;
    }
  | {
      ok: false;
      code: SpreadsheetGoToErrorCode;
    };

export interface GoToSessionState {
  activeSheetId: string;
  editingCell: CellCoord | null;
  editingSheetId: string | null;
  editValue: string;
  editCursorPos: number;
  editorSelectionStart: number;
  editorSelectionEnd: number;
  formulaAutocompleteIndex: number;
  formulaSignatureOptionIndex: number;
  formulaRefAnchor: CellCoord | null;
  formulaRefCurrent: CellCoord | null;
  formulaRefSheetId: string | null;
  formulaRefInsertPos: number;
  formulaRefLength: number;
  recentGoToTargets: string[];
  selection: SelectionState;
}

export type GoToSessionStatePatch = Partial<GoToSessionState>;

export interface GoToSessionContext
  extends SessionKernel<GoToSessionState, GoToSessionStatePatch> {
  buildSelectionRange(
    anchor: CellCoord,
    extent: CellCoord,
    sheetId?: string,
  ): {
    activeCell: CellCoord;
    range: SelectionRange;
  };
  buildSelectionState(anchor: CellCoord, extent: CellCoord, sheetId?: string): SelectionState;
  getSelectionNameBoxLabel(): string;
  setSelectionFocus(coord: CellCoord, sheetId?: string): CellCoord;
}

export interface SpreadsheetGoToSessionApi {
  defineNamedRange(name: string): boolean;
  getRecentTargets(): string[];
  getDialogModel(): SpreadsheetGoToDialogViewModel;
  goTo(input: string): SpreadsheetGoToResult;
  goToSpecial(
    kind: SpreadsheetGoToSpecialKind,
    options?: SpreadsheetGoToSpecialOptions,
  ): SpreadsheetGoToResult;
  execute(command: SpreadsheetGoToCommand): SpreadsheetGoToResult;
  dispatch(command: unknown): SpreadsheetGoToResult;
  commitNameBoxValue(value: string): SpreadsheetNameBoxCommitResult;
  executeNameBoxCommand(command: SpreadsheetNameBoxCommand): SpreadsheetNameBoxCommitResult;
  dispatchNameBoxCommand(command: unknown): SpreadsheetNameBoxCommitResult;
}

export interface SpreadsheetCallableGoToSessionApi extends SpreadsheetGoToSessionApi {
  (input: string): SpreadsheetGoToResult;
}

const GO_TO_SPECIAL_CELL_LABELS: Record<SpreadsheetSpecialCellKind, string> = {
  blanks: "Blanks",
  constants: "Constants",
  dataValidation: "Data validation",
  formulas: "Formulas",
  errors: "Errors",
};

function isSpecialCellPredicateKind(
  kind: SpreadsheetGoToSpecialKind,
): kind is SpreadsheetSpecialCellKind {
  return (
    kind === "blanks"
    || kind === "constants"
    || kind === "dataValidation"
    || kind === "formulas"
    || kind === "errors"
  );
}

export class GoToSessionFacet implements SpreadsheetGoToSessionApi {
  constructor(private readonly context: GoToSessionContext) {}

  defineNamedRange(name: string): boolean {
    const state = this.context.getState();
    if (state.selection.ranges.length !== 1) return false;

    const bounds = getSelectionBounds(state.selection);
    const existing = this.context.engine.getNamedRange(name);
    const matchesExistingTarget = existing
      && existing.sheetId === state.activeSheetId
      && existing.start.row === bounds.topLeft.row
      && existing.start.col === bounds.topLeft.col
      && existing.end.row === bounds.bottomRight.row
      && existing.end.col === bounds.bottomRight.col;

    if (existing && !matchesExistingTarget) {
      return false;
    }

    const source = getPivotTableResultReferenceForBounds(
      this.context.engine,
      state.activeSheetId,
      bounds,
    );
    return this.context.engine.defineNamedRange(name, {
      sheetId: state.activeSheetId,
      start: bounds.topLeft,
      end: bounds.bottomRight,
      ...(source ? { source } : {}),
    });
  }

  getRecentTargets(): string[] {
    return [...this.context.getState().recentGoToTargets];
  }

  getDialogModel(): SpreadsheetGoToDialogViewModel {
    const state = this.context.getState();
    const { namedRanges } = this.context.engine.getState();

    return {
      namedRangeNames: getVisibleNamedRanges(namedRanges, state.activeSheetId)
        .map((namedRange) => namedRange.name)
        .sort((left, right) => left.localeCompare(right)),
      recentTargets: this.getRecentTargets(),
    };
  }

  goTo(input: string): SpreadsheetGoToResult {
    const state = this.context.getState();
    const result = this.context.engine.resolveGoToTarget(input, state.activeSheetId);
    if (!result.ok) return result;

    return this.applyGoToTarget(result.target);
  }

  goToSpecial(
    kind: SpreadsheetGoToSpecialKind,
    options?: SpreadsheetGoToSpecialOptions,
  ): SpreadsheetGoToResult {
    const state = this.context.getState();
    const sheetId = state.activeSheetId;
    const { activeCell } = state.selection;

    if (kind === "currentRegion") {
      const region = this.context.engine.getCurrentRegion(sheetId, activeCell);
      if (!region) return { ok: false, code: "noCurrentRegion" };

      return this.applyGoToTarget({
        kind: "reference",
        sheetId,
        range: {
          start: { ...region.topLeft },
          end: { ...region.bottomRight },
        },
        label: this.getRangeReferenceLabel(region.topLeft, region.bottomRight),
      });
    }

    if (kind === "lastCell") {
      const cell = this.context.engine.getLastUsedCell(sheetId);
      if (!cell) return { ok: false, code: "noUsedCell" };

      return this.applyGoToTarget({
        kind: "reference",
        sheetId,
        range: {
          start: { ...cell },
          end: { ...cell },
        },
        label: coordToLabel(cell),
      });
    }

    if (kind === "visibleCellsOnly") {
      const ranges = this.getGoToSpecialVisibleCellRanges(sheetId);
      if (ranges.length === 0) {
        return { ok: false, code: "noMatchingCells" };
      }

      return this.applyGoToTarget({
        kind: "special",
        sheetId,
        ranges,
        label: "Visible cells only",
      });
    }

    if (!isSpecialCellPredicateKind(kind)) {
      return { ok: false, code: "noMatchingCells" };
    }

    const ranges = this.getGoToSpecialCellRanges(sheetId, kind, options);
    if (ranges.length === 0) {
      return { ok: false, code: "noMatchingCells" };
    }

    return this.applyGoToTarget({
      kind: "special",
      sheetId,
      ranges,
      label: GO_TO_SPECIAL_CELL_LABELS[kind],
    });
  }

  execute(command: SpreadsheetGoToCommand): SpreadsheetGoToResult {
    switch (command.kind) {
      case "goTo":
        return this.goTo(command.target);
      case "goToSpecial":
        return this.goToSpecial(command.specialKind, command.options);
    }
  }

  dispatch(command: unknown): SpreadsheetGoToResult {
    if (!isSpreadsheetGoToCommand(command)) {
      return { ok: false, code: "invalidReference" };
    }

    const result = this.execute(command);
    if (result.ok) {
      this.context.dismissClipboardOverlay();
    }
    return result;
  }

  commitNameBoxValue(value: string): SpreadsheetNameBoxCommitResult {
    const target = value.trim();
    if (target === "" || target === this.context.getSelectionNameBoxLabel()) {
      return { ok: true, mode: "noop" };
    }

    const goToResult = this.goTo(target);
    if (goToResult.ok) {
      return { ok: true, mode: "goTo" };
    }

    if (this.defineNamedRange(target)) {
      return { ok: true, mode: "defineNamedRange" };
    }

    return { ok: false, code: goToResult.code };
  }

  executeNameBoxCommand(command: SpreadsheetNameBoxCommand): SpreadsheetNameBoxCommitResult {
    switch (command.kind) {
      case "commitNameBoxValue":
        return this.commitNameBoxValue(command.value);
    }
  }

  dispatchNameBoxCommand(command: unknown): SpreadsheetNameBoxCommitResult {
    if (!isSpreadsheetNameBoxCommand(command)) {
      return { ok: false, code: "invalidReference" };
    }

    const result = this.executeNameBoxCommand(command);
    if (result.ok && result.mode !== "noop") {
      this.context.dismissClipboardOverlay();
    }
    return result;
  }

  private rememberGoToTarget(label: string): string[] {
    return [
      label,
      ...this.context.getState().recentGoToTargets.filter((target) => target !== label),
    ].slice(0, 12);
  }

  private buildSelectionStateFromRanges(
    ranges: SelectionRange[],
    sheetId: string,
  ): SelectionState {
    const state = this.context.getState();
    let activeCell: CellCoord | null = null;
    const selectionRanges: SelectionRange[] = [];

    for (const range of ranges) {
      const selection = this.context.buildSelectionRange(range.start, range.end, sheetId);
      activeCell ??= selection.activeCell;
      selectionRanges.push(selection.range);
    }

    return {
      activeCell: activeCell ?? state.selection.activeCell,
      ranges: selectionRanges,
    };
  }

  private applyGoToTarget(target: SpreadsheetGoToTarget): SpreadsheetGoToResult {
    if (this.context.engine.getSheetVisibility(target.sheetId) !== "visible") {
      return { ok: false, code: "unknownSheet" };
    }
    const selection = target.kind === "special"
      ? this.buildSelectionStateFromRanges(target.ranges, target.sheetId)
      : this.context.buildSelectionState(target.range.start, target.range.end, target.sheetId);
    this.context.setSelectionFocus(selection.activeCell, target.sheetId);
    this.context.setState({
      ...this.resetEditingState(target.sheetId),
      selection,
      recentGoToTargets: target.kind === "special"
        ? this.context.getState().recentGoToTargets
        : this.rememberGoToTarget(target.label),
    });

    return { ok: true, target };
  }

  private resetEditingState(activeSheetId: string): GoToSessionStatePatch {
    return {
      activeSheetId,
      editingCell: null,
      editingSheetId: null,
      editValue: "",
      editCursorPos: 0,
      formulaRefAnchor: null,
      formulaRefCurrent: null,
      formulaRefSheetId: null,
      formulaRefInsertPos: 0,
      formulaRefLength: 0,
      editorSelectionStart: 0,
      editorSelectionEnd: 0,
      formulaAutocompleteIndex: -1,
      formulaSignatureOptionIndex: -1,
    };
  }

  private getRangeReferenceLabel(startCoord: CellCoord, endCoord: CellCoord): string {
    const start = coordToLabel(startCoord);
    const end = coordToLabel(endCoord);
    return start === end ? start : `${start}:${end}`;
  }

  private selectionRangeFromBounds(bounds: RectBounds): SelectionRange {
    return {
      start: { ...bounds.topLeft },
      end: { ...bounds.bottomRight },
    };
  }

  private getGoToSpecialSearchRanges(sheetId: string): SelectionRange[] {
    const { selection } = this.context.getState();
    if (selection.ranges.length !== 1) {
      return selection.ranges.map((range) => ({
        start: { ...range.start },
        end: { ...range.end },
      }));
    }

    const selectedBounds = normalizeBounds(selection.ranges[0]);
    if (!isSingleCellBounds(selectedBounds)) {
      return [this.selectionRangeFromBounds(selectedBounds)];
    }

    const usedRange = this.context.engine.getUsedRange(sheetId);
    if (usedRange) {
      return [this.selectionRangeFromBounds(usedRange)];
    }

    return [{
      start: { ...selection.activeCell },
      end: { ...selection.activeCell },
    }];
  }

  private getGoToSpecialCellRanges(
    sheetId: string,
    kind: SpreadsheetSpecialCellKind,
    options?: SpreadsheetGoToSpecialOptions,
  ): SelectionRange[] {
    return coalesceSelectionRanges(this.getGoToSpecialSearchRanges(sheetId).flatMap((range) => (
      this.context.engine.findCellsByKind(sheetId, normalizeBounds(range), kind, options)
    )));
  }

  private getGoToSpecialVisibleCellRanges(sheetId: string): SelectionRange[] {
    return this.getGoToSpecialSearchRanges(sheetId).flatMap((range) => (
      this.context.engine.findVisibleCells(sheetId, normalizeBounds(range))
    ));
  }
}

export function createGoToSessionFacet(
  context: GoToSessionContext,
): SpreadsheetCallableGoToSessionApi {
  const facet = new GoToSessionFacet(context);
  const api: SpreadsheetGoToSessionApi = {
    defineNamedRange: (name) => facet.defineNamedRange(name),
    getRecentTargets: () => facet.getRecentTargets(),
    getDialogModel: () => facet.getDialogModel(),
    goTo: (input) => facet.goTo(input),
    goToSpecial: (kind, options) => facet.goToSpecial(kind, options),
    execute: (command) => facet.execute(command),
    dispatch: (command) => facet.dispatch(command),
    commitNameBoxValue: (value) => facet.commitNameBoxValue(value),
    executeNameBoxCommand: (command) => facet.executeNameBoxCommand(command),
    dispatchNameBoxCommand: (command) => facet.dispatchNameBoxCommand(command),
  };

  return Object.assign(
    ((input: string) => api.goTo(input)) as SpreadsheetCallableGoToSessionApi,
    api,
  );
}

export function isSpreadsheetGoToCommand(command: unknown): command is SpreadsheetGoToCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) {
    return false;
  }

  if (command.kind === "goTo") {
    return "target" in command && typeof command.target === "string";
  }
  if (command.kind === "goToSpecial") {
    return "specialKind" in command
      && isSpreadsheetGoToSpecialKind(command.specialKind)
      && (!("options" in command) || isSpreadsheetGoToSpecialOptions(command.options));
  }
  return false;
}

export function isSpreadsheetNameBoxCommand(
  command: unknown,
): command is SpreadsheetNameBoxCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) {
    return false;
  }

  return command.kind === "commitNameBoxValue"
    && "value" in command
    && typeof command.value === "string";
}

function isSpreadsheetGoToSpecialKind(value: unknown): value is SpreadsheetGoToSpecialKind {
  return value === "blanks"
    || value === "constants"
    || value === "currentRegion"
    || value === "dataValidation"
    || value === "errors"
    || value === "formulas"
    || value === "lastCell"
    || value === "visibleCellsOnly";
}

function isSpreadsheetGoToSpecialOptions(
  value: unknown,
): value is SpreadsheetGoToSpecialOptions | undefined {
  if (value === undefined) return true;
  if (!value || typeof value !== "object") return false;
  if (!("valueTypes" in value) || value.valueTypes === undefined) return true;
  return Array.isArray(value.valueTypes)
    && value.valueTypes.every(isSpreadsheetSpecialCellValueType);
}

function isSpreadsheetSpecialCellValueType(
  value: unknown,
): value is NonNullable<SpreadsheetGoToSpecialOptions["valueTypes"]>[number] {
  return value === "errors"
    || value === "logicals"
    || value === "numbers"
    || value === "text";
}

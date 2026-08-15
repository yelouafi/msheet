import { coordToLabel } from "@msheet/core/cell-address";
import type { CellCoord, SelectionRange } from "@msheet/core/types";
import { localizeFormulaInput } from "@msheet/formula-language";
import type { SpreadsheetEngine } from "@msheet/workbook";

export type SpreadsheetFormulaSuggestionFunction =
  | "sum"
  | "average"
  | "count"
  | "min"
  | "max";

export type SpreadsheetFormulaSuggestionDirection = "column" | "row";

export interface SpreadsheetFormulaSuggestionCommand {
  kind: "startFormulaSuggestion";
  function: SpreadsheetFormulaSuggestionFunction;
}

export interface SpreadsheetFormulaSuggestionReadModel {
  command: SpreadsheetFormulaSuggestionCommand;
  direction: SpreadsheetFormulaSuggestionDirection | null;
  enabled: boolean;
  formula: string;
  function: SpreadsheetFormulaSuggestionFunction;
  sourceRange: SelectionRange | null;
  target: CellCoord;
}

export interface SpreadsheetFormulaSuggestionsReadModel {
  options: readonly SpreadsheetFormulaSuggestionReadModel[];
  primary: SpreadsheetFormulaSuggestionReadModel;
}

export interface SpreadsheetFormulaSuggestionSessionApi {
  dispatch(command: unknown): boolean;
  execute(command: SpreadsheetFormulaSuggestionCommand): boolean;
  getReadModel(): SpreadsheetFormulaSuggestionsReadModel;
  getSuggestion(
    functionKind: SpreadsheetFormulaSuggestionFunction,
  ): SpreadsheetFormulaSuggestionReadModel;
}

interface FormulaSuggestionSessionState {
  activeSheetId: string;
  editingCell: CellCoord | null;
  selection: {
    activeCell: CellCoord;
  };
}

type FormulaSuggestionInference = ReturnType<typeof inferFormulaSuggestionRange>;

export interface FormulaSuggestionSessionContext {
  dismissClipboardOverlay(): void;
  engine: SpreadsheetEngine;
  getState(): FormulaSuggestionSessionState;
  startEditing(initialValue: string): void;
}

const FORMULA_SUGGESTION_FUNCTIONS = [
  "sum",
  "average",
  "count",
  "min",
  "max",
] as const satisfies readonly SpreadsheetFormulaSuggestionFunction[];

const CANONICAL_FUNCTION_NAMES: Record<SpreadsheetFormulaSuggestionFunction, string> = {
  sum: "SUM",
  average: "AVERAGE",
  count: "COUNT",
  min: "MIN",
  max: "MAX",
};

function isNumericCell(engine: SpreadsheetEngine, sheetId: string, coord: CellCoord): boolean {
  const value = engine.getCellData(sheetId, coord.row, coord.col)?.value;
  return typeof value === "object" && value !== null && "kind" in value && value.kind === "number";
}

function inferContiguousNumericRange(
  engine: SpreadsheetEngine,
  sheetId: string,
  target: CellCoord,
  direction: SpreadsheetFormulaSuggestionDirection,
): SelectionRange | null {
  const vertical = direction === "column";
  const adjacent = {
    row: target.row - (vertical ? 1 : 0),
    col: target.col - (vertical ? 0 : 1),
  };
  if (adjacent.row < 0 || adjacent.col < 0 || !isNumericCell(engine, sheetId, adjacent)) {
    return null;
  }

  const start = { ...adjacent };
  while (vertical ? start.row > 0 : start.col > 0) {
    const previous = {
      row: start.row - (vertical ? 1 : 0),
      col: start.col - (vertical ? 0 : 1),
    };
    if (!isNumericCell(engine, sheetId, previous)) break;
    start.row = previous.row;
    start.col = previous.col;
  }

  return {
    start,
    end: adjacent,
  };
}

function rangeLength(range: SelectionRange | null): number {
  if (!range) return 0;
  return Math.max(
    Math.abs(range.end.row - range.start.row),
    Math.abs(range.end.col - range.start.col),
  ) + 1;
}

/**
 * Chooses the longest immediately adjacent numeric run. Ties prefer the column
 * above the target, matching the familiar AutoSum direction without crossing
 * blanks, text, booleans, or errors.
 */
export function inferFormulaSuggestionRange(
  engine: SpreadsheetEngine,
  sheetId: string,
  target: CellCoord,
): {
  direction: SpreadsheetFormulaSuggestionDirection | null;
  range: SelectionRange | null;
} {
  const columnRange = inferContiguousNumericRange(engine, sheetId, target, "column");
  const rowRange = inferContiguousNumericRange(engine, sheetId, target, "row");
  const columnLength = rangeLength(columnRange);
  const rowLength = rangeLength(rowRange);

  if (columnLength === 0 && rowLength === 0) {
    return { direction: null, range: null };
  }
  if (columnLength >= rowLength) {
    return { direction: "column", range: columnRange };
  }
  return { direction: "row", range: rowRange };
}

function formatRange(range: SelectionRange): string {
  const start = coordToLabel(range.start);
  const end = coordToLabel(range.end);
  return start === end ? start : `${start}:${end}`;
}

export class FormulaSuggestionSessionFacet implements SpreadsheetFormulaSuggestionSessionApi {
  constructor(private readonly context: FormulaSuggestionSessionContext) {}

  dispatch(command: unknown): boolean {
    return isSpreadsheetFormulaSuggestionCommand(command)
      ? this.execute(command)
      : false;
  }

  execute(command: SpreadsheetFormulaSuggestionCommand): boolean {
    const suggestion = this.getSuggestion(command.function);
    if (!suggestion.enabled) return false;

    this.context.startEditing(suggestion.formula);
    this.context.dismissClipboardOverlay();
    return true;
  }

  getReadModel(): SpreadsheetFormulaSuggestionsReadModel {
    const state = this.context.getState();
    const target = { ...state.selection.activeCell };
    const inferred = inferFormulaSuggestionRange(
      this.context.engine,
      state.activeSheetId,
      target,
    );
    const options = FORMULA_SUGGESTION_FUNCTIONS.map((functionKind) =>
      this.createSuggestion(functionKind, state, target, inferred),
    );
    return {
      options,
      primary: options[0],
    };
  }

  getSuggestion(
    functionKind: SpreadsheetFormulaSuggestionFunction,
  ): SpreadsheetFormulaSuggestionReadModel {
    const state = this.context.getState();
    const target = { ...state.selection.activeCell };
    const inferred = inferFormulaSuggestionRange(
      this.context.engine,
      state.activeSheetId,
      target,
    );

    return this.createSuggestion(functionKind, state, target, inferred);
  }

  private createSuggestion(
    functionKind: SpreadsheetFormulaSuggestionFunction,
    state: FormulaSuggestionSessionState,
    target: CellCoord,
    inferred: FormulaSuggestionInference,
  ): SpreadsheetFormulaSuggestionReadModel {
    const reference = inferred.range ? formatRange(inferred.range) : "";
    const canonicalFormula = `=${CANONICAL_FUNCTION_NAMES[functionKind]}(${reference})`;
    const settings = this.context.engine.getSettings();
    const formula = localizeFormulaInput(canonicalFormula, {
      locale: this.context.engine.getLocale() ?? settings.locale,
      functionLanguage: settings.functionLanguage,
      decimalSeparator: settings.decimalSeparator,
      functionRegistry: this.context.engine.getFormulaFunctionRegistry(),
    });

    return {
      command: {
        kind: "startFormulaSuggestion",
        function: functionKind,
      },
      direction: inferred.direction,
      enabled: state.editingCell === null,
      formula,
      function: functionKind,
      sourceRange: inferred.range,
      target,
    };
  }
}

function isSpreadsheetFormulaSuggestionCommand(
  command: unknown,
): command is SpreadsheetFormulaSuggestionCommand {
  if (!command || typeof command !== "object") return false;
  if (!("kind" in command) || command.kind !== "startFormulaSuggestion") return false;
  if (!("function" in command) || typeof command.function !== "string") return false;
  return FORMULA_SUGGESTION_FUNCTIONS.includes(
    command.function as SpreadsheetFormulaSuggestionFunction,
  );
}

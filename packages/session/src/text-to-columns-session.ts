import { normalizeBounds } from "@msheet/core/bounds";
import { coordToLabel, labelToCoord } from "@msheet/core/cell-address";
import type {
  CellCoord,
  CellData,
  SelectionRange,
  SelectionState,
} from "@msheet/core/types";
import type {
  CellWrite,
  CellWriteResult,
  DataValidationWarning,
  SpreadsheetDocumentState,
  SpreadsheetEngine,
  WorkbookReadView,
} from "@msheet/workbook";

export type SpreadsheetTextToColumnsQuote = "double" | "single" | "none";

export interface SpreadsheetTextToColumnsDestinationInput {
  anchor: string;
  sheetId: string;
}

export interface SpreadsheetTextToColumnsDialogInput {
  allowOverwrite: boolean;
  delimiter: string;
  destination: SpreadsheetTextToColumnsDestinationInput;
  quote: SpreadsheetTextToColumnsQuote;
}

export interface SpreadsheetTextToColumnsCommand {
  kind: "textToColumns";
  allowOverwrite: boolean;
  delimiter: string;
  destination: {
    anchor: CellCoord;
    sheetId: string;
  };
  quote: SpreadsheetTextToColumnsQuote;
  source: {
    range: SelectionRange;
    sheetId: string;
  };
}

export type SpreadsheetTextToColumnsErrorCode =
  | "editing"
  | "invalidSelection"
  | "multipleColumns"
  | "sourceTooLarge"
  | "emptySource"
  | "invalidDelimiter"
  | "delimiterMatchesQuote"
  | "unterminatedQuote"
  | "invalidDestination"
  | "destinationTooLarge"
  | "mergedCells"
  | "spillChildDestination"
  | "overwriteRequired"
  | "writeRejected";

export interface SpreadsheetTextToColumnsDestinationSheetReadModel {
  id: string;
  name: string;
}

export interface SpreadsheetTextToColumnsPreviewReadModel {
  columnCount: number;
  columnsTruncated: boolean;
  rowCount: number;
  rows: readonly (readonly string[])[];
  rowsTruncated: boolean;
}

export interface SpreadsheetTextToColumnsDialogReadModel {
  canApply: boolean;
  command: SpreadsheetTextToColumnsCommand | null;
  destinationRange: SelectionRange | null;
  destinationRangeLabel: string;
  destinationSheets: readonly SpreadsheetTextToColumnsDestinationSheetReadModel[];
  errorCode: SpreadsheetTextToColumnsErrorCode | null;
  errorRowLabel: string | null;
  input: SpreadsheetTextToColumnsDialogInput;
  overwriteCount: number;
  overwriteFirstCellLabel: string | null;
  preview: SpreadsheetTextToColumnsPreviewReadModel;
  sourceRange: SelectionRange;
  sourceRangeLabel: string;
}

export interface SpreadsheetTextToColumnsReadModel {
  enabled: boolean;
  sourceRangeLabel: string;
}

export interface SpreadsheetTextToColumnsResult {
  changedCellCount: number;
  code?: SpreadsheetTextToColumnsErrorCode;
  destinationRange?: SelectionRange;
  ok: boolean;
  overwriteCount: number;
  writeResult?: CellWriteResult;
}

export interface SpreadsheetTextToColumnsParseOptions {
  delimiter: string;
  quote: SpreadsheetTextToColumnsQuote;
}

export type SpreadsheetTextToColumnsParseErrorCode =
  | "invalidDelimiter"
  | "delimiterMatchesQuote"
  | "unterminatedQuote";

export class SpreadsheetTextToColumnsParseError extends Error {
  constructor(
    readonly code: SpreadsheetTextToColumnsParseErrorCode,
    readonly offset: number,
  ) {
    super(code === "unterminatedQuote"
      ? "The source text contains an unterminated quoted field."
      : code === "delimiterMatchesQuote"
        ? "The delimiter and quote character must be different."
        : "The delimiter must contain exactly one character.");
    this.name = "SpreadsheetTextToColumnsParseError";
  }
}

export interface TextToColumnsSessionState {
  activeSheetId: string;
  editingCell: CellCoord | null;
  selection: SelectionState;
}

export interface TextToColumnsSessionStatePatch {
  activeSheetId?: string;
  editingCell?: CellCoord | null;
  editingSheetId?: string | null;
  editCursorPos?: number;
  editorSelectionEnd?: number;
  editorSelectionStart?: number;
  editValue?: string;
  selection?: SelectionState;
}

export interface TextToColumnsSessionContext {
  buildSelectionState(anchor: CellCoord, extent: CellCoord, sheetId: string): SelectionState;
  dismissClipboardOverlay(): void;
  engine: SpreadsheetEngine;
  getDocumentState(): WorkbookReadView<SpreadsheetDocumentState>;
  getState(): TextToColumnsSessionState;
  resetEditingState(sheetId: string): TextToColumnsSessionStatePatch;
  setDataValidationFeedback(warning: DataValidationWarning | null): void;
  setSelectionFocus(coord: CellCoord, sheetId: string): void;
  setState(partial: TextToColumnsSessionStatePatch): void;
  withDocumentHistoryResult<T>(
    action: () => T,
    shouldRecord?: (result: T) => boolean,
  ): T;
}

export interface SpreadsheetTextToColumnsSessionApi {
  createCommand(input: SpreadsheetTextToColumnsDialogInput): SpreadsheetTextToColumnsCommand | null;
  dispatch(command: unknown): SpreadsheetTextToColumnsResult;
  execute(command: SpreadsheetTextToColumnsCommand): SpreadsheetTextToColumnsResult;
  getReadModel(): SpreadsheetTextToColumnsReadModel;
  getDialogReadModel(
    input?: Partial<SpreadsheetTextToColumnsDialogInput>,
  ): SpreadsheetTextToColumnsDialogReadModel;
}

const DEFAULT_QUOTE: SpreadsheetTextToColumnsQuote = "double";
const DEFAULT_DELIMITER = ",";
const MAX_SOURCE_ROWS = 10_000;
const MAX_OUTPUT_CELLS = 100_000;
const MAX_WORKSHEET_ROWS = 1_048_576;
const MAX_WORKSHEET_COLS = 16_384;
const PREVIEW_ROW_LIMIT = 8;
const PREVIEW_COLUMN_LIMIT = 12;

interface ParsedSource {
  columnCount: number;
  rows: string[][];
}

interface TextToColumnsPlan {
  command: SpreadsheetTextToColumnsCommand;
  destinationRange: SelectionRange;
  errorCode: SpreadsheetTextToColumnsErrorCode | null;
  errorRowLabel: string | null;
  overwriteCount: number;
  overwriteFirstCellLabel: string | null;
  parsed: ParsedSource;
}

interface TextToColumnsCommitResult {
  changedCellCount: number;
  expanded: boolean;
  writeResult: CellWriteResult;
}

function quoteCharacter(quote: SpreadsheetTextToColumnsQuote): string | null {
  return quote === "double" ? "\"" : quote === "single" ? "'" : null;
}

function isSingleCharacter(value: string): boolean {
  return Array.from(value).length === 1;
}

/** Splits one cell into columns while honoring the selected text qualifier. */
export function parseTextToColumnsRow(
  text: string,
  options: SpreadsheetTextToColumnsParseOptions,
): string[] {
  if (!isSingleCharacter(options.delimiter)) {
    throw new SpreadsheetTextToColumnsParseError("invalidDelimiter", 0);
  }
  const quote = quoteCharacter(options.quote);
  if (quote === options.delimiter) {
    throw new SpreadsheetTextToColumnsParseError("delimiterMatchesQuote", 0);
  }

  const fields: string[] = [];
  let field = "";
  let quoteState: "none" | "open" | "closed" = "none";
  let index = 0;

  const pushField = () => {
    fields.push(field);
    field = "";
    quoteState = "none";
  };

  while (index < text.length) {
    if (quote && text.startsWith(quote, index)) {
      if (quoteState === "open") {
        if (text.startsWith(quote, index + quote.length)) {
          field += quote;
          index += quote.length * 2;
          continue;
        }
        quoteState = "closed";
      } else if (quoteState === "none" && field.length === 0) {
        quoteState = "open";
      } else {
        field += quote;
      }
      index += quote.length;
      continue;
    }

    if (text.startsWith(options.delimiter, index) && quoteState !== "open") {
      pushField();
      index += options.delimiter.length;
      continue;
    }

    field += text[index];
    index += 1;
  }

  if (quoteState === "open") {
    throw new SpreadsheetTextToColumnsParseError("unterminatedQuote", text.length);
  }
  pushField();
  return fields;
}

function formatRangeLabel(range: SelectionRange): string {
  const bounds = normalizeBounds(range);
  const start = coordToLabel(bounds.topLeft);
  const end = coordToLabel(bounds.bottomRight);
  return start === end ? start : `${start}:${end}`;
}

function getSourceRange(state: TextToColumnsSessionState): SelectionRange {
  return state.selection.ranges[0] ?? {
    start: { ...state.selection.activeCell },
    end: { ...state.selection.activeCell },
  };
}

function normalizeDestinationAnchor(value: string): CellCoord | null {
  const coord = labelToCoord(value.trim().replace(/\$/g, ""));
  if (!coord || coord.row < 0 || coord.col < 0) return null;
  return coord;
}

function normalizeDialogInput(
  state: TextToColumnsSessionState,
  input: Partial<SpreadsheetTextToColumnsDialogInput> | undefined,
): SpreadsheetTextToColumnsDialogInput {
  const sourceRange = normalizeBounds(getSourceRange(state));
  const destination = input?.destination;
  return {
    allowOverwrite: input?.allowOverwrite ?? false,
    delimiter: input?.delimiter ?? DEFAULT_DELIMITER,
    destination: {
      anchor: destination?.anchor ?? coordToLabel(sourceRange.topLeft),
      sheetId: destination?.sheetId ?? state.activeSheetId,
    },
    quote: input?.quote ?? DEFAULT_QUOTE,
  };
}

function getCellText(cell: WorkbookReadView<CellData> | undefined): string {
  if (!cell) return "";
  if (
    typeof cell.value === "string"
    || typeof cell.value === "number"
    || typeof cell.value === "boolean"
  ) {
    return String(cell.value);
  }
  return cell.input;
}

function hasCellContent(cell: WorkbookReadView<CellData> | undefined): boolean {
  return Boolean(cell && (cell.input !== "" || cell.value !== null));
}

function coordInRange(coord: CellCoord, range: SelectionRange): boolean {
  const bounds = normalizeBounds(range);
  return coord.row >= bounds.topLeft.row
    && coord.row <= bounds.bottomRight.row
    && coord.col >= bounds.topLeft.col
    && coord.col <= bounds.bottomRight.col;
}

function emptyPreview(): SpreadsheetTextToColumnsPreviewReadModel {
  return {
    columnCount: 0,
    columnsTruncated: false,
    rowCount: 0,
    rows: [],
    rowsTruncated: false,
  };
}

function createPreview(parsed: ParsedSource): SpreadsheetTextToColumnsPreviewReadModel {
  return {
    columnCount: parsed.columnCount,
    columnsTruncated: parsed.columnCount > PREVIEW_COLUMN_LIMIT,
    rowCount: parsed.rows.length,
    rows: parsed.rows.slice(0, PREVIEW_ROW_LIMIT).map((row) => (
      row.slice(0, PREVIEW_COLUMN_LIMIT)
    )),
    rowsTruncated: parsed.rows.length > PREVIEW_ROW_LIMIT,
  };
}

function cloneRange(range: SelectionRange): SelectionRange {
  return {
    start: { ...range.start },
    end: { ...range.end },
  };
}

function isSuccessfulCommit(result: TextToColumnsCommitResult): boolean {
  return result.writeResult.ok && (result.changedCellCount > 0 || result.expanded);
}

export class TextToColumnsSessionFacet implements SpreadsheetTextToColumnsSessionApi {
  constructor(private readonly context: TextToColumnsSessionContext) {}

  getReadModel(): SpreadsheetTextToColumnsReadModel {
    const sourceRange = getSourceRange(this.context.getState());
    return {
      enabled: this.getSourceError() === null,
      sourceRangeLabel: formatRangeLabel(sourceRange),
    };
  }

  getDialogReadModel(
    partialInput?: Partial<SpreadsheetTextToColumnsDialogInput>,
  ): SpreadsheetTextToColumnsDialogReadModel {
    const state = this.context.getState();
    const input = normalizeDialogInput(state, partialInput);
    const sourceRange = cloneRange(getSourceRange(state));
    const sourceRangeLabel = formatRangeLabel(sourceRange);
    const destinationSheets = this.context.getDocumentState().sheetOrder.flatMap((sheetId) => {
      const sheet = this.context.getDocumentState().sheets[sheetId];
      return sheet && sheet.visibility !== "hidden"
        ? [{ id: sheetId, name: sheet.name }]
        : [];
    });
    const command = this.createCommand(input);
    if (!command) {
      return {
        canApply: false,
        command: null,
        destinationRange: null,
        destinationRangeLabel: "",
        destinationSheets,
        errorCode: this.getPreCommandError(input),
        errorRowLabel: null,
        input,
        overwriteCount: 0,
        overwriteFirstCellLabel: null,
        preview: emptyPreview(),
        sourceRange,
        sourceRangeLabel,
      };
    }

    const plan = this.createPlan(command);
    const destinationSheet = this.context.getDocumentState().sheets[command.destination.sheetId];
    const destinationRangeLabel = plan.destinationRange
      ? `${destinationSheet?.name ?? command.destination.sheetId}!${formatRangeLabel(plan.destinationRange)}`
      : "";
    return {
      canApply: plan.errorCode === null,
      command,
      destinationRange: cloneRange(plan.destinationRange),
      destinationRangeLabel,
      destinationSheets,
      errorCode: plan.errorCode,
      errorRowLabel: plan.errorRowLabel,
      input,
      overwriteCount: plan.overwriteCount,
      overwriteFirstCellLabel: plan.overwriteFirstCellLabel,
      preview: createPreview(plan.parsed),
      sourceRange,
      sourceRangeLabel,
    };
  }

  createCommand(input: SpreadsheetTextToColumnsDialogInput): SpreadsheetTextToColumnsCommand | null {
    const state = this.context.getState();
    if (this.getPreCommandError(input)) return null;
    const anchor = normalizeDestinationAnchor(input.destination.anchor);
    if (!anchor) return null;
    return {
      kind: "textToColumns",
      allowOverwrite: input.allowOverwrite,
      delimiter: input.delimiter,
      destination: {
        anchor,
        sheetId: input.destination.sheetId,
      },
      quote: input.quote,
      source: {
        range: cloneRange(getSourceRange(state)),
        sheetId: state.activeSheetId,
      },
    };
  }

  dispatch(command: unknown): SpreadsheetTextToColumnsResult {
    if (!isSpreadsheetTextToColumnsCommand(command)) {
      return { changedCellCount: 0, code: "invalidSelection", ok: false, overwriteCount: 0 };
    }
    return this.execute(command);
  }

  execute(command: SpreadsheetTextToColumnsCommand): SpreadsheetTextToColumnsResult {
    const plan = this.createPlan(command);
    if (plan.errorCode) {
      return {
        changedCellCount: 0,
        code: plan.errorCode,
        destinationRange: cloneRange(plan.destinationRange),
        ok: false,
        overwriteCount: plan.overwriteCount,
      };
    }

    const writes = this.createWrites(plan);
    const requiredRows = plan.destinationRange.end.row + 1;
    const requiredCols = plan.destinationRange.end.col + 1;
    const commit = this.context.withDocumentHistoryResult<TextToColumnsCommitResult>(() => {
      const writeResult = writes.length > 0
        ? this.context.engine.writeCells(writes, { formulaPlan: "rebuild" })
        : { ok: true } as const;
      if (!writeResult.ok) {
        return { changedCellCount: 0, expanded: false, writeResult };
      }
      const expanded = this.context.engine.ensureSheetGridSize(
        command.destination.sheetId,
        requiredRows,
        requiredCols,
      );
      return { changedCellCount: writes.length, expanded, writeResult };
    }, isSuccessfulCommit);

    if (!commit.writeResult.ok) {
      this.context.setDataValidationFeedback(null);
      return {
        changedCellCount: 0,
        code: "writeRejected",
        destinationRange: cloneRange(plan.destinationRange),
        ok: false,
        overwriteCount: plan.overwriteCount,
        writeResult: commit.writeResult,
      };
    }

    this.context.setDataValidationFeedback(commit.writeResult.warnings?.[0] ?? null);
    this.context.setSelectionFocus(plan.destinationRange.start, command.destination.sheetId);
    this.context.setState({
      activeSheetId: command.destination.sheetId,
      selection: this.context.buildSelectionState(
        plan.destinationRange.start,
        plan.destinationRange.end,
        command.destination.sheetId,
      ),
      ...this.context.resetEditingState(command.destination.sheetId),
    });
    this.context.dismissClipboardOverlay();
    return {
      changedCellCount: commit.changedCellCount,
      destinationRange: cloneRange(plan.destinationRange),
      ok: true,
      overwriteCount: plan.overwriteCount,
      writeResult: commit.writeResult,
    };
  }

  private getPreCommandError(
    input: SpreadsheetTextToColumnsDialogInput,
  ): SpreadsheetTextToColumnsErrorCode | null {
    const sourceError = this.getSourceError();
    if (sourceError) return sourceError;
    if (!isSingleCharacter(input.delimiter)) return "invalidDelimiter";
    if (quoteCharacter(input.quote) === input.delimiter) return "delimiterMatchesQuote";
    const destinationSheet = this.context.getDocumentState().sheets[input.destination.sheetId];
    if (!destinationSheet || destinationSheet.visibility === "hidden") {
      return "invalidDestination";
    }
    if (!normalizeDestinationAnchor(input.destination.anchor)) return "invalidDestination";
    return null;
  }

  private getSourceError(): SpreadsheetTextToColumnsErrorCode | null {
    const state = this.context.getState();
    if (state.editingCell) return "editing";
    if (state.selection.ranges.length !== 1) return "invalidSelection";
    const sourceBounds = normalizeBounds(getSourceRange(state));
    if (sourceBounds.topLeft.col !== sourceBounds.bottomRight.col) return "multipleColumns";
    if (sourceBounds.bottomRight.row - sourceBounds.topLeft.row + 1 > MAX_SOURCE_ROWS) {
      return "sourceTooLarge";
    }
    if (this.context.engine.hasMergeInRange(state.activeSheetId, sourceBounds)) {
      return "mergedCells";
    }
    for (let row = sourceBounds.topLeft.row; row <= sourceBounds.bottomRight.row; row += 1) {
      if (hasCellContent(this.context.engine.getCellData(
        state.activeSheetId,
        row,
        sourceBounds.topLeft.col,
      ))) {
        return null;
      }
    }
    return "emptySource";
  }

  private createPlan(command: SpreadsheetTextToColumnsCommand): TextToColumnsPlan {
    const fallbackDestinationRange: SelectionRange = {
      start: { ...command.destination.anchor },
      end: { ...command.destination.anchor },
    };
    const fail = (
      errorCode: SpreadsheetTextToColumnsErrorCode,
      parsed: ParsedSource = { columnCount: 0, rows: [] },
      errorRowLabel: string | null = null,
    ): TextToColumnsPlan => ({
      command,
      destinationRange: fallbackDestinationRange,
      errorCode,
      errorRowLabel,
      overwriteCount: 0,
      overwriteFirstCellLabel: null,
      parsed,
    });
    const document = this.context.getDocumentState();
    const sourceSheet = document.sheets[command.source.sheetId];
    const destinationSheet = document.sheets[command.destination.sheetId];
    if (!sourceSheet || !destinationSheet || destinationSheet.visibility === "hidden") {
      return fail("invalidDestination");
    }
    const sourceBounds = normalizeBounds(command.source.range);
    if (sourceBounds.topLeft.col !== sourceBounds.bottomRight.col) {
      return fail("multipleColumns");
    }
    const rowCount = sourceBounds.bottomRight.row - sourceBounds.topLeft.row + 1;
    if (rowCount < 1 || rowCount > MAX_SOURCE_ROWS) return fail("sourceTooLarge");
    if (!isSingleCharacter(command.delimiter)) return fail("invalidDelimiter");
    if (quoteCharacter(command.quote) === command.delimiter) {
      return fail("delimiterMatchesQuote");
    }
    if (this.context.engine.hasMergeInRange(command.source.sheetId, sourceBounds)) {
      return fail("mergedCells");
    }

    const parsed: ParsedSource = { columnCount: 0, rows: [] };
    let hasSourceContent = false;
    for (let row = sourceBounds.topLeft.row; row <= sourceBounds.bottomRight.row; row += 1) {
      const sourceCell = this.context.engine.getCellData(
        command.source.sheetId,
        row,
        sourceBounds.topLeft.col,
      );
      hasSourceContent ||= hasCellContent(sourceCell);
      try {
        const fields = parseTextToColumnsRow(getCellText(sourceCell), command);
        parsed.rows.push(fields);
        parsed.columnCount = Math.max(parsed.columnCount, fields.length);
        if (rowCount * parsed.columnCount > MAX_OUTPUT_CELLS) {
          return {
            ...fail("destinationTooLarge", parsed),
            destinationRange: {
              start: { ...command.destination.anchor },
              end: {
                row: command.destination.anchor.row + rowCount - 1,
                col: command.destination.anchor.col + parsed.columnCount - 1,
              },
            },
          };
        }
      } catch (error) {
        if (error instanceof SpreadsheetTextToColumnsParseError) {
          return fail(error.code, parsed, coordToLabel({ row, col: sourceBounds.topLeft.col }));
        }
        throw error;
      }
    }
    if (!hasSourceContent) return fail("emptySource", parsed);

    const destinationEnd = {
      row: command.destination.anchor.row + parsed.rows.length - 1,
      col: command.destination.anchor.col + parsed.columnCount - 1,
    };
    const destinationRange: SelectionRange = {
      start: { ...command.destination.anchor },
      end: destinationEnd,
    };
    if (
      command.destination.anchor.row < 0
      || command.destination.anchor.col < 0
      || destinationEnd.row >= MAX_WORKSHEET_ROWS
      || destinationEnd.col >= MAX_WORKSHEET_COLS
      || parsed.rows.length * parsed.columnCount > MAX_OUTPUT_CELLS
    ) {
      return { ...fail("destinationTooLarge", parsed), destinationRange };
    }
    if (this.context.engine.hasMergeInRange(
      command.destination.sheetId,
      normalizeBounds(destinationRange),
    )) {
      return { ...fail("mergedCells", parsed), destinationRange };
    }

    let overwriteCount = 0;
    let overwriteFirstCellLabel: string | null = null;
    let hasBlankSpillChild = false;
    for (let rowOffset = 0; rowOffset < parsed.rows.length; rowOffset += 1) {
      for (let colOffset = 0; colOffset < parsed.columnCount; colOffset += 1) {
        const coord = {
          row: command.destination.anchor.row + rowOffset,
          col: command.destination.anchor.col + colOffset,
        };
        const existing = this.context.engine.getCellData(
          command.destination.sheetId,
          coord.row,
          coord.col,
        );
        const input = parsed.rows[rowOffset]?.[colOffset] ?? "";
        hasBlankSpillChild ||= input === "" && existing?.spill?.kind === "child";
        const isSourceCell = command.source.sheetId === command.destination.sheetId
          && coordInRange(coord, command.source.range);
        if (isSourceCell || !hasCellContent(existing)) {
          continue;
        }
        overwriteCount += 1;
        overwriteFirstCellLabel ??= coordToLabel(coord);
      }
    }
    return {
      command,
      destinationRange,
      errorCode: hasBlankSpillChild
        ? "spillChildDestination"
        : overwriteCount > 0 && !command.allowOverwrite
          ? "overwriteRequired"
          : null,
      errorRowLabel: null,
      overwriteCount,
      overwriteFirstCellLabel,
      parsed,
    };
  }

  private createWrites(plan: TextToColumnsPlan): CellWrite[] {
    const writes: CellWrite[] = [];
    const { command, parsed } = plan;
    for (let rowOffset = 0; rowOffset < parsed.rows.length; rowOffset += 1) {
      const fields = parsed.rows[rowOffset] ?? [];
      for (let colOffset = 0; colOffset < parsed.columnCount; colOffset += 1) {
        const row = command.destination.anchor.row + rowOffset;
        const col = command.destination.anchor.col + colOffset;
        const input = fields[colOffset] ?? "";
        const existing = this.context.engine.getCellData(command.destination.sheetId, row, col);
        const hasEquivalentInput = (existing?.input ?? "") === input;
        const isGenerated = hasEquivalentInput && existing
          ? Boolean(this.context.engine.getPivotGeneratedCell(
              command.destination.sheetId,
              row,
              col,
            ))
          : false;
        if (isEquivalentOrdinaryCell(existing, input, isGenerated)) continue;
        const base = { sheetId: command.destination.sheetId, row, col };
        if (input === "") {
          writes.push({ ...base, kind: "clear-input" });
          continue;
        }
        writes.push({
          ...base,
          kind: "input",
          input,
          ...(existing?.format ? { format: existing.format } : {}),
        });
      }
    }
    return writes;
  }
}

function isEquivalentOrdinaryCell(
  cell: WorkbookReadView<CellData> | undefined,
  input: string,
  isGenerated: boolean,
): boolean {
  if (!cell) return input === "";
  if (isGenerated || cell.spill !== undefined || cell.input !== input) {
    return false;
  }
  return input !== "" || cell.value === null;
}

function isCellCoord(value: unknown): value is CellCoord {
  return Boolean(
    value
    && typeof value === "object"
    && "row" in value
    && typeof value.row === "number"
    && Number.isSafeInteger(value.row)
    && "col" in value
    && typeof value.col === "number"
    && Number.isSafeInteger(value.col),
  );
}

function isRange(value: unknown): value is SelectionRange {
  return Boolean(
    value
    && typeof value === "object"
    && "start" in value
    && isCellCoord(value.start)
    && "end" in value
    && isCellCoord(value.end),
  );
}

function isSpreadsheetTextToColumnsCommand(
  command: unknown,
): command is SpreadsheetTextToColumnsCommand {
  return Boolean(
    command
    && typeof command === "object"
    && "kind" in command
    && command.kind === "textToColumns"
    && "allowOverwrite" in command
    && typeof command.allowOverwrite === "boolean"
    && "delimiter" in command
    && typeof command.delimiter === "string"
    && "quote" in command
    && (command.quote === "double" || command.quote === "single" || command.quote === "none")
    && "destination" in command
    && command.destination
    && typeof command.destination === "object"
    && "sheetId" in command.destination
    && typeof command.destination.sheetId === "string"
    && "anchor" in command.destination
    && isCellCoord(command.destination.anchor)
    && "source" in command
    && command.source
    && typeof command.source === "object"
    && "sheetId" in command.source
    && typeof command.source.sheetId === "string"
    && "range" in command.source
    && isRange(command.source.range),
  );
}

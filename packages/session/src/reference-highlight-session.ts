import type { SelectionRange } from "@msheet/core/types";
import type { FormulaRef } from "@msheet/formula-language";

export type SpreadsheetReferenceHighlightLineStyle = "dashed" | "solid";
export type SpreadsheetReferenceHighlight = FormulaRef & {
  lineStyle?: SpreadsheetReferenceHighlightLineStyle;
  suppressSelectionOverlay?: boolean;
};

export interface SpreadsheetChartSourceHighlightRange {
  color?: string;
  range: SelectionRange;
  sheetId: string;
}

export type SpreadsheetReferenceHighlightSource =
  | {
      kind: "conditionalFormat";
      target: "applyRange";
      ranges: SelectionRange[] | null;
    }
  | {
      kind: "conditionalFormat";
      target: "formulaInput";
      input: string;
    }
  | {
      kind: "chartSource";
      lineStyle?: SpreadsheetReferenceHighlightLineStyle;
      ranges: SpreadsheetChartSourceHighlightRange[];
      suppressSelectionOverlay?: boolean;
    };

export type SpreadsheetReferenceHighlightCommand =
  | {
      kind: "setReferenceHighlightSource";
      source: SpreadsheetReferenceHighlightSource;
    }
  | {
      kind: "clearReferenceHighlightSource";
      sourceKind?: SpreadsheetReferenceHighlightSource["kind"];
    };

export interface ReferenceHighlightSessionContext {
  getChartSourceHighlightRefs(ranges: readonly SpreadsheetChartSourceHighlightRange[]): FormulaRef[];
  getConditionalFormatRangeHighlightRefs(ranges: SelectionRange[] | null): SpreadsheetReferenceHighlight[];
  getConditionalFormulaHighlightRefs(input: string): SpreadsheetReferenceHighlight[];
  getFormulaRefs(): SpreadsheetReferenceHighlight[];
  notify(): void;
}

export interface SpreadsheetReferenceHighlightSessionApi {
  setSource(source: SpreadsheetReferenceHighlightSource): void;
  clearSource(kind?: SpreadsheetReferenceHighlightSource["kind"]): void;
  execute(command: SpreadsheetReferenceHighlightCommand): boolean;
  dispatch(command: unknown): boolean;
  getActiveHighlights(): SpreadsheetReferenceHighlight[];
}

export class ReferenceHighlightSessionFacet implements SpreadsheetReferenceHighlightSessionApi {
  private source: SpreadsheetReferenceHighlightSource | null = null;

  constructor(private readonly context: ReferenceHighlightSessionContext) {}

  setSource(source: SpreadsheetReferenceHighlightSource): void {
    this.source = cloneReferenceHighlightSource(source);
    this.context.notify();
  }

  clearSource(kind?: SpreadsheetReferenceHighlightSource["kind"]): void {
    if (kind !== undefined && this.source?.kind !== kind) return;
    if (!this.source) return;
    this.source = null;
    this.context.notify();
  }

  execute(command: SpreadsheetReferenceHighlightCommand): boolean {
    switch (command.kind) {
      case "setReferenceHighlightSource":
        this.setSource(command.source);
        return true;
      case "clearReferenceHighlightSource":
        this.clearSource(command.sourceKind);
        return true;
    }
  }

  dispatch(command: unknown): boolean {
    if (!isSpreadsheetReferenceHighlightCommand(command)) return false;
    return this.execute(command);
  }

  getActiveHighlights(): SpreadsheetReferenceHighlight[] {
    const formulaRefs = this.context.getFormulaRefs();
    if (formulaRefs.length > 0) return formulaRefs;
    if (!this.source) return [];

    if (this.source.kind === "chartSource") {
      const lineStyle = this.source.lineStyle ?? "dashed";
      return this.context.getChartSourceHighlightRefs(this.source.ranges)
        .map((ref) => ({
          ...ref,
          lineStyle,
          suppressSelectionOverlay: this.source?.kind === "chartSource"
            ? this.source.suppressSelectionOverlay
            : undefined,
        }));
    }

    if (this.source.target === "applyRange") {
      return this.context.getConditionalFormatRangeHighlightRefs(this.source.ranges);
    }

    return this.context.getConditionalFormulaHighlightRefs(this.source.input);
  }
}

export function isSpreadsheetReferenceHighlightCommand(
  command: unknown,
): command is SpreadsheetReferenceHighlightCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) {
    return false;
  }

  if (command.kind === "setReferenceHighlightSource" && "source" in command) {
    return isSpreadsheetReferenceHighlightSource(command.source);
  }
  if (command.kind === "clearReferenceHighlightSource") {
    return !("sourceKind" in command)
      || command.sourceKind === undefined
      || command.sourceKind === "conditionalFormat"
      || command.sourceKind === "chartSource";
  }

  return false;
}

function isSpreadsheetReferenceHighlightSource(
  source: unknown,
): source is SpreadsheetReferenceHighlightSource {
  if (!source || typeof source !== "object" || !("kind" in source)) {
    return false;
  }
  if (source.kind === "chartSource") {
    return "ranges" in source
      && Array.isArray(source.ranges)
      && source.ranges.every(isChartSourceHighlightRange)
      && (
        !("lineStyle" in source)
        || source.lineStyle === undefined
        || source.lineStyle === "dashed"
        || source.lineStyle === "solid"
      )
      && (
        !("suppressSelectionOverlay" in source)
        || source.suppressSelectionOverlay === undefined
        || typeof source.suppressSelectionOverlay === "boolean"
      );
  }
  if (source.kind !== "conditionalFormat" || !("target" in source)) return false;

  if (source.target === "applyRange" && "ranges" in source) {
    return source.ranges === null
      || (
        Array.isArray(source.ranges)
        && source.ranges.every(isSelectionRange)
      );
  }
  if (source.target === "formulaInput" && "input" in source) {
    return typeof source.input === "string";
  }

  return false;
}

function isChartSourceHighlightRange(
  value: unknown,
): value is SpreadsheetChartSourceHighlightRange {
  return !!value
    && typeof value === "object"
    && "sheetId" in value
    && typeof value.sheetId === "string"
    && "range" in value
    && isSelectionRange(value.range)
    && (
      !("color" in value)
      || value.color === undefined
      || typeof value.color === "string"
    );
}

function isSelectionRange(value: unknown): value is SelectionRange {
  return !!value
    && typeof value === "object"
    && "start" in value
    && "end" in value
    && isCellCoord(value.start)
    && isCellCoord(value.end);
}

function isCellCoord(value: unknown): value is SelectionRange["start"] {
  return !!value
    && typeof value === "object"
    && "row" in value
    && "col" in value
    && typeof value.row === "number"
    && Number.isFinite(value.row)
    && typeof value.col === "number"
    && Number.isFinite(value.col);
}

function cloneReferenceHighlightSource(
  source: SpreadsheetReferenceHighlightSource,
): SpreadsheetReferenceHighlightSource {
  if (source.kind === "chartSource") {
    return {
      kind: source.kind,
      lineStyle: source.lineStyle,
      suppressSelectionOverlay: source.suppressSelectionOverlay,
      ranges: source.ranges.map((entry) => ({
        color: entry.color,
        sheetId: entry.sheetId,
        range: {
          start: { ...entry.range.start },
          end: { ...entry.range.end },
        },
      })),
    };
  }

  if (source.target === "formulaInput") {
    return {
      kind: source.kind,
      target: source.target,
      input: source.input,
    };
  }

  return {
    kind: source.kind,
    target: source.target,
    ranges: source.ranges?.map((range) => ({
      start: { ...range.start },
      end: { ...range.end },
    })) ?? null,
  };
}

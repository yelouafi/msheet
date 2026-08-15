import type {
  PrintMargins,
  PrintPaperSize,
  PrintScaling,
  SelectionRange,
  WorksheetHeaderFooter,
  WorksheetHeaderFooterField,
  WorksheetHeaderFooterSections,
  WorksheetPrintSettings,
  WorksheetPrintTitleRange,
} from "@msheet/core/types";

const MIN_PAPER_MM = 25;
const MAX_PAPER_MM = 2_000;
const MAX_MARGIN_MM = 250;
const MAX_HEADER_FOOTER_TEXT_LENGTH = 500;

export const DEFAULT_WORKSHEET_PRINT_SETTINGS: WorksheetPrintSettings = Object.freeze({
  orientation: "portrait",
  paperSize: Object.freeze({ kind: "preset", id: "a4" }),
  margins: Object.freeze({ kind: "preset", id: "normal" }),
  scaling: Object.freeze({ kind: "actual" }),
  printGridlines: false,
  printHeadings: false,
});

function clampFinite(value: number, minimum: number, maximum: number): number {
  if (!Number.isFinite(value)) return minimum;
  return Math.min(maximum, Math.max(minimum, value));
}

function normalizePaperSize(paperSize: PrintPaperSize | undefined): PrintPaperSize {
  if (!paperSize || paperSize.kind === "preset") {
    return {
      kind: "preset",
      id: paperSize?.id ?? "a4",
    };
  }
  return {
    kind: "custom",
    widthMm: clampFinite(paperSize.widthMm, MIN_PAPER_MM, MAX_PAPER_MM),
    heightMm: clampFinite(paperSize.heightMm, MIN_PAPER_MM, MAX_PAPER_MM),
  };
}

function normalizeMargins(margins: PrintMargins | undefined): PrintMargins {
  if (!margins || margins.kind === "preset") {
    return {
      kind: "preset",
      id: margins?.id ?? "normal",
    };
  }
  return {
    kind: "custom",
    topMm: clampFinite(margins.topMm, 0, MAX_MARGIN_MM),
    rightMm: clampFinite(margins.rightMm, 0, MAX_MARGIN_MM),
    bottomMm: clampFinite(margins.bottomMm, 0, MAX_MARGIN_MM),
    leftMm: clampFinite(margins.leftMm, 0, MAX_MARGIN_MM),
  };
}

function normalizeScaling(scaling: PrintScaling | undefined): PrintScaling {
  if (!scaling) return { kind: "actual" };
  if (scaling.kind !== "percentage") return { kind: scaling.kind };
  return {
    kind: "percentage",
    percentage: Math.round(clampFinite(scaling.percentage, 10, 400)),
  };
}

function normalizePrintAreaCoord(
  value: number,
  limit: number | undefined,
): number | null {
  if (!Number.isFinite(value)) return null;
  const normalized = Math.max(0, Math.floor(value));
  return limit === undefined
    ? normalized
    : Math.min(normalized, Math.max(0, limit - 1));
}

function normalizePrintArea(
  printArea: SelectionRange[] | undefined,
  limits: { rows?: number; cols?: number },
): SelectionRange[] | undefined {
  if (!Array.isArray(printArea)) return undefined;

  const normalized: SelectionRange[] = [];
  const seen = new Set<string>();
  for (const range of printArea) {
    const startRow = normalizePrintAreaCoord(range?.start?.row, limits.rows);
    const startCol = normalizePrintAreaCoord(range?.start?.col, limits.cols);
    const endRow = normalizePrintAreaCoord(range?.end?.row, limits.rows);
    const endCol = normalizePrintAreaCoord(range?.end?.col, limits.cols);
    if (startRow === null || startCol === null || endRow === null || endCol === null) {
      continue;
    }
    const next = {
      start: {
        row: Math.min(startRow, endRow),
        col: Math.min(startCol, endCol),
      },
      end: {
        row: Math.max(startRow, endRow),
        col: Math.max(startCol, endCol),
      },
    };
    const key = `${next.start.row},${next.start.col}:${next.end.row},${next.end.col}`;
    if (seen.has(key)) continue;
    seen.add(key);
    normalized.push(next);
  }

  return normalized.length > 0 ? normalized : undefined;
}

function normalizeManualPageBreaks(
  breaks: number[] | undefined,
  limit: number | undefined,
): number[] | undefined {
  if (!Array.isArray(breaks)) return undefined;
  const normalized = new Set<number>();
  for (const value of breaks) {
    if (!Number.isFinite(value)) continue;
    const index = Math.floor(value);
    if (index <= 0 || (limit !== undefined && index >= limit)) continue;
    normalized.add(index);
  }
  const sorted = [...normalized].sort((left, right) => left - right);
  return sorted.length > 0 ? sorted : undefined;
}

function normalizePrintTitleRange(
  range: WorksheetPrintTitleRange | undefined,
  limit: number | undefined,
): WorksheetPrintTitleRange | undefined {
  if (!range) return undefined;
  const start = normalizePrintAreaCoord(range.start, limit);
  const end = normalizePrintAreaCoord(range.end, limit);
  if (start === null || end === null) return undefined;
  return {
    start: Math.min(start, end),
    end: Math.max(start, end),
  };
}

function normalizeHeaderFooterField(
  field: WorksheetHeaderFooterField | undefined,
): WorksheetHeaderFooterField | undefined {
  if (!field || typeof field !== "object") return undefined;
  switch (field.kind) {
    case "text":
      return {
        kind: "text",
        text: typeof field.text === "string"
          ? field.text.slice(0, MAX_HEADER_FOOTER_TEXT_LENGTH)
          : "",
      };
    case "page-number":
    case "page-count":
    case "workbook-name":
    case "sheet-name":
    case "date":
    case "time":
      return { kind: field.kind };
    default:
      return undefined;
  }
}

function normalizeHeaderFooterSections(
  sections: WorksheetHeaderFooterSections | undefined,
): WorksheetHeaderFooterSections | undefined {
  if (!sections || typeof sections !== "object") return undefined;
  const left = normalizeHeaderFooterField(sections.left);
  const center = normalizeHeaderFooterField(sections.center);
  const right = normalizeHeaderFooterField(sections.right);
  return left || center || right
    ? {
        ...(left ? { left } : {}),
        ...(center ? { center } : {}),
        ...(right ? { right } : {}),
      }
    : undefined;
}

function normalizeHeaderFooter(
  headerFooter: WorksheetHeaderFooter | undefined,
): WorksheetHeaderFooter | undefined {
  if (!headerFooter || typeof headerFooter !== "object") return undefined;
  const header = normalizeHeaderFooterSections(headerFooter.header);
  const footer = normalizeHeaderFooterSections(headerFooter.footer);
  return header || footer
    ? {
        ...(header ? { header } : {}),
        ...(footer ? { footer } : {}),
      }
    : undefined;
}

export function normalizeWorksheetPrintSettings(
  settings: Partial<WorksheetPrintSettings> | undefined,
  limits: { rows?: number; cols?: number } = {},
): WorksheetPrintSettings {
  const printArea = normalizePrintArea(settings?.printArea, limits);
  const manualRowBreaks = normalizeManualPageBreaks(
    settings?.manualRowBreaks,
    limits.rows,
  );
  const manualColumnBreaks = normalizeManualPageBreaks(
    settings?.manualColumnBreaks,
    limits.cols,
  );
  const repeatRows = normalizePrintTitleRange(settings?.repeatRows, limits.rows);
  const repeatColumns = normalizePrintTitleRange(settings?.repeatColumns, limits.cols);
  const headerFooter = normalizeHeaderFooter(settings?.headerFooter);
  return {
    orientation: settings?.orientation === "landscape" ? "landscape" : "portrait",
    paperSize: normalizePaperSize(settings?.paperSize),
    margins: normalizeMargins(settings?.margins),
    scaling: normalizeScaling(settings?.scaling),
    printGridlines: settings?.printGridlines === true,
    printHeadings: settings?.printHeadings === true,
    ...(printArea ? { printArea } : {}),
    ...(manualRowBreaks ? { manualRowBreaks } : {}),
    ...(manualColumnBreaks ? { manualColumnBreaks } : {}),
    ...(repeatRows ? { repeatRows } : {}),
    ...(repeatColumns ? { repeatColumns } : {}),
    ...(headerFooter ? { headerFooter } : {}),
  };
}

export function cloneWorksheetPrintSettings(
  settings: WorksheetPrintSettings | undefined,
): WorksheetPrintSettings {
  return normalizeWorksheetPrintSettings(settings);
}

export type {
  PrintMargins,
  PrintOrientation,
  PrintPaperSize,
  PrintScaling,
  WorksheetHeaderFooter,
  WorksheetHeaderFooterField,
  WorksheetHeaderFooterSections,
  WorksheetPrintSettings,
  WorksheetPrintTitleRange,
} from "@msheet/core/types";

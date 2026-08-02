import type {
  PrintMargins,
  PrintPaperSize,
  PrintScaling,
  WorksheetPrintSettings,
} from "@msheet/core/types";

const MIN_PAPER_MM = 25;
const MAX_PAPER_MM = 2_000;
const MAX_MARGIN_MM = 250;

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

export function normalizeWorksheetPrintSettings(
  settings: Partial<WorksheetPrintSettings> | undefined,
): WorksheetPrintSettings {
  return {
    orientation: settings?.orientation === "landscape" ? "landscape" : "portrait",
    paperSize: normalizePaperSize(settings?.paperSize),
    margins: normalizeMargins(settings?.margins),
    scaling: normalizeScaling(settings?.scaling),
    printGridlines: settings?.printGridlines === true,
    printHeadings: settings?.printHeadings === true,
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
  WorksheetPrintSettings,
} from "@msheet/core/types";

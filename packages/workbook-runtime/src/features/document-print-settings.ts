import {WHOLE_AXIS_END, spansWholeAxis} from "@msheet/core/cell-address";
import type { PrintMargins, PrintPaperSize, PrintScaling, WorksheetHeaderFooterField, WorksheetHeaderFooterSections, WorksheetPrintSettings } from "@msheet/core/types";
import { ownData } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { readDocumentRecord as record } from "../model/document-record";

function option<T extends string>(input: unknown, values: readonly T[]): T {
  if (typeof input !== "string" || !values.includes(input as T)) throw new TypeError("Invalid print option.");
  return input as T;
}
function number(input: unknown, min: number, max: number): number {
  if (typeof input !== "number" || !Number.isFinite(input) || input < min || input > max) throw new TypeError("Invalid print dimension.");
  return input;
}
function paper(input: unknown): PrintPaperSize {
  const value = record(input, ["kind", "id", "widthMm", "heightMm"]);
  if (value.kind === "preset") {
    record(value, ["kind", "id"]);
    return {kind: "preset", id: option(value.id, ["letter", "legal", "tabloid", "a3", "a4", "a5"])};
  }
  record(value, ["kind", "widthMm", "heightMm"]);
  if (value.kind !== "custom") throw new TypeError("Invalid print paper kind.");
  return {kind: "custom", widthMm: number(value.widthMm, 25, 2000), heightMm: number(value.heightMm, 25, 2000)};
}
function margins(input: unknown): PrintMargins {
  const value = record(input, ["kind", "id", "topMm", "rightMm", "bottomMm", "leftMm"]);
  if (value.kind === "preset") {
    record(value, ["kind", "id"]);
    return {kind: "preset", id: option(value.id, ["normal", "narrow", "wide"])};
  }
  record(value, ["kind", "topMm", "rightMm", "bottomMm", "leftMm"]);
  if (value.kind !== "custom") throw new TypeError("Invalid print margin kind.");
  return {kind: "custom", topMm: number(value.topMm, 0, 250), rightMm: number(value.rightMm, 0, 250), bottomMm: number(value.bottomMm, 0, 250), leftMm: number(value.leftMm, 0, 250)};
}
function scaling(input: unknown): PrintScaling {
  const value = record(input, ["kind", "percentage"]);
  if (value.kind === "percentage") {
    const percentage = number(value.percentage, 10, 400);
    if (!Number.isInteger(percentage)) throw new TypeError("Invalid print scale percentage.");
    return {kind: "percentage", percentage};
  }
  record(value, ["kind"]);
  return {kind: option(value.kind, ["actual", "fit-width", "fit-height", "fit-page"])};
}
function sections(input: unknown): WorksheetHeaderFooterSections {
  const value = record(input, ["left", "center", "right"]), result: WorksheetHeaderFooterSections = {};
  for (const key of ["left", "center", "right"] as const) if (value[key] !== undefined) {
    const field = record(value[key], ["kind", "text"]);
    let decoded: WorksheetHeaderFooterField;
    if (field.kind === "text") {
      if (typeof field.text !== "string" || field.text.length > 500) throw new TypeError("Invalid print header/footer text.");
      decoded = {kind: "text", text: field.text};
    } else {
      record(field, ["kind"]);
      decoded = {kind: option(field.kind, ["page-number", "page-count", "workbook-name", "sheet-name", "date", "time"])};
    }
    result[key] = decoded;
  }
  return result;
}

/** Persist print metadata exactly within the document contract. Invalid settings
 * reject rather than clamping page geometry, truncating text or dropping areas. */
export function decodeDocumentPrintSettings(input: unknown, grid: {readonly rows: number; readonly cols: number}, budget: CalculationBudget) {
  if (![grid.rows, grid.cols].every(value => Number.isSafeInteger(value) && value > 0)) throw new TypeError("Invalid print grid.");
  const value = record(input, ["orientation", "paperSize", "margins", "scaling", "printGridlines", "printHeadings", "printArea",
    "manualRowBreaks", "manualColumnBreaks", "repeatRows", "repeatColumns", "headerFooter"]);
  if (typeof value.printGridlines !== "boolean" || typeof value.printHeadings !== "boolean") throw new TypeError("Invalid print visibility flags.");
  const result: WorksheetPrintSettings = {orientation: option(value.orientation, ["portrait", "landscape"]), paperSize: paper(value.paperSize),
    margins: margins(value.margins), scaling: scaling(value.scaling), printGridlines: value.printGridlines, printHeadings: value.printHeadings};
  const list = (input: unknown) => {
    if (!Array.isArray(input)) throw new TypeError("Expected print metadata list.");
    budget.charge("maxMaterializedCells", input.length);
    const items: unknown[] = [];
    for (let index = 0; index < input.length; index++) {
      const field = Object.getOwnPropertyDescriptor(input, String(index));
      if (!field || !("value" in field)) throw new TypeError("Invalid print list entry.");
      items.push(field.value);
    }
    return items;
  };
  const index = (input: unknown, count: number, min = 0) => {
    if (typeof input !== "number" || !Number.isSafeInteger(input) || input < min || input >= count) throw new TypeError("Invalid print coordinate.");
    return input;
  };
  const coord = (input: unknown) => {
    const value = record(input, ["row", "col"]);
    return {row: index(value.row, Math.max(grid.rows, WHOLE_AXIS_END.row + 1)), col: index(value.col, Math.max(grid.cols, WHOLE_AXIS_END.col + 1))};
  };
  if (value.printArea !== undefined) result.printArea = list(value.printArea).map(input => {
    const value = record(input, ["start", "end"]);
    const range = {start: coord(value.start), end: coord(value.end)};
    for (const axis of ["row", "col"] as const) {
      if (!spansWholeAxis(range, axis)) {
        const count = axis === "row" ? grid.rows : grid.cols;
        index(range.start[axis], count); index(range.end[axis], count);
      }
    }
    return range;
  });
  for (const [key, count] of [["manualRowBreaks", grid.rows], ["manualColumnBreaks", grid.cols]] as const) if (value[key] !== undefined) {
    const seen = new Set<number>();
    result[key] = list(value[key]).map(input => {
      const entry = index(input, count, 1);
      if (seen.has(entry)) throw new TypeError("Duplicate manual print break.");
      seen.add(entry); return entry;
    });
  }
  for (const [key, count] of [["repeatRows", grid.rows], ["repeatColumns", grid.cols]] as const) if (value[key] !== undefined) {
    const field = record(value[key], ["start", "end"]), start = index(field.start, count), end = index(field.end, count);
    if (start > end) throw new TypeError("Invalid print title range.");
    result[key] = {start, end};
  }
  if (value.headerFooter !== undefined) {
    const field = record(value.headerFooter, ["header", "footer"]);
    result.headerFooter = {...(field.header === undefined ? {} : {header: sections(field.header)}), ...(field.footer === undefined ? {} : {footer: sections(field.footer)})};
  }
  return ownData(result);
}

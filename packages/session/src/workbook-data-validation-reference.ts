import {colToLetter, spansWholeAxis} from "@msheet/core/cell-address";
import type {CellRange, DataValidationListSource} from "@msheet/core/types";
import {parse, serializeSheetName} from "@msheet/formula-language";
import {tokenize} from "@msheet/formula/tokenizer";
import {formatCellRange} from "./conditional-format-ranges";

/** S1 editor contract: the range picker and plain range text author absolute sources. */
export function absoluteValidationReference(range: CellRange, sheetName?: string): DataValidationListSource {
  const {start, end} = range;
  const cell = (row: number, col: number) => `$${colToLetter(col)}$${row + 1}`;
  const reference = spansWholeAxis(range, "row") ? `$${colToLetter(start.col)}:$${colToLetter(end.col)}`
    : spansWholeAxis(range, "col") ? `$${start.row + 1}:$${end.row + 1}`
    : `${cell(start.row, start.col)}:${cell(end.row, end.col)}`;
  return {kind: "reference", formula: `=${sheetName === undefined ? "" : `${serializeSheetName(sheetName)}!`}${reference}`};
}
export function validationReferenceEditorText(formula: string, hostId: string, sheets: readonly {id: string; name: string}[]) {
  if (formula.endsWith("#REF!")) return {sheetId: hostId, rangeText: "#REF!"};
  const ast = parse(tokenize(formula.slice(1), {decimalSeparator: "."}));
  const start = ast.type === "cellRef" ? ast.ref : ast.type === "range" ? ast.start : undefined;
  const end = ast.type === "cellRef" ? ast.ref : ast.type === "range" ? ast.end : undefined;
  if (!start || !end) return {sheetId: hostId, rangeText: "#REF!"};
  const sheet = start.sheet ? sheets.find(sheet => sheet.name.toUpperCase() === start.sheet!.toUpperCase()) : undefined;
  if (start.sheet && !sheet) return {sheetId: hostId, rangeText: formula};
  return {sheetId: sheet?.id ?? hostId,
    rangeText: formatCellRange({start: {row: start.row, col: start.col}, end: {row: end.row, col: end.col}})};
}

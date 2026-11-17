import {colToLetter, spansWholeAxis, isCellCoordinate} from "@msheet/core/cell-address";
import type {CellRange, DataValidationListSource} from "@msheet/core/types";
import {parse, serializeSheetName} from "@msheet/formula-language";
import {tokenize} from "@msheet/formula/tokenizer";
import {TokenType} from "@msheet/formula/tokens";
import type {FormulaDialect} from "@msheet/formula/dialect";

/** Grid picks and suggestions author absolute references. */
export function absoluteValidationReferenceText(range: CellRange): string {
  const {start, end} = range;
  const cell = (row: number, col: number) => `$${colToLetter(col)}$${row + 1}`;
  return spansWholeAxis(range, "row") ? `$${colToLetter(start.col)}:$${colToLetter(end.col)}`
    : spansWholeAxis(range, "col") ? `$${start.row + 1}:$${end.row + 1}`
    : `${cell(start.row, start.col)}:${cell(end.row, end.col)}`;
}
export function validationReferenceEditorText(formula: string, hostId: string, sheets: readonly {id: string; name: string}[]) {
  if (formula.endsWith("#REF!")) return {sheetId: hostId, rangeText: "#REF!"};
  const body = formula.slice(1), tokens = tokenize(body, {decimalSeparator: "."});
  const ast = parse(tokens);
  const start = ast.type === "cellRef" ? ast.ref : ast.type === "range" ? ast.start : undefined;
  const end = ast.type === "cellRef" ? ast.ref : ast.type === "range" ? ast.end : undefined;
  if (!start || !end) return {sheetId: hostId, rangeText: "#REF!"};
  const sheet = start.sheet ? sheets.find(sheet => sheet.name.toUpperCase() === start.sheet!.toUpperCase()) : undefined;
  if (start.sheet && !sheet) return {sheetId: hostId, rangeText: formula};
  return {sheetId: sheet?.id ?? hostId,
    // Use the reference's own span, so an explicit full-height range stays explicit.
    rangeText: body.slice(start.sheet ? tokens[2].position : ast.span.start, ast.span.end)};
}

/** One unqualified area only; the sheet selector supplies qualification. */
export function parseValidationReferenceText(text: string, dialect: FormulaDialect, sheetName?: string): DataValidationListSource | null {
  let body = text.trim();
  if (body.startsWith("=")) body = body.slice(1).trim();
  try {
    const tokens = tokenize(body, dialect), parts = tokens.filter(token => token.type !== TokenType.EOF);
    const single = parts.length === 1 && [TokenType.CellRef, TokenType.ColumnRange, TokenType.RowRange].includes(parts[0].type);
    const range = parts.length === 3 && parts[0].type === TokenType.CellRef
      && parts[1].type === TokenType.Colon && parts[2].type === TokenType.CellRef;
    if (!single && !range) return null;
    const ast = parse(tokens);
    const refs = ast.type === "cellRef" ? [ast.ref] : ast.type === "range" ? [ast.start, ast.end] : [];
    if (!refs.length || !refs.every(ref => !ref.sheet && isCellCoordinate(ref.row, ref.col))) return null;
    const area = parts.map(token => token.value.toUpperCase()).join("");
    return {kind: "reference", formula: `=${sheetName === undefined ? "" : `${serializeSheetName(sheetName)}!`}${area}`};
  } catch {return null;}
}

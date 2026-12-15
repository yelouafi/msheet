import type { CellCoord } from "@msheet/core/types";
import type { ASTNode, StructuredReferenceNode } from "@msheet/formula/ast";
import type { FormulaDialectOptions } from "@msheet/formula/dialect";
import { tokenize } from "@msheet/formula/tokenizer";
import { parse } from "./parser";
import { parseAxisRange } from "@msheet/formula/parser";
import { TokenType, Token } from "@msheet/formula/tokens";
import { letterToCol } from "@msheet/core/cell-address";
import type { FormulaFunctionResolutionOptions } from "./function-registry";

export const REF_COLORS = [
  "#4285f4", // blue
  "#ea4335", // red
  "#34a853", // green
  "#ff6d01", // orange
  "#46bdc6", // teal
  "#7b1fa2", // purple
  "#f538a0", // pink
  "#00897b", // dark teal
];

export interface FormulaRef {
  start: number; // position in formula string (after "=")
  end: number;
  label: string;
  color: string;
  cells: CellCoord[];
  sheet?: string; // sheet name if cross-sheet ref, undefined for same-sheet
}

export interface ResolvedFormulaRef {
  cells: CellCoord[];
  sheet?: string;
}

export interface FormulaRefExtractionOptions extends FormulaDialectOptions, FormulaFunctionResolutionOptions {
  /** Return opposite corners for range tokens instead of enumerating cells.
   * Suitable for bounds-based highlighting; resolver callbacks own their output. */
  compactRanges?: boolean;
  /** Multiple areas produce separate refs with the same span and color. Text
   * consumers should render each distinct source span once. */
  resolveDefinedName?: (
    name: string,
    qualifier?: string,
  ) => ResolvedFormulaRef | readonly ResolvedFormulaRef[] | null | undefined;
  resolveStructuredReference?: (
    reference: StructuredReferenceNode,
  ) => ResolvedFormulaRef | readonly ResolvedFormulaRef[] | null | undefined;
}

interface RawFormulaRef {
  start: number;
  end: number;
  cells: CellCoord[];
  sheet?: string;
}

function parseCellRefToken(value: string): CellCoord {
  const match = value.match(/^\$?([A-Z]+)\$?(\d+)$/i);
  if (!match) return { row: 0, col: 0 };
  return {
    col: letterToCol(match[1].toUpperCase()),
    row: parseInt(match[2], 10) - 1,
  };
}

function cellsForRange(start: CellCoord, end: CellCoord, compact = false): CellCoord[] {
  const cells: CellCoord[] = [];
  const minRow = Math.min(start.row, end.row);
  const maxRow = Math.max(start.row, end.row);
  const minCol = Math.min(start.col, end.col);
  const maxCol = Math.max(start.col, end.col);
  if (compact) return minRow === maxRow && minCol === maxCol
    ? [{row: minRow, col: minCol}]
    : [{row: minRow, col: minCol}, {row: maxRow, col: maxCol}];
  for (let r = minRow; r <= maxRow; r++) {
    for (let c = minCol; c <= maxCol; c++) {
      cells.push({ row: r, col: c });
    }
  }
  return cells;
}

function pushDefinedNameRef(
  name: string,
  qualifier: string | undefined,
  start: number,
  end: number,
  out: RawFormulaRef[],
  options: FormulaRefExtractionOptions,
  scopedNames: ReadonlySet<string>,
): void {
  if (!qualifier && scopedNames.has(name.trim().toUpperCase())) return;

  const resolved = options.resolveDefinedName?.(name, qualifier);
  pushResolvedRefs(resolved, start, end, out);
}

/** Keep disjoint areas separate: a bounding rectangle would highlight cells
 * that are not part of the name, and cannot represent multiple worksheets. */
function pushResolvedRefs(resolved: ResolvedFormulaRef | readonly ResolvedFormulaRef[] | null | undefined,
  start: number, end: number, out: RawFormulaRef[]): void {
  if (!resolved) return;
  const areas: readonly ResolvedFormulaRef[] = Array.isArray(resolved)
    ? resolved : [resolved as ResolvedFormulaRef];
  for (const area of areas) {
    if (area.cells.length === 0) continue;
    out.push({start, end, cells: area.cells.map(cell => ({...cell})), sheet: area.sheet});
  }
}

function pushStructuredReferenceRef(
  reference: StructuredReferenceNode,
  out: RawFormulaRef[],
  options: FormulaRefExtractionOptions,
): void {
  const resolved = options.resolveStructuredReference?.(reference);
  pushResolvedRefs(resolved, reference.span.start, reference.span.end, out);
}

// --- AST-based extraction (for complete formulas) ---

function collectRefsFromAST(
  node: ASTNode,
  out: RawFormulaRef[],
  options: FormulaRefExtractionOptions,
  scopedNames: ReadonlySet<string>,
): void {
  switch (node.type) {
    case "cellRef":
      out.push({
        start: node.span.start,
        end: node.span.end,
        cells: [{ row: node.ref.row, col: node.ref.col }],
        sheet: node.ref.sheet,
      });
      break;
    case "range":
      out.push({
        start: node.span.start,
        end: node.span.end,
        cells: cellsForRange(
          { row: node.start.row, col: node.start.col },
          { row: node.end.row, col: node.end.col },
          options.compactRanges,
        ),
        sheet: node.start.sheet,
      });
      break;
    case "referenceRange":
      collectRefsFromAST(node.start, out, options, scopedNames);
      collectRefsFromAST(node.end, out, options, scopedNames);
      break;
    case "binaryOp":
      collectRefsFromAST(node.left, out, options, scopedNames);
      collectRefsFromAST(node.right, out, options, scopedNames);
      break;
    case "unaryOp":
      collectRefsFromAST(node.operand, out, options, scopedNames);
      break;
    case "postfixOp":
      collectRefsFromAST(node.operand, out, options, scopedNames);
      break;
    case "functionCall":
      if (node.functionId === "let" && node.args.length >= 3 && node.args.length % 2 === 1) {
        const local = new Set(scopedNames);
        for (let index = 0; index < node.args.length - 1; index += 2) {
          collectRefsFromAST(node.args[index + 1]!, out, options, local);
          const label = node.args[index]!;
          if (label.type === "name" && !label.qualifier) local.add(label.name.toUpperCase());
        }
        collectRefsFromAST(node.args[node.args.length - 1]!, out, options, local);
        break;
      }
      if (node.functionId === "lambda" && node.args.length > 0) {
        const lambdaScope = new Set(scopedNames);
        for (const param of node.args.slice(0, -1)) {
          if (param.type !== "name") continue;
          lambdaScope.add(param.name.trim().toUpperCase());
        }
        collectRefsFromAST(node.args[node.args.length - 1]!, out, options, lambdaScope);
        break;
      }
      for (const arg of node.args) {
        collectRefsFromAST(arg, out, options, scopedNames);
      }
      break;
    case "call":
      collectRefsFromAST(node.callee, out, options, scopedNames);
      for (const arg of node.args) {
        collectRefsFromAST(arg, out, options, scopedNames);
      }
      break;
    case "name":
      pushDefinedNameRef(
        node.name,
        node.qualifier,
        node.span.start,
        node.span.end,
        out,
        options,
        scopedNames,
      );
      break;
    case "structuredReference":
      pushStructuredReferenceRef(node, out, options);
      break;
    case "arrayConstant":
      for (const row of node.rows) {
        for (const element of row) {
          collectRefsFromAST(element, out, options, scopedNames);
        }
      }
      break;
    case "union":
      for (const area of node.areas) {
        collectRefsFromAST(area, out, options, scopedNames);
      }
      break;
    case "number":
    case "string":
    case "boolean":
    case "omitted":
    case "error":
      break;
  }
}

// --- Token-based extraction (fallback for incomplete formulas) ---

function incompleteFormulaAst(tokens: Token[], options: FormulaRefExtractionOptions): ASTNode {
  const pending: TokenType[] = [];
  for (const token of tokens) {
    if (token.type === TokenType.LParen) pending.push(TokenType.RParen);
    else if (token.type === TokenType.LBrace) pending.push(TokenType.RBrace);
    else if (token.type === pending[pending.length - 1]) pending.pop();
  }
  const eof = tokens[tokens.length - 1]!, last = tokens[tokens.length - 2];
  const operands = new Set([TokenType.Plus, TokenType.Minus, TokenType.Star, TokenType.Slash,
    TokenType.Caret, TokenType.Ampersand, TokenType.GT, TokenType.LT, TokenType.GTE,
    TokenType.LTE, TokenType.EQ, TokenType.NEQ, TokenType.Comma, TokenType.LParen, TokenType.LBrace, TokenType.Semicolon]);
  const completed = tokens.slice(0, -1);
  if (last && operands.has(last.type)) completed.push({type: TokenType.Number, value: "0", position: eof.position});
  for (const type of pending.reverse()) completed.push({type, value: type === TokenType.RParen ? ")" : "}", position: eof.position});
  return parse([...completed, eof], options);
}

function parseStructuredReferenceTokens(
  structuredToken: Token,
  tableToken?: Token,
  options: FormulaRefExtractionOptions = {},
): StructuredReferenceNode | null {
  try {
    const tokens = tableToken
      ? [tableToken, structuredToken]
      : [structuredToken];
    const ast = parse([
      ...tokens,
      {
        type: TokenType.EOF,
        value: "",
        position: structuredToken.position + structuredToken.value.length,
      },
    ], options);
    return ast.type === "structuredReference" ? ast : null;
  } catch {
    return null;
  }
}

function collectRefsFromTokens(
  tokens: Token[],
  options: FormulaRefExtractionOptions,
): RawFormulaRef[] {
  const out: RawFormulaRef[] = [];
  let i = 0;
  while (i < tokens.length) {
    const tok = tokens[i];

    const isAxis = (token: Token | undefined) => token?.type === TokenType.ColumnRange || token?.type === TokenType.RowRange;
    const qualifiedColumns = tok.type === TokenType.Identifier && tokens[i + 1]?.type === TokenType.Exclamation && isAxis(tokens[i + 2]);
    if (qualifiedColumns || isAxis(tok)) {
      const columns = qualifiedColumns ? tokens[i + 2] : tok;
      const range = parseAxisRange(columns.value);
      out.push({start: tok.position, end: columns.position + columns.value.length,
        cells: cellsForRange(range.start, range.end, options.compactRanges), ...(qualifiedColumns ? {sheet: tok.value} : {})});
      i += qualifiedColumns ? 3 : 1;
      continue;
    }

    // Check for sheet-qualified ref: Identifier ! CellRef
    if (
      tok.type === TokenType.Identifier
      && i + 2 < tokens.length
      && tokens[i + 1].type === TokenType.Exclamation
      && tokens[i + 2].type === TokenType.CellRef
    ) {
      const sheetName = tok.value;
      const cellTok = tokens[i + 2];
      const startCoord = parseCellRefToken(cellTok.value);
      // Check for range: Sheet!CellRef : CellRef
      if (
        i + 4 < tokens.length
        && tokens[i + 3].type === TokenType.Colon
        && tokens[i + 4].type === TokenType.CellRef
      ) {
        const endTok = tokens[i + 4];
        const endCoord = parseCellRefToken(endTok.value);
        out.push({
          start: tok.position,
          end: endTok.position + endTok.value.length,
          cells: cellsForRange(startCoord, endCoord, options.compactRanges),
          sheet: sheetName,
        });
        i += 5;
      } else {
        out.push({
          start: tok.position,
          end: cellTok.position + cellTok.value.length,
          cells: [startCoord],
          sheet: sheetName,
        });
        i += 3;
      }
    } else if (tok.type === TokenType.CellRef) {
      const startCoord = parseCellRefToken(tok.value);
      // Check for range: CellRef : CellRef
      if (
        i + 2 < tokens.length
        && tokens[i + 1].type === TokenType.Colon
        && tokens[i + 2].type === TokenType.CellRef
      ) {
        const endTok = tokens[i + 2];
        const endCoord = parseCellRefToken(endTok.value);
        out.push({
          start: tok.position,
          end: endTok.position + endTok.value.length,
          cells: cellsForRange(startCoord, endCoord, options.compactRanges),
        });
        i += 3;
      } else {
        out.push({
          start: tok.position,
          end: tok.position + tok.value.length,
          cells: [startCoord],
        });
        i++;
      }
    } else if (
      tok.type === TokenType.Identifier
      && tokens[i + 1]?.type === TokenType.StructuredReference
    ) {
      const structuredRef = parseStructuredReferenceTokens(tokens[i + 1], tok, options);
      if (structuredRef) {
        pushStructuredReferenceRef(structuredRef, out, options);
      }
      i += 2;
    } else if (tok.type === TokenType.StructuredReference) {
      const structuredRef = parseStructuredReferenceTokens(tok, undefined, options);
      if (structuredRef) {
        pushStructuredReferenceRef(structuredRef, out, options);
      }
      i++;
    } else if (
      tok.type === TokenType.Identifier
      && tokens[i + 1]?.type !== TokenType.LParen
      && tokens[i + 1]?.type !== TokenType.Exclamation
    ) {
      pushDefinedNameRef(
        tok.value,
        undefined,
        tok.position,
        tok.position + tok.value.length,
        out,
        options,
        new Set(),
      );
      i++;
    } else {
      i++;
    }
  }
  return out;
}

/**
 * Extract cell references from a formula string (without "=").
 * Uses the AST when the formula is complete, falls back to the tokenizer
 * for incomplete formulas (e.g. during typing/dragging).
 */
export function extractFormulaRefs(
  formula: string,
  options: FormulaRefExtractionOptions = {},
): FormulaRef[] {
  let raw: RawFormulaRef[];
  let tokens: Token[];

  try {
    try {
      tokens = tokenize(formula, options);
    } catch {
      tokens = tokenize(formula);
    }

    try {
      const ast = parse(tokens, options);
      raw = [];
      collectRefsFromAST(ast, raw, options, new Set());
    } catch {
      try {
        // Complete only missing operands/delimiters for highlighting. Reuse the
        // AST scope rules; synthesized number/closing tokens add no references.
        const ast = incompleteFormulaAst(tokens, options);
        raw = [];
        collectRefsFromAST(ast, raw, options, new Set());
      } catch {
        raw = collectRefsFromTokens(tokens, options);
      }
    }
  } catch {
    // Tokenizer failed — nothing to extract
    return [];
  }

  raw.sort((a, b) => a.start - b.start);

  const colors = new Map<string, string>();
  return raw.map((r) => {
    const span = `${r.start}:${r.end}`;
    if (!colors.has(span)) colors.set(span, REF_COLORS[colors.size % REF_COLORS.length]);
    return {
      start: r.start,
      end: r.end,
      label: formula.slice(r.start, r.end),
      color: colors.get(span)!,
      cells: r.cells,
      sheet: r.sheet,
    };
  });
}
